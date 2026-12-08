#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
invoice2sheet —— 打车费/报销票据按月归档工具（表格层）

职责：
    读一份记录清单（CSV），把每笔报销写进对应月份的报销表：
      · 表不存在就按模板新建（表头样式、列宽、行高都复制）
      · 在「合计」行之前插入数据行
      · 自动填总计公式 =SUM(Cn:Dn)
      · 重算合计区间（现在有多少行数据，区间就覆盖到哪）
      · 把发票图放 F 列、行程单图放 G 列，按比例缩放锁定尺寸

不负责：从 PDF 里抽字段。那是第二阶段，接口已经留好（见 --from-pdf 的说明）。

用法：
    python invoice2sheet.py --workbook 报销单.xlsx --records records.csv
    python invoice2sheet.py --workbook 报销单.xlsx --records records.csv --dry-run

CSV 列（表头必须是这 6 个）：
    date,client,toll,amount,invoice,trip
    date    日期，写 11.27 或 2026-11-27 都行
    client  客户公司名称，可空
    toll    高速费，可空
    amount  价税合计（不是不含税金额！）
    invoice 发票图片路径，可空
    trip    行程单图片路径，可空
"""
import argparse
import csv
import sys
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU

HEADERS = ["日期", "客户公司名称", "高速费", "金额", "总计"]
TOTAL_LABEL = "合计"
SHEET_PATTERN = "{month}月上下班打车费报销模板"

COL_DATE, COL_CLIENT, COL_TOLL, COL_AMOUNT, COL_TOTAL = 1, 2, 3, 4, 5
COL_INVOICE, COL_TRIP = 6, 7        # F / G
IMG_W_F, IMG_W_G, IMG_H = 179, 194, 158
ROW_H = 120


# ----------------------------------------------------------------- 记录读取 --
def month_of(date_text):
    """'11.27' / '2026-11-27' / '2026/11/27' -> '11'；失败返回 None。"""
    s = str(date_text).strip().replace("/", "-")
    if not s:
        return None
    if "-" in s:                       # 2026-11-27
        parts = s.split("-")
        if len(parts) >= 3:
            return str(int(parts[1]))
        return None
    if "." in s:                       # 11.27
        return str(int(s.split(".")[0]))
    return None


def norm_date(date_text):
    """统一成 11.27 这种可读格式，同时保证是数值。"""
    s = str(date_text).strip().replace("/", "-")
    if "-" in s:
        p = s.split("-")
        if len(p) >= 3:
            return float(f"{int(p[1])}.{int(p[2])}")
        return s
    try:
        return float(s)
    except ValueError:
        return s


def load_records(path):
    rows = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        missing = {"date", "amount"} - set(reader.fieldnames or [])
        if missing:
            sys.exit(f"CSV 缺少必需列: {', '.join(sorted(missing))}（表头应为 {','.join(HEADERS)})")
        for i, r in enumerate(reader, start=2):
            if not (r.get("date") or "").strip():
                continue
            month = month_of(r["date"])
            if not month:
                print(f"[跳过] 第{i}行 日期无法识别: {r['date']!r}")
                continue
            rows.append({
                "row_no": i,
                "month": month,
                "date": norm_date(r["date"]),
                "client": (r.get("client") or "").strip(),
                "toll": _num_or_none(r.get("toll")),
                "amount": _num_or_none(r.get("amount")),
                "invoice": (r.get("invoice") or "").strip(),
                "trip": (r.get("trip") or "").strip(),
            })
    return rows


def _num_or_none(v):
    if v is None:
        return None
    s = str(v).strip().replace(",", "")
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        print(f"[警告] 无法解析数字: {v!r}，按空处理")
        return None


# ----------------------------------------------------------------- 工作表 --
def find_sheet(wb, month):
    target = SHEET_PATTERN.format(month=month)
    for name in wb.sheetnames:
        if name == target:
            return wb[name]
    for name in wb.sheetnames:                  # 宽松匹配：只认月份前缀
        if name.startswith(f"{month}月"):
            return wb[name]
    return None


def _copy_style(src, dst):
    dst._style = copy(src._style)


def create_sheet(wb, month, template_ws):
    """按模板表复制表头样式、列宽、行高，新建一张月表。"""
    name = SHEET_PATTERN.format(month=month)
    ws = wb.create_sheet(name)

    for col in range(1, 8):
        letter = get_column_letter(col)
        if letter in template_ws.column_dimensions:
            ws.column_dimensions[letter].width = template_ws.column_dimensions[letter].width

    for col in range(1, 6):
        src = template_ws.cell(row=1, column=col)
        dst = ws.cell(row=1, column=col)
        dst.value = src.value
        _copy_style(src, dst)

    # 合计行
    ws.cell(row=2, column=2, value=TOTAL_LABEL)
    for col in range(2, 6):
        _copy_style(template_ws.cell(row=2, column=col), ws.cell(row=2, column=col))
    ws.row_dimensions[2].height = 16.5
    return ws


def find_total_row(ws):
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=2).value == TOTAL_LABEL:
            return r
    return None


# ----------------------------------------------------------------- 图片 --
def add_fitted_image(ws, png_path, col0, row1, max_w, max_h=IMG_H):
    p = Path(png_path)
    if not p.exists():
        print(f"[警告] 图片不存在，跳过: {png_path}")
        return False
    try:
        from PIL import Image as PILImage
        with PILImage.open(p) as im:
            w, h = im.size
        scale = min(max_w / w, max_h / h)
        px_w, px_h = int(w * scale), int(h * scale)
        img = XLImage(str(p))
        img.anchor = OneCellAnchor(
            _from=AnchorMarker(col=col0, colOff=0, row=row1 - 1, rowOff=0),
            ext=XDRPositiveSize2D(pixels_to_EMU(px_w), pixels_to_EMU(px_h)),
        )
        ws.add_image(img)
        return True
    except Exception as e:                                  # noqa: BLE001
        print(f"[警告] 插图失败 {png_path}: {e}")
        return False


def warn_if_dispimg(workbook_path):
    """
    WPS 的「嵌入单元格图片」存在 xl/cellimages.xml。
    openpyxl 保存时会丢掉这些图片（实测 4.5MB -> 10KB），必须先提醒。
    """
    import zipfile
    try:
        with zipfile.ZipFile(workbook_path) as z:
            if any("cellimages" in n for n in z.namelist()):
                print("\n⚠️  检测到该文件含 WPS 嵌入单元格图片（DISPIMG）。")
                print("   openpyxl 保存会丢失这些图片。建议先在 WPS 里把它们转为普通浮动图片，")
                print("   或改用本项目配套的 DISPIMG 安全写入模式（见 README）。\n")
                return True
    except Exception:
        pass
    return False


# ----------------------------------------------------------------- 主流程 --
def insert_rows(ws, records):
    """优先填入表格里已有的空行，不够再在合计行前插入，返回新的合计行号。"""
    total_row = find_total_row(ws)
    if total_row is None:
        sys.exit("找不到「合计」行，请确认模板结构（B 列写「合计」）")

    # 合计行上方、最后一条有数据的那一行
    last_data = 1
    for r in range(2, total_row):
        if any(ws.cell(row=r, column=c).value is not None for c in range(1, 6)):
            last_data = r

    free_rows = list(range(last_data + 1, total_row))     # 现成的空行
    need_insert = max(0, len(records) - len(free_rows))

    if need_insert:
        ws.insert_rows(total_row, need_insert)
        targets = free_rows + list(range(total_row, total_row + need_insert))
        new_total = total_row + need_insert
    else:
        targets = free_rows[:len(records)]
        new_total = total_row

    for rec, r in zip(records, targets):
        ws.cell(row=r, column=COL_DATE, value=rec["date"])
        if rec["client"]:
            ws.cell(row=r, column=COL_CLIENT, value=rec["client"])
        if rec["toll"] is not None:
            ws.cell(row=r, column=COL_TOLL, value=rec["toll"])
        ws.cell(row=r, column=COL_AMOUNT, value=rec["amount"])
        ws.cell(row=r, column=COL_TOTAL, value=f"=SUM(C{r}:D{r})")

        for col in range(1, 6):                  # 样式沿用上一行
            _copy_style(ws.cell(row=r - 1, column=col), ws.cell(row=r, column=col))
        ws.row_dimensions[r].height = ROW_H

        if rec["invoice"]:
            add_fitted_image(ws, rec["invoice"], COL_INVOICE - 1, r, IMG_W_F)
        if rec["trip"]:
            add_fitted_image(ws, rec["trip"], COL_TRIP - 1, r, IMG_W_G)

    last_data = new_total - 1
    ws.cell(row=new_total, column=COL_TOLL, value=f"=SUM(C2:C{last_data})")
    ws.cell(row=new_total, column=COL_AMOUNT, value=f"=SUM(D2:D{last_data})")
    ws.cell(row=new_total, column=COL_TOTAL, value=f"=SUM(E2:E{last_data})")
    ws.row_dimensions[new_total].height = 16.5
    return new_total


def main():
    ap = argparse.ArgumentParser(description="把报销记录按月写进报销表")
    ap.add_argument("--workbook", required=True, help="报销表 xlsx 路径")
    ap.add_argument("--records", required=True, help="记录清单 CSV")
    ap.add_argument("--dry-run", action="store_true", help="只检查，不保存")
    args = ap.parse_args()

    wb_path = Path(args.workbook)
    if not wb_path.exists():
        sys.exit(f"文件不存在: {wb_path}")

    warn_if_dispimg(wb_path)

    records = load_records(args.records)
    if not records:
        sys.exit("记录清单为空")
    print(f"读取到 {len(records)} 条记录")

    wb = openpyxl.load_workbook(wb_path)
    template_ws = wb[wb.sheetnames[0]]

    by_month = {}
    for rec in records:
        by_month.setdefault(rec["month"], []).append(rec)

    for month, recs in sorted(by_month.items()):
        ws = find_sheet(wb, month)
        if ws is None:
            ws = create_sheet(wb, month, template_ws)
            print(f"{month}月: 新建工作表「{ws.title}」")
        total = insert_rows(ws, recs)
        subtotal = sum((r["toll"] or 0) + (r["amount"] or 0) for r in recs)
        print(f"{month}月: 写入 {len(recs)} 行，合计行 -> 第 {total} 行，本月新增金额 {subtotal:.2f}")

    if args.dry_run:
        print("\n[dry-run] 未保存")
        return

    wb.save(wb_path)
    print(f"\n已保存: {wb_path}")


if __name__ == "__main__":
    main()
