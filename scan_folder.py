#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
scan_folder —— 扫描一个文件夹里的网约车票据，自动生成按月分表的报销 Excel

特点：
  · 不用按月份建子文件夹，文件平铺即可，月份从票据内容自动判断
  · 自动区分「电子发票」和「行程单」，按金额+日期配对
  · 客户公司名从行程单终点推断，推不出就留空
  · 发票/行程单渲染成图片放进 F/G 列

用法：
    python scan_folder.py --input 票据文件夹 --output 报销单.xlsx
    python scan_folder.py --input 票据 --output out.xlsx --debug

也作为模块被 gui.py 调用：generate(input_dir, output_path, log=print)
"""
import argparse
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image as PILImage

try:
    from pdfminer.high_level import extract_text
except ImportError:
    extract_text = None

try:
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None

HEADERS = ["日期", "客户公司名称", "高速费", "金额", "总计"]
WIDTHS = {"A": 12, "B": 52, "C": 17.5, "D": 35, "E": 14.4, "F": 25, "G": 27}
ROW_H = 120
IMG_W_F, IMG_W_G, IMG_H = 179, 194, 158

THIN = Side(style="thin", color="B4C6E7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
CENTER = Alignment(horizontal="center", vertical="center")

COMPANY_HINT = ("公司", "厂", "科技", "电子", "电器", "实业", "集团", "有限", "股份")
PDF_SUFFIX = {".pdf"}
IMG_SUFFIX = {".png", ".jpg", ".jpeg", ".bmp", ".webp"}

# PDF 渲染出来的图片缓存放在工具自己目录里，避免弄脏用户的输出文件夹
CACHE_DIR = Path(__file__).parent / "_cache"


# --------------------------------------------------------------- 工具 --
def _compact(text):
    """去掉所有空白：发票标题常被拆成「价 税 合 计」，带空格的正则会漏。"""
    return re.sub(r"\s+", "", text)


def _month_day(value):
    """月+日/100 的浮点表示：11-27 -> 11.27；配 0.00 格式可直接显示。"""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return value
    s = str(value).strip()
    m = re.search(r"(\d{1,2})[-.](\d{1,2})$", s)
    if m:
        return int(m.group(1)) + int(m.group(2)) / 100.0
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return int(m.group(2)) + int(m.group(3)) / 100.0
    return None


def _strip_district(name):
    """'蓬江区|江门市盈声电子科技有限公司' -> '江门市盈声电子科技有限公司'"""
    if not name:
        return ""
    return re.sub(r"^[^|]*\|", "", name).strip()


# --------------------------------------------------------------- 解析 --
def read_pdf_text(path):
    if extract_text is None:
        raise RuntimeError("缺少 pdfminer.six，请先安装")
    return extract_text(str(path))


def classify(text):
    if "行程单" in text or "行程报销单" in text:
        return "trip"
    if "价税合计" in text or "电子发票" in text:
        return "invoice"
    return "unknown"


def parse_invoice(text):
    out = {}
    c = _compact(text)

    m = re.search(r"价税合计（大写）.*?（小写）[¥￥]?([\d,]+\.\d{2})", c)
    if not m:
        m = re.search(r"（小写）[¥￥]?([\d,]+\.\d{2})", c)
    if not m:
        m = re.search(r"价税合计[^\d]{0,20}([\d,]+\.\d{2})", c)
    if m:
        out["amount"] = float(m.group(1).replace(",", ""))

    m = re.search(r"开票日期[：:]?(\d{4})年(\d{1,2})月(\d{1,2})日", c)
    if m:
        out["issue_date"] = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"

    m = re.search(r"出行日期[：:]?(\d{4}-\d{2}-\d{2})", c)
    if m:
        out["trip_date"] = m.group(1)

    m = re.search(r"到达地[：:]?([^\n]{2,40})", text)
    if m:
        out["destination"] = _strip_district(m.group(1).strip())
    return out


def parse_trip(text):
    out = {}
    c = _compact(text)

    m = re.search(r"(\d{2})-(\d{2})(\d{2}):(\d{2})", c)
    if m:
        out["trip_date"] = f"{m.group(1)}-{m.group(2)}"
        out["time"] = f"{m.group(3)}:{m.group(4)}"

    m = re.search(r"合计([\d,]+\.\d{2})元", c)
    if m:
        out["amount"] = float(m.group(1).replace(",", ""))

    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    for i, ln in enumerate(lines):
        if ln == "江门市" and i + 2 < len(lines):
            out["start"] = _strip_district(lines[i + 1])
            out["end"] = _strip_district(lines[i + 2])
            break
    return out


def guess_client(*candidates):
    for c in candidates:
        if not c:
            continue
        c = _strip_district(c)
        if any(k in c for k in COMPANY_HINT):
            return c
    return ""


# --------------------------------------------------------------- 扫描 --
def list_files(root, log=print):
    """列出可处理的 PDF；图片单独提示（需要 OCR，暂不支持）"""
    pdfs, images = [], []
    for p in sorted(Path(root).rglob("*")):
        if not p.is_file():
            continue
        if p.suffix.lower() in PDF_SUFFIX:
            pdfs.append(p)
        elif p.suffix.lower() in IMG_SUFFIX:
            images.append(p)
    if images:
        log(f"[提示] 发现 {len(images)} 个图片文件，暂不支持（需要 OCR），已跳过：")
        for p in images[:5]:
            log(f"    - {p.name}")
        if len(images) > 5:
            log(f"    ... 等 {len(images)} 个")
    return pdfs


def collect(root, log=print):
    """解析所有 PDF，返回 (发票列表, 行程单列表)"""
    invoices, trips, unknown = [], [], []
    pdfs = list_files(root, log)
    log(f"找到 {len(pdfs)} 个 PDF")

    for i, p in enumerate(pdfs, 1):
        try:
            text = read_pdf_text(p)
        except Exception as e:                              # noqa: BLE001
            log(f"  [{i}/{len(pdfs)}] 读取失败 {p.name}: {e}")
            continue
        kind = classify(text)
        if kind == "invoice":
            invoices.append({"path": p, "data": parse_invoice(text)})
            log(f"  [{i}/{len(pdfs)}] 发票   {p.name}  金额={invoices[-1]['data'].get('amount')}")
        elif kind == "trip":
            trips.append({"path": p, "data": parse_trip(text)})
            log(f"  [{i}/{len(pdfs)}] 行程单 {p.name}  金额={trips[-1]['data'].get('amount')}")
        else:
            unknown.append(p)
            log(f"  [{i}/{len(pdfs)}] 无法识别 {p.name}")
    return invoices, trips, unknown


def _amount_of(item):
    return (item["data"] or {}).get("amount")


def _date_of(item):
    d = item["data"] or {}
    return d.get("trip_date") or d.get("issue_date")


def pair(invoices, trips, log=print):
    """发票与行程单配对：金额相同 + 日期相近（都不知日期时按金额唯一匹配）"""
    records = []
    used_trips = set()

    for inv in invoices:
        best = None
        for i, tr in enumerate(trips):
            if i in used_trips:
                continue
            a, b = _amount_of(inv), _amount_of(tr)
            if a is None or b is None or abs(a - b) > 0.005:
                continue
            di, dt = _month_day(_date_of(inv)), _month_day(_date_of(tr))
            if di is not None and dt is not None and abs(di - dt) > 0.07:
                continue
            best = i
            break
        trip = trips[best] if best is not None else None
        if trip:
            used_trips.add(best)
        records.append((inv, trip))

    for i, tr in enumerate(trips):
        if i not in used_trips:
            records.append((None, tr))
            log(f"[提示] 行程单没有对应发票：{tr['path'].name}")

    result = []
    for inv, trip in records:
        d = (trip["data"] if trip else inv["data"]) or {}
        amount = (inv["data"] or {}).get("amount") if inv else None
        if amount is None:
            amount = _amount_of(trip)
        date = _date_of(trip) if trip else _date_of(inv)
        client = guess_client((trip["data"] or {}).get("end") if trip else "",
                              (inv["data"] or {}).get("destination") if inv else "")
        result.append({
            "date": _month_day(date),
            "amount": amount,
            "client": client,
            "invoice": inv["path"] if inv else None,
            "trip": trip["path"] if trip else None,
        })
    return result


# --------------------------------------------------------------- 图片 --
def render_pdf_png(pdf_path, out_dir):
    if pdfium is None:
        return None
    out = Path(out_dir) / (Path(pdf_path).stem + ".png")
    if out.exists():
        return out
    doc = pdfium.PdfDocument(str(pdf_path))
    page = doc[0]
    page.render(scale=2).to_pil().save(out)
    return out


def add_fit(ws, png, col0, row1, max_w, max_h=IMG_H):
    with PILImage.open(png) as im:
        w, h = im.size
    scale = min(max_w / w, max_h / h)
    img = XLImage(str(png))
    img.anchor = OneCellAnchor(
        _from=AnchorMarker(col=col0, colOff=0, row=row1 - 1, rowOff=0),
        ext=XDRPositiveSize2D(pixels_to_EMU(int(w * scale)), pixels_to_EMU(int(h * scale))),
    )
    ws.add_image(img)


# --------------------------------------------------------------- 写表 --
def build_workbook(records, output, img_dir):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 月份由日期推出；没有日期的归到 0（未知）
    def month_of(r):
        d = r["date"]
        return int(d) if isinstance(d, (int, float)) else 0

    months = sorted({month_of(r) for r in records})
    for month in months:
        title = f"{month}月上下班打车费报销模板" if month else "未识别月份"
        ws = wb.create_sheet(title)
        for col, w in WIDTHS.items():
            ws.column_dimensions[col].width = w

        for i, h in enumerate(HEADERS, start=1):
            c = ws.cell(row=1, column=i, value=h)
            c.font = Font(bold=True, size=11)
            c.fill = HEAD_FILL
            c.alignment = CENTER
            c.border = BORDER

        rows = [r for r in records if month_of(r) == month]
        rows.sort(key=lambda r: r["date"] if isinstance(r["date"], (int, float)) else 99)

        for idx, rec in enumerate(rows, start=2):
            ws.cell(row=idx, column=1, value=rec["date"])
            if rec["client"]:
                ws.cell(row=idx, column=2, value=rec["client"])
            ws.cell(row=idx, column=4, value=rec["amount"])
            ws.cell(row=idx, column=5, value=f"=SUM(C{idx}:D{idx})")
            for i in range(1, 6):
                c = ws.cell(row=idx, column=i)
                c.border = BORDER
                c.alignment = CENTER if i != 2 else Alignment(vertical="center")
            ws.cell(row=idx, column=1).number_format = "0.00"
            ws.cell(row=idx, column=3).number_format = "#,##0.00"
            ws.row_dimensions[idx].height = ROW_H

            for col, pdf in ((6, rec["invoice"]), (7, rec["trip"])):
                if not pdf:
                    continue
                png = render_pdf_png(pdf, img_dir)
                if png:
                    add_fit(ws, png, col - 1, idx, IMG_W_F if col == 6 else IMG_W_G)

        total_row = len(rows) + 2
        ws.cell(row=total_row, column=2, value="合计").font = Font(bold=True)
        for i, col in ((3, "C"), (4, "D"), (5, "E")):
            c = ws.cell(row=total_row, column=i, value=f"=SUM({col}2:{col}{total_row - 1})")
            c.number_format = "#,##0.00"
        for i in range(2, 6):
            c = ws.cell(row=total_row, column=i)
            c.fill = TOTAL_FILL
            c.border = BORDER
            c.font = Font(bold=True)
            c.alignment = CENTER
        ws.row_dimensions[total_row].height = 16.5

    wb.save(output)


def generate(input_dir, output_path, log=print):
    """对外入口：扫描文件夹 -> 生成 Excel，返回记录列表"""
    invoices, trips, unknown = collect(input_dir, log)
    if not invoices and not trips:
        log("没有识别到任何票据")
        return []

    records = pair(invoices, trips, log)
    records = [r for r in records if r["amount"] is not None]
    if not records:
        log("没有解析出有效金额的票据")
        return []

    total = sum(r["amount"] for r in records)
    log(f"\n共 {len(records)} 笔，合计 {total:.2f} 元：")
    for r in sorted(records, key=lambda x: (x["date"] if isinstance(x["date"], (int, float)) else 99)):
        date_s = f"{r['date']:.2f}" if isinstance(r["date"], (int, float)) else "未知日期"
        log(f"  {date_s}  {r['amount']:>7.2f}  客户={r['client'] or '(留空)'}")

    img_dir = CACHE_DIR
    img_dir.mkdir(exist_ok=True)
    build_workbook(records, output_path, img_dir)
    log(f"\n已生成：{output_path}")
    return records


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--debug", action="store_true")
    args = ap.parse_args()

    if not Path(args.input).is_dir():
        sys.exit(f"目录不存在: {args.input}")
    generate(args.input, args.output)


if __name__ == "__main__":
    main()
