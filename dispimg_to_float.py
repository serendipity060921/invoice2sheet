#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dispimg_to_float —— 把 WPS「嵌入单元格图片」转成普通浮动图片

为什么需要：
    WPS 的嵌入图存在 xl/cellimages.xml 里，单元格只存一个 =DISPIMG("ID_xxx",1) 公式。
    openpyxl 不认识这套私有结构，保存时会把整个 cellimages.xml 和 xl/media 丢掉，
    发票图就全没了（实测 6.5MB -> 十几 KB）。

    转换后图片变成标准 drawing（Excel/WPS 都认），之后就能安全地用 openpyxl
    或 invoice2sheet.py 处理。

用法：
    python dispimg_to_float.py 原始文件.xlsx 输出文件.xlsx
"""
import io
import re
import sys
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from lxml import etree
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image as PILImage

NS = {
    "etc": "http://www.wps.cn/officeDocument/2017/etCustomData",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
DISPIMG_RE = re.compile(r'DISPIMG\(\s*"([^"]+)"')
MARGIN = 2          # 图片四周留 2px


def build_id_map(z):
    """ID_xxx -> 图片二进制"""
    if "xl/cellimages.xml" not in z.namelist():
        return {}

    ci = etree.fromstring(z.read("xl/cellimages.xml"))
    rels = etree.fromstring(z.read("xl/_rels/cellimages.xml.rels"))
    rid2target = {r.get("Id"): r.get("Target") for r in rels.findall("rel:Relationship", NS)}

    id_map = {}
    for pic in ci.findall(".//xdr:pic", NS):
        cnv = pic.find(".//xdr:cNvPr", NS)
        blip = pic.find(".//a:blip", NS)
        if cnv is None or blip is None:
            continue
        name = cnv.get("name")
        rid = blip.get("{%s}embed" % NS["r"])
        target = rid2target.get(rid)
        if not name or not target:
            continue
        path = "xl/" + target.lstrip("/").replace("xl/", "")
        if path in z.namelist():
            id_map[name] = z.read(path)
    return id_map


def col_px(ws, letter):
    dim = ws.column_dimensions.get(letter)
    width = dim.width if dim is not None and dim.width else 8.43
    return width * 7 + 5


def row_px(ws, row):
    h = ws.row_dimensions[row].height
    if h is None:
        h = 15
    return h * 96 / 72


def convert(src, dst):
    with zipfile.ZipFile(src) as z:
        id_map = build_id_map(z)
    if not id_map:
        print("该文件没有嵌入图片，无需转换")
        return False
    print(f"找到 {len(id_map)} 张嵌入图片")

    wb = openpyxl.load_workbook(src)
    # 临时目录放在输出文件旁边：系统 Temp 在受限环境里可能不可写
    tmpdir = Path(dst).parent / "_dispimg_tmp"
    tmpdir.mkdir(exist_ok=True)
    converted = missing = 0

    for ws in wb.worksheets:
        pending = []
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if not (isinstance(v, str) and "DISPIMG" in v):
                    continue
                m = DISPIMG_RE.search(v)
                if not m:
                    continue
                img_id = m.group(1)
                data = id_map.get(img_id)
                if data is None:
                    missing += 1
                    continue
                pending.append((cell.row, cell.column, img_id, data))

        for r, c, img_id, data in pending:
            letter = get_column_letter(c)
            png = tmpdir / f"{img_id}.png"
            if not png.exists():
                png.write_bytes(data)

            max_w = max(col_px(ws, letter) - MARGIN * 2, 20)
            max_h = max(row_px(ws, r) - MARGIN * 2, 20)
            with PILImage.open(io.BytesIO(data)) as im:
                w, h = im.size
            scale = min(max_w / w, max_h / h)
            px_w, px_h = int(w * scale), int(h * scale)

            img = XLImage(str(png))
            img.anchor = OneCellAnchor(
                _from=AnchorMarker(col=c - 1, colOff=0, row=r - 1, rowOff=0),
                ext=XDRPositiveSize2D(pixels_to_EMU(px_w), pixels_to_EMU(px_h)),
            )
            ws.add_image(img)
            # 清掉 DISPIMG 公式，否则 WPS 会尝试去 cellimages 找图（已被我们移除）
            ws.cell(row=r, column=c).value = None
            converted += 1

    wb.save(dst)
    print(f"已转换 {converted} 张" + (f"，{missing} 张找不到源文件被跳过" if missing else ""))
    print(f"输出: {dst}")
    return True


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    src, dst = sys.argv[1], sys.argv[2]
    if not Path(src).exists():
        sys.exit(f"文件不存在: {src}")
    convert(src, dst)


if __name__ == "__main__":
    main()
