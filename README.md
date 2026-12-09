# 网约车报销单生成器

把一堆网约车票据 PDF 丢进文件夹，一键生成按月分表的报销 Excel。

发票和行程单会自动配对、抽取金额日期、渲染成图片嵌进表格——不用手工抄任何数字。

```
票据/                         报销单/
├── 滴滴_电子发票.pdf   ──▶    ├── 11月上下班打车费报销模板
├── 滴滴_行程单.pdf            └── 12月上下班打车费报销模板
├── T3_电子发票.pdf
└── T3_行程单.pdf
```

![界面截图](docs/screenshot.png)

选好票据文件夹和输出文件夹，点一下「生成 Excel」就行。路径会记住，下次直接点生成。

## 为什么写这个

公司要求按月提交打车费报销单，每次都要手工做这些事：

1. 打开每张发票，抄金额和日期
2. 判断这张票属于哪个月
3. 把发票截图贴进 Excel
4. 改合计公式……

一个月十几笔，容易抄错，也容易漏。所以写了这个工具。

## 功能

- **自动识别票种**：按内容判断是电子发票还是行程单，不看文件名
- **自动配对**：同一笔的发票和行程单按「金额相同 + 日期相近」匹配
- **自动判断月份**：取行程日期，不是开票日期（滴滴常见 12-04 行程、12-07 开票）
- **自动嵌入图片**：PDF 渲染成 PNG，按单元格尺寸缩放后放进 F/G 列
- **自动重算合计**：`=SUM()` 区间跟着行数走，不会漏算
- **图形界面**：双击图标 → 选文件夹 → 点生成

## 安装

推荐用 [uv](https://docs.astral.sh/uv/)（比 pip 快一个数量级）：

```bash
git clone https://github.com/serendipity060921/invoice2sheet.git
cd invoice2sheet
uv sync
```

`uv sync` 会按 `uv.lock` 精确还原依赖，版本和作者环境完全一致。

**不想用 uv 也可以**：

```bash
python -m venv .venv
# Windows
.venv\Scripts\python -m pip install -r requirements.txt
# macOS / Linux
.venv/bin/python -m pip install -r requirements.txt
```

> **国内下载慢？** PyPI 直连大约只有 10KB/s，装 Pillow 要十分钟。
>
> - 用 uv：`uv sync --default-index https://pypi.tuna.tsinghua.edu.cn/simple`
>   （uv 会把 `uv.lock` 的源改成本地镜像，**别把这次改动提交回仓库**）
> - 或用 pip：`pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple`

## 使用

**图形界面**

```bash
uv run pythonw gui.py      # Windows
uv run python gui.py       # macOS / Linux
```

**命令行**

```bash
uv run python scan_folder.py --input 票据文件夹 --output 报销单.xlsx
```

## 文件说明

| 文件 | 作用 |
|---|---|
| `scan_folder.py` | 核心：扫描、解析、配对、生成 Excel |
| `gui.py` | tkinter 图形界面 |
| `dispimg_to_float.py` | 把 WPS「嵌入单元格图片」转成普通浮动图 |
| `invoice2sheet.py` | 备用方案：手工填 CSV 再生成（不依赖 PDF 解析） |

## 支持范围

- ✅ 滴滴出行（电子发票 + 行程单）
- ✅ T3 出行（电子发票 + 行程单）
- ❌ 图片票据（需要 OCR，未实现，会被跳过并提示）
- ⚠️ 其他平台（高德、花小猪等）需要补充解析规则

## 实现上踩过的坑

这几个问题都不在教程里，是调试时一个个撞出来的：

**1. 发票文字是「价 税 合 计」，中间有空格**

PDF 提取出来的标题被拆成单字，正则直接匹配 `价税合计` 会失败，然后错误地匹配到税额。
解法：匹配前把所有空白去掉。

**2. 日期不能转成浮点**

`12-04` 如果写成 `float("12.4")`，Excel 里显示成 `12.40`。
正确做法是 `月 + 日/100` 配 `0.00` 数字格式。

**3. `insert_rows` 不会更新公式**

openpyxl 插入行之后，`=SUM(C2:C10)` 不会自动扩展成 `C2:C11`，新行不计入合计。
必须手动重设区间。

**4. WPS 的嵌入图片会被 openpyxl 清空**

WPS「嵌入单元格」的图片存在 `xl/cellimages.xml`，单元格只有一个 `=DISPIMG()` 公式。
openpyxl 保存时只重建它认识的结构，**图片全部丢失**（实测 6.5MB → 十几 KB）。
`dispimg_to_float.py` 专门处理这个：解析 `cellimages.xml`，把图还原成标准浮动图。

**5. PDF 里的文字是 CID 编码**

电子发票的文本层是 `<32CB381239AC1DDB> Tj` 这种 CID 码，不是可读文字。
需要解析字体的 ToUnicode CMap 才能还原——这部分交给 `pdfminer.six`，不重复造轮子。

## 许可

[MIT](LICENSE)
