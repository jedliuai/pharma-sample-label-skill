"""Generate full-page A4 sample labels from an Excel list, entirely offline."""
import argparse
from datetime import date
from io import BytesIO
import os
from pathlib import Path
import re
import sys
from zipfile import is_zipfile

from openpyxl import load_workbook
from pypdf import PdfReader
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

HEADERS = {
    "品名": ("品名", "产品名称", "名称", "product", "product name"),
    "规格": ("规格", "strength", "specification"),
    "批号": ("批号", "batch", "batch no", "batch no.", "lot"),
    "生产日期": ("生产日期", "生产年月", "mfg date", "mfg"),
    "有效期": ("有效期", "有效期至", "到期日期", "exp date", "exp"),
    "装量": ("装量", "数量", "quantity", "qty"),
}
W, H = A4
CW, CH = W / 2, H / 8
FONT = "LabelFont"


def clean(value):
    return " ".join(str(value).split())


def field(cell, key):
    value = cell.value
    if cell.data_type in ("e", "f") or value is None or not clean(value):
        raise ValueError(f"{cell.coordinate} {key} 缺失、出错或含公式，请提供已确认的值")
    if key in ("生产日期", "有效期"):
        if isinstance(value, date):
            return value.strftime("%m/%Y")
        if not re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", clean(value)):
            raise ValueError(f"{cell.coordinate} {key} 需要 Excel 日期或 MM/YYYY")
    if key == "批号" and not isinstance(value, str):
        if not isinstance(value, int) or value < 0 or value >= 10**15:
            raise ValueError(f"{cell.coordinate} 请将批号按原样录入文本单元格")
        fmt = cell.number_format
        if re.fullmatch("0+", fmt):
            return str(value).zfill(len(fmt))
        if fmt not in ("General", "@"):
            raise ValueError(f"{cell.coordinate} 批号格式不明确，请改用文本")
    return clean(value)


def read_records(path, sheet=None):
    if not is_zipfile(path):
        raise ValueError("无法读取 XLSX，请检查文件是否加密或损坏")
    book = load_workbook(path, data_only=False)
    try:
        if sheet is None and len(book.sheetnames) != 1:
            raise ValueError("有多个工作表，请用 --sheet 指定：" + ", ".join(book.sheetnames))
        ws = book[sheet] if sheet else book.worksheets[0]
        columns = {}
        for key, aliases in HEADERS.items():
            matches = [c.column for c in ws[1] if clean(c.value).lower() in aliases]
            if len(matches) != 1:
                raise ValueError(f"第一行需要唯一的「{key}」列")
            columns[key] = matches[0]
        records = []
        for row in range(2, ws.max_row + 1):
            cells = [ws.cell(row, col) for col in columns.values()]
            if all(c.value is None or not clean(c.value) for c in cells):
                continue
            name, spec, batch, mfg, exp, qty = (
                field(c, k) for c, k in zip(cells, columns)
            )
            records.append((f"{name} {spec}", f"Quantity: {qty}", f"Batch No.: {batch}",
                            f"MFG DATE: {mfg}", f"EXP DATE: {exp}"))
        if not records:
            raise ValueError("未找到产品行")
        return records
    finally:
        book.close()


def register_font(custom=None):
    candidates = [Path(custom)] if custom else [
        Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts/times.ttf",
        Path("/System/Library/Fonts/Supplemental/Times New Roman.ttf"),
        Path("/Library/Fonts/Times New Roman.ttf"),
        Path("/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman.ttf"),
        Path.home() / ".fonts/Times New Roman.ttf",
    ]
    file = next((p for p in candidates if p.is_file()), None)
    if not file:
        raise ValueError("找不到 Times New Roman，请用 --font 指定本机可用的 .ttf 字体")
    pdfmetrics.registerFont(TTFont(FONT, str(file)))
    return pdfmetrics.getFont(FONT)


def layout(record, font):
    for text in record:
        missing = [ch for ch in text if not font.face.charToGlyph.get(ord(ch))]
        if missing:
            raise ValueError(f"字体缺少字符 {missing[0]!r}，请用 --font 指定支持该字符的字体")
    words = record[0].split()
    for size in (12, 11.5, 11, 10.5, 10):
        def width(line):
            return pdfmetrics.stringWidth(line, FONT, size)
        limit = CW - 40
        if max(map(width, record[1:])) > limit:
            continue
        titles = [record[0]]
        if width(record[0]) > limit:
            pairs = [(" ".join(words[:i]), " ".join(words[i:])) for i in range(1, len(words))]
            titles = min(pairs, key=lambda p: max(map(width, p)), default=titles)
            if max(map(width, titles)) > limit:
                continue
        lines = [*titles, *record[1:]]
        gap = .65 if len(titles) == 1 else .35
        leading = min(size * 1.19, (CH - 28.35) / (len(lines) + gap))
        if leading < size * 1.05:
            continue
        top = (len(lines) - 1 + gap) * leading / 2 - size * .30
        return size, [(text, top - (i + (gap if i >= len(titles) else 0)) * leading)
                      for i, text in enumerate(lines)]
    raise ValueError(f"文字过长，无法安全排版：{record[0]}")


def make_pdf(records, copies=4, font_path=None):
    if copies < 1:
        raise ValueError("每款份数必须大于零")
    font = register_font(font_path)
    plans = [layout(r, font) for r in records]
    count = len(records) * copies
    stream = BytesIO()
    canvas = Canvas(stream, pagesize=A4, invariant=1)
    canvas.setTitle("A4 sample labels")
    for start in range(0, count, 16):
        canvas.setLineWidth(.45)
        canvas.setStrokeGray(1 / 3)
        canvas.line(CW, 0, CW, H)
        for i in range(1, 8):
            canvas.line(0, i * CH, W, i * CH)
        for j in range(min(16, count - start)):
            row, col = divmod(j, 2)
            size, lines = plans[(start + j) // copies]
            canvas.setFont(FONT, size)
            for line, dy in lines:
                canvas.drawCentredString((col + .5) * CW, H - (row + .5) * CH + dy, line)
        canvas.showPage()
    canvas.save()
    pdf = PdfReader(stream)
    if len(pdf.pages) != (count + 15) // 16:
        raise ValueError("页数核对失败")
    for i, page in enumerate(pdf.pages):
        expected = [line for k in range(i * 16, min((i + 1) * 16, count))
                    for line, _ in plans[k // copies][1]]
        if [s.strip() for s in page.extract_text().splitlines()] != expected:
            raise ValueError(f"第 {i+1} 页文字核对失败")
    return stream.getvalue()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("xlsx", type=Path)
    parser.add_argument("--sheet")
    parser.add_argument("--copies", type=int, default=4)
    parser.add_argument("--font", type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    path = args.xlsx.resolve(strict=True)
    output = args.output or path.with_name(f"{path.stem}-A4满版标签.pdf")
    if output.suffix.lower() != ".pdf":
        parser.error("输出文件必须为 PDF")
    records = read_records(path, args.sheet)
    data = make_pdf(records, args.copies, args.font)
    with output.open("xb") as f:
        f.write(data)
    total = len(records) * args.copies
    print(f"{len(records)} 行 × {args.copies} 张，共 {total} 张，{(total + 15) // 16} 页")
    print(output.resolve())


if __name__ == "__main__":
    try:
        main()
    except FileExistsError:
        sys.exit("目标文件已存在，请用 --output 指定新文件名。")
    except (ValueError, OSError, KeyError) as error:
        sys.exit(str(error))
