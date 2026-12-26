"""Write a demonstration workbook with fictional entries in the current directory."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font

def demo():
    book = Workbook()
    sheet = book.active
    sheet.title = "Samples"
    sheet.append(["序号", "品名", "规格", "批号", "生产日期", "有效期", "装量"])
    for i, (name, size) in enumerate([
        ("Cedar Sample", "10g"), ("Amber Sample", "20g"),
        ("Indigo Sample", "30g"), ("Willow Sample", "40g")
    ], 1):
        sheet.append([i, name, size, f"DEMO-{i:03}", "01/2026", "01/2028", "10 pcs"])
    for row in sheet.rows:
        for cell in row:
            cell.font = Font(name="Times New Roman", size=10)
    for col, width in zip("ABCDEFG", [8, 26, 12, 18, 15, 15, 12]):
        sheet.column_dimensions[col].width = width
    return book


if __name__ == "__main__":
    with Path("demo.xlsx").open("xb") as file:
        demo().save(file)
