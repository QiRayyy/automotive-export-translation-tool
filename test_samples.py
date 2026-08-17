# -*- coding: utf-8 -*-
"""生成第二步测试用样例文件：test.txt / test.xlsx / test.docx"""
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 1) TXT
with open(os.path.join(BASE_DIR, "test.txt"), "w", encoding="utf-8") as f:
    f.write("原版原漆\n无事故\n四驱\n")

# 2) XLSX
try:
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["项目", "描述"])
    ws.append(["车况", "原版原漆"])
    ws.append(["事故", "无事故"])
    ws.append(["驱动", "四驱"])
    wb.save(os.path.join(BASE_DIR, "test.xlsx"))
    print("test.xlsx 已生成")
except Exception as e:
    print("生成 test.xlsx 失败：", e)

# 3) DOCX（含段落与内置表格）
try:
    import docx
    d = docx.Document()
    d.add_paragraph("车辆信息如下：")
    table = d.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "项目"
    table.cell(0, 1).text = "车况"
    table.cell(1, 0).text = "原版原漆"
    table.cell(1, 1).text = "无事故"
    d.add_paragraph("驱动：四驱")
    d.save(os.path.join(BASE_DIR, "test.docx"))
    print("test.docx 已生成（含表格）")
except Exception as e:
    print("生成 test.docx 失败：", e)

print("test.txt 已生成")

# 4) PNG（OCR 测试用，使用 Windows 中文字体）
try:
    from PIL import Image, ImageDraw, ImageFont
    font_path = r"C:\Windows\Fonts\msyh.ttc"
    font = ImageFont.truetype(font_path, 40)
    img = Image.new("RGB", (700, 200), "white")
    draw = ImageDraw.Draw(img)
    draw.text((20, 60), "原版原漆 无事故 四驱", fill="black", font=font)
    img.save(os.path.join(BASE_DIR, "test.png"))
    print("test.png 已生成")
except Exception as e:
    print("生成 test.png 失败：", e)
