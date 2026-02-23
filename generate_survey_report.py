from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

# Title
title = doc.add_heading('課程滿意度問卷調查結果', level=1)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph('')

# Data
questions = [
    "課程時間長短適中",
    "我覺得課程整體氣氛輕鬆且愉快",
    "我覺得課程豐富又有趣",
    "我喜歡授課老師帶領課程的方式",
    "我喜歡實作課程",
    "我覺得課程規劃的內容對我未來的學習有幫助",
    "我會再想參加類似的潛能營",
]

data = [
    [13, 8, 6, 2, 0],
    [13, 7, 8, 1, 0],
    [18, 5, 6, 0, 0],
    [15, 6, 7, 1, 0],
    [17, 6, 6, 0, 0],
    [19, 5, 4, 0, 1],
    [11, 9, 7, 1, 1],
]

headers = ["題號", "題目", "非常同意", "同意", "普通", "不同意", "非常不同意"]

# --- Table 1: Percentage table ---
doc.add_heading('各題百分比統計', level=2)
doc.add_paragraph(f'填答人數：29 人')

table = doc.add_table(rows=1 + len(questions), cols=len(headers), style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER

# Header row
for i, h in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.text = h
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in paragraph.runs:
            run.bold = True
            run.font.size = Pt(10)

# Data rows
for row_idx, (q, d) in enumerate(zip(questions, data)):
    total = sum(d)
    row = table.rows[row_idx + 1]
    row.cells[0].text = str(row_idx + 1)
    row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    row.cells[1].text = q
    for col_idx, val in enumerate(d):
        pct = val / total * 100
        cell = row.cells[col_idx + 2]
        cell.text = f"{pct:.1f}%\n({val}人)"
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.size = Pt(10)

# Set column widths
for row in table.rows:
    row.cells[0].width = Cm(1.2)
    row.cells[1].width = Cm(6)
    for i in range(2, 7):
        row.cells[i].width = Cm(2.2)

doc.add_paragraph('')

# --- Table 2: Positive rating summary ---
doc.add_heading('正面評價比例（非常同意 + 同意）', level=2)

table2 = doc.add_table(rows=1 + len(questions), cols=3, style='Table Grid')
table2.alignment = WD_TABLE_ALIGNMENT.CENTER

for i, h in enumerate(["題號", "題目", "正面比例"]):
    cell = table2.rows[0].cells[i]
    cell.text = h
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in paragraph.runs:
            run.bold = True
            run.font.size = Pt(10)

for row_idx, (q, d) in enumerate(zip(questions, data)):
    total = sum(d)
    positive = (d[0] + d[1]) / total * 100
    row = table2.rows[row_idx + 1]
    row.cells[0].text = str(row_idx + 1)
    row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    row.cells[1].text = q
    row.cells[2].text = f"{positive:.1f}%"
    row.cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

for row in table2.rows:
    row.cells[0].width = Cm(1.2)
    row.cells[1].width = Cm(8)
    row.cells[2].width = Cm(3)

output_path = "/home/user/memories-2026/課程滿意度問卷結果.docx"
doc.save(output_path)
print(f"Word 檔已儲存至: {output_path}")
