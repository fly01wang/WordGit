"""Generate small .docx fixtures used by the Node test suite."""
from pathlib import Path
from docx import Document
from docx.shared import Pt

OUT = Path(__file__).parent / "fixtures"
OUT.mkdir(parents=True, exist_ok=True)


def base_doc():
    doc = Document()
    section = doc.sections[0]
    section.header.paragraphs[0].text = "华侨大学 · 课程论文"
    section.footer.paragraphs[0].text = "第 1 页"
    doc.add_heading("面向增材制造的轻量化结构设计", level=1)
    doc.add_paragraph("本文研究面向增材制造的轻量化结构设计方法。")
    doc.add_heading("1 引言", level=2)
    doc.add_paragraph("增材制造为复杂拓扑结构的制造提供了新的可能，但传统设计流程仍存在效率瓶颈。")
    doc.add_paragraph("因此，本文提出一种结合参数化建模与有限元分析的协同设计流程。")
    table = doc.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "数值"
    table.cell(1, 0).text = "质量"
    table.cell(1, 1).text = "120 g"
    table.cell(2, 0).text = "最大应力"
    table.cell(2, 1).text = "85 MPa"
    return doc


doc1 = base_doc()
doc1.save(OUT / "paper_v1.docx")

# v2: edit a sentence, add a paragraph, change a table cell.
doc2 = base_doc()
p = doc2.paragraphs[3]
p.text = "增材制造为复杂拓扑结构的制造提供了新的可能，但传统设计流程仍存在明显的效率瓶颈与重复建模问题。"
doc2.add_paragraph("实验结果表明，新流程可将设计周期缩短约 35%。")
doc2.tables[0].cell(1, 1).text = "108 g"
doc2.save(OUT / "paper_v2.docx")

# v3: formatting-only change (bold a run), content identical to v2.
doc3 = Document(OUT / "paper_v2.docx")
p = doc3.paragraphs[2]
if p.runs:
    p.runs[0].bold = True
else:
    run = p.add_run(p.text)
    p.text = ""
    p._p.append(run._r)
    run.bold = True
doc3.save(OUT / "paper_v3.docx")

# v4: insert a picture into v2 (text identical, only an image is added).
from docx.shared import Inches
from PIL import Image, ImageDraw

img_path = OUT / "chart.png"
img = Image.new("RGB", (240, 120), "#e8f3ec")
draw = ImageDraw.Draw(img)
draw.rectangle([18, 70, 70, 102], fill="#2d6a4f")
draw.rectangle([95, 44, 147, 102], fill="#40916c")
draw.rectangle([172, 22, 224, 102], fill="#74c69d")
draw.line([10, 102, 230, 102], fill="#1b4332", width=3)
img.save(img_path)

doc4 = Document(OUT / "paper_v2.docx")
doc4.add_picture(str(img_path), width=Inches(2.4))
doc4.save(OUT / "paper_v4.docx")

print("fixtures written to", OUT)