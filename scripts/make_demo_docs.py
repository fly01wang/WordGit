"""Generate rich demo documents for the WordGit demo workspace."""
from pathlib import Path
import shutil
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
FIX = ROOT / "tests" / "fixtures"
SRC = ROOT / "demo" / "_source"
SRC.mkdir(parents=True, exist_ok=True)

# --- Document 1: thesis chapter ---
# v1 = paper_v1, v2 = paper_v2 (rich diff)
shutil.copyfile(FIX / "paper_v1.docx", SRC / "chapter_v1.docx")
shutil.copyfile(FIX / "paper_v2.docx", SRC / "chapter_v2.docx")

# v3: add conclusion section + a new table row
doc3 = Document(FIX / "paper_v2.docx")
doc3.add_heading("2 结论", level=2)
doc3.add_paragraph("本文提出的协同设计流程在保证结构性能的同时，显著提升了设计效率。")
table = doc3.tables[0]
row = table.add_row()
row.cells[0].text = "设计周期"
row.cells[1].text = "6.5 h"
doc3.save(SRC / "chapter_v3.docx")

# v4: refine the conclusion sentence (checkpoint)
doc4 = Document(SRC / "chapter_v3.docx")
for p in doc4.paragraphs:
    if p.text.startswith("本文提出的协同设计流程"):
        p.text = "本文提出的协同设计流程在保证结构性能的前提下，将整体设计效率提升了约 35%，具有较好的工程应用价值。"
        break
doc4.save(SRC / "chapter_v4.docx")


def styled_doc(title, subtitle, sections):
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "华侨大学 · 机电及自动化学院"
    doc.add_heading(title, level=1)
    p = doc.add_paragraph(subtitle)
    p.runs[0].italic = True
    for heading, paras in sections:
        doc.add_heading(heading, level=2)
        for text in paras:
            doc.add_paragraph(text)
    return doc


# --- Document 2: proposal ---
base = styled_doc("硕士学位论文开题报告", "基于 Voronoi 的多孔人工骨轻量化设计", [
    ("1 研究背景与意义", [
        "多孔结构在定制化人工骨设计中具有重要应用价值，能够在满足力学性能的同时降低应力屏蔽效应。",
        "本文拟围绕多孔人工骨的参数化建模、力学性能分析与增材制造工艺约束展开研究。",
    ]),
    ("2 研究内容", [
        "（1）构建基于 Voronoi 的多孔结构参数化建模方法。",
        "（2）建立有限元分析与实验验证相结合的力学性能评价流程。",
    ]),
])
base.save(SRC / "proposal_v1.docx")

prop2 = styled_doc("硕士学位论文开题报告", "基于 Voronoi 的多孔人工骨轻量化设计", [
    ("1 研究背景与意义", [
        "多孔结构在定制化人工骨设计中具有重要应用价值，能够在满足力学性能的同时有效降低应力屏蔽效应。",
        "本文拟围绕多孔人工骨的参数化建模、力学性能分析与增材制造工艺约束展开研究，并重点解决孔隙率与强度之间的协同优化问题。",
    ]),
    ("2 研究内容", [
        "（1）构建基于 Voronoi 的多孔结构参数化建模方法，并实现关键参数的实时调节。",
        "（2）建立有限元分析与实验验证相结合的力学性能评价流程。",
        "（3）结合 Ti6Al4V 成形工艺约束，对多孔结构进行可制造性优化。",
    ]),
])
prop2.save(SRC / "proposal_v2.docx")

# --- Document 3: defense outline (single initial version) ---
outline = styled_doc("学位论文答辩提纲", "汇报人：研究生 · 2027 届", [
    ("一、研究背景", ["增材制造与定制化植入体的临床需求。", "现有多孔结构设计方法存在的不足。"]),
    ("二、研究内容与方案", ["Voronoi 多孔结构参数化建模。", "力学性能仿真与实验验证。", "面向增材制造的工艺约束优化。"]),
    ("三、预期成果", ["形成一套可复用的多孔人工骨设计流程，并完成论文与专利撰写。"]),
])
outline.save(SRC / "outline_v1.docx")

print("demo source documents written to", SRC)