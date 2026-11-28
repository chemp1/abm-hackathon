"""Markdown → Word для процессуальных документов и отчётов.

  python md2docx.py <файл.md> [--out файл.docx] [--landscape] [--compact]

Поддерживает: заголовки #..###, абзацы, списки (-, *, 1.), таблицы |…|, **жирный**, *курсив*.
Оформление: Times New Roman 14 (в таблицах 11), А4, поля 3/1.5/2/2 см, интервал 1.15,
абзацный отступ 1.25 см. Таблицы с большим числом колонок удобнее в --landscape.
--compact — для шпаргалок: TNR 12 (таблицы 10), одинарный интервал, поля 1.5 см.
"""
import os, re, sys, argparse

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

INLINE = re.compile(r"(\*\*[^*]+\*\*|\*[^*\s][^*]*\*|`[^`]+`)")


COMPACT = False


def add_runs(par, text, size=None):
    for part in INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = par.add_run(part[2:-2]); r.bold = True
        elif part.startswith("`") and part.endswith("`"):
            r = par.add_run(part[1:-1])
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = par.add_run(part[1:-1]); r.italic = True
        else:
            r = par.add_run(part)
        if size:
            r.font.size = Pt(size)


def setup(doc, landscape):
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    st.font.size = Pt(12 if COMPACT else 14)
    pf = st.paragraph_format
    pf.line_spacing = 1.0 if COMPACT else 1.15
    pf.space_after = Pt(2 if COMPACT else 4)
    for name in ("Heading 1", "Heading 2", "Heading 3"):
        h = doc.styles[name]
        h.font.name = "Times New Roman"
        h.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        h.font.color.rgb = None
        h.font.size = Pt({"Heading 1": 16, "Heading 2": 14, "Heading 3": 14}[name])
        h.font.bold = True
    s = doc.sections[0]
    if landscape:
        s.orientation = WD_ORIENT.LANDSCAPE
        s.page_width, s.page_height = Cm(29.7), Cm(21)
    else:
        s.page_width, s.page_height = Cm(21), Cm(29.7)
    if COMPACT:
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(1.5)
    else:
        s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Cm(3), Cm(1.5), Cm(2), Cm(2)


def flush_table(doc, rows):
    rows = [r for r in rows if not re.fullmatch(r"\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?", r.strip())]
    cells = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    n = max(len(c) for c in cells)
    t = doc.add_table(rows=len(cells), cols=n)
    t.style = "Table Grid"
    for i, row in enumerate(cells):
        for j in range(n):
            txt = row[j] if j < len(row) else ""
            p = t.cell(i, j).paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            for k, line in enumerate(re.split(r"<br\s*/?>", txt)):
                if k:
                    p = t.cell(i, j).add_paragraph()
                add_runs(p, line, size=10 if COMPACT else 11)
                if i == 0:
                    for r in p.runs:
                        r.bold = True
    # ширина колонок по содержимому: «№» узкая, текстовые — широкие
    sec = doc.sections[-1]
    avail = sec.page_width - sec.left_margin - sec.right_margin
    weight = [max(8, min(60, max(len(r[j]) if j < len(r) else 0 for r in cells))) for j in range(n)]
    total = sum(weight)
    t.autofit = False
    for j in range(n):
        w = int(avail * weight[j] / total)
        for row in t.rows:
            row.cells[j].width = w
    doc.add_paragraph()


def convert(src, dst, landscape=False):
    doc = Document()
    setup(doc, landscape)
    table = []
    for raw in open(src, encoding="utf-8").read().splitlines():
        line = raw.rstrip()
        if line.lstrip().startswith("|"):
            table.append(line)
            continue
        if table:
            flush_table(doc, table)
            table = []
        if not line.strip():
            continue
        m = re.match(r"^(#{1,3})\s+(.*)", line)
        if m:
            doc.add_heading(m.group(2).strip(), level=len(m.group(1)))
            continue
        if re.fullmatch(r"\s*(-{3,}|\*{3,})\s*", line):
            continue
        m = re.match(r"^(\s*)([-*•]|\d+[.)])\s+(.*)", line)
        if m:
            style = "List Number" if m.group(2)[0].isdigit() else "List Bullet"
            p = doc.add_paragraph(style=style)
            p.paragraph_format.left_indent = Cm(0.75 + 0.75 * (len(m.group(1)) // 2))
            add_runs(p, m.group(3))
            continue
        if line.startswith(">"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(1)
            add_runs(p, line.lstrip("> "))
            continue
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(1.25)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_runs(p, line.strip())
    if table:
        flush_table(doc, table)
    doc.save(dst)
    print(f"✓ {os.path.basename(dst)}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--out")
    ap.add_argument("--landscape", action="store_true")
    ap.add_argument("--compact", action="store_true")
    a = ap.parse_args()
    COMPACT = a.compact
    convert(a.src, a.out or os.path.splitext(a.src)[0] + ".docx", a.landscape)
