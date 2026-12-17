#!/usr/bin/env python3
"""Сборка методических указаний .md -> .docx (pandoc + оформление по образцу прежних МУ) -> .pdf (LibreOffice).

  python3 md2docx.py МУ.md МУ.docx [--pdf]
"""
import re
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "Times New Roman"
MONO = "Courier New"


def set_font(run, size=None, name=FONT, bold=None):
    run.font.name = name
    rpr = run._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold


def para_fmt(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=1.25, before=0, after=0, line=1.0, keep=False):
    f = p.paragraph_format
    p.alignment = align
    f.first_line_indent = Cm(indent) if indent else Cm(0)
    f.space_before, f.space_after = Pt(before), Pt(after)
    f.line_spacing = line
    if keep:
        f.keep_with_next = True


def shade(p, color="E6E6E6"):
    ppr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    ppr.insert_element_before(shd, "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
                              "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
                              "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
                              "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment", "w:outlineLvl",
                              "w:rPr", "w:sectPr", "w:pPrChange")


def table_borders(tbl):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)


def page_number_footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    for t, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if t:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), t)
            r._r.append(fc)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = txt
            r._r.append(it)
    set_font(r, 12)


def build(md, out):
    text = Path(md).read_text(encoding="utf-8")
    # титульный лист: строки до первого заголовка «# » – отдельный блок
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td) / "a.docx"
        subprocess.run(["pandoc", "-f", "markdown-smart-yaml_metadata_block", "-t", "docx", "--no-highlight", "-o", str(tmp)],
                       input=text.encode(), check=True)
        doc = Document(str(tmp))
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(3), Cm(1.5), Cm(2), Cm(2)
    sec.different_first_page_header_footer = True
    page_number_footer(sec)

    body = doc.element.body
    code_paras = []
    in_title = True
    first_h1 = True
    title_lines = 0
    for p in doc.paragraphs:
        style = p.style.name
        ps = p._p.pPr.find(qn("w:pStyle")) if p._p.pPr is not None else None
        if ps is not None and ps.get(qn("w:val")) == "SourceCode":
            style = "Source Code"
        txt = p.text.strip()
        if in_title and not style.startswith("Heading"):
            title_lines += 1
            para_fmt(p, WD_ALIGN_PARAGRAPH.CENTER, 0, after=6)
            big = txt.startswith(("**", "«")) or "МЕТОДИЧЕСКИЕ" in txt
            for r in p.runs:
                set_font(r, 16 if ("МЕТОДИЧЕСКИЕ" in txt or "ТЕКСТ ЛЕКЦИИ" in txt) else 14)
            if txt.startswith("Москва"):
                p.paragraph_format.space_before = Pt(120)
            if "МЕТОДИЧЕСКИЕ" in txt or "ТЕКСТ ЛЕКЦИИ" in txt or txt.startswith("Программа повышения"):
                p.paragraph_format.space_before = Pt(60)
            continue
        if style.startswith("Heading"):
            lvl = int(re.sub(r"\D", "", style) or 1)
            if lvl == 1:
                para_fmt(p, WD_ALIGN_PARAGRAPH.CENTER, 0, before=0 if in_title or first_h1 else 0, after=12, keep=True)
                p.paragraph_format.page_break_before = True
                first_h1 = False
                in_title = False
                for r in p.runs:
                    set_font(r, 14, bold=True)
                    r.font.color.rgb = RGBColor(0, 0, 0)
            else:
                in_title = False
                para_fmt(p, WD_ALIGN_PARAGRAPH.JUSTIFY if lvl > 1 else WD_ALIGN_PARAGRAPH.CENTER, 1.25,
                         before=12, after=6, keep=True)
                for r in p.runs:
                    set_font(r, 14, bold=True)
                    r.font.italic = False
                    r.font.color.rgb = RGBColor(0, 0, 0)
            continue
        in_title = False
        if style in ("Source Code",) or p._p.find(".//" + qn("w:rStyle")) is not None and any(
                rs.get(qn("w:val")) == "VerbatimChar" for rs in p._p.iter(qn("w:rStyle"))) and style == "Source Code":
            pass
        if style == "Source Code":
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in p.runs:
                set_font(r, 10, MONO)
            continue
        # подпись таблицы
        if re.match(r"^Таблица [\dА-ЯA-Z.]+ –", txt):
            para_fmt(p, WD_ALIGN_PARAGRAPH.LEFT, 0, before=6, after=3, keep=True)
            for r in p.runs:
                set_font(r, 14)
            continue
        is_list = p._p.pPr is not None and p._p.pPr.numPr is not None
        para_fmt(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0 if is_list else 1.25, after=0)
        for r in p.runs:
            mono = any(rs.get(qn("w:val")) == "VerbatimChar" for rs in r._r.iter(qn("w:rStyle")))
            set_font(r, 12 if mono else 14, MONO if mono else FONT)
    # блоки кода: оформление через стиль SourceCode (отступ, заливка, рамка); pandoc его не создает
    from docx.enum.style import WD_STYLE_TYPE
    if not any(st.get(qn("w:styleId")) == "SourceCode" for st in doc.styles.element.findall(qn("w:style"))):
        sc = doc.styles.add_style("Source Code", WD_STYLE_TYPE.PARAGRAPH)
        sc.element.set(qn("w:styleId"), "SourceCode")
        sc.font.name, sc.font.size = MONO, Pt(10)
    for stel in doc.styles.element.findall(qn("w:style")):
        if stel.get(qn("w:styleId")) == "SourceCode":
            ppr = stel.find(qn("w:pPr"))
            if ppr is None:
                ppr = OxmlElement("w:pPr"); stel.append(ppr)
            for tag in ("w:pBdr", "w:shd", "w:ind", "w:spacing"):
                for e in ppr.findall(qn(tag)):
                    ppr.remove(e)
            bdr = OxmlElement("w:pBdr")
            for edge in ("top", "left", "bottom", "right"):
                e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
                e.set(qn("w:space"), "4"); e.set(qn("w:color"), "BFBFBF"); bdr.append(e)
            shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "EFEFEF")
            sp = OxmlElement("w:spacing"); sp.set(qn("w:before"), "60"); sp.set(qn("w:after"), "120")
            ind = OxmlElement("w:ind"); ind.set(qn("w:left"), "284"); ind.set(qn("w:right"), "113")
            for e in (bdr, shd, sp, ind):
                ppr.append(e)
    # таблицы
    for t in doc.tables:
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        table_borders(t)
        # ширины столбцов по содержимому (pandoc делит поровну)
        ncol = len(t.columns)
        lens = []
        for c in range(ncol):
            vals = [len(t.cell(r, c).text) for r in range(len(t.rows))]
            longest_word = max((len(w) for r in range(len(t.rows)) for w in t.cell(r, c).text.split()), default=1)
            lens.append(max(sum(vals) / len(vals) * 0.7 + max(vals) * 0.3, longest_word * 1.7, 5))
        total = 16.5
        widths = [total * l / sum(lens) for l in lens]
        small = [i for i, w in enumerate(widths) if w < 1.1]
        if small:
            extra = sum(1.1 - widths[i] for i in small)
            big = [i for i in range(ncol) if i not in small]
            bsum = sum(widths[i] for i in big)
            for i in small:
                widths[i] = 1.1
            for i in big:
                widths[i] -= extra * widths[i] / bsum
        tblPr = t._tbl.tblPr
        for e in tblPr.findall(qn("w:tblW")):
            tblPr.remove(e)
        tw = OxmlElement("w:tblW"); tw.set(qn("w:w"), str(int(total * 567))); tw.set(qn("w:type"), "dxa"); tblPr.append(tw)
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        grid = t._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 567)))
        for row in t.rows:
            for c, cell in enumerate(row.cells):
                cell.width = Cm(widths[c])
        for ri, row in enumerate(t.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    para_fmt(p, WD_ALIGN_PARAGRAPH.CENTER if ri == 0 else WD_ALIGN_PARAGRAPH.LEFT, 0)
                    for r in p.runs:
                        mono = any(rs.get(qn("w:val")) == "VerbatimChar" for rs in r._r.iter(qn("w:rStyle")))
                        set_font(r, 11 if mono else 12, MONO if mono else FONT, bold=True if ri == 0 else None)
    # стили по умолчанию
    st = doc.styles["Normal"]
    st.font.name, st.font.size = FONT, Pt(14)
    doc.core_properties.title = Path(out).stem.replace("_", " ")
    doc.save(out)


if __name__ == "__main__":
    md, out = sys.argv[1], sys.argv[2]
    build(md, out)
    if "--pdf" in sys.argv:
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(Path(out).parent), out],
                       check=True, capture_output=True, timeout=240)
    print("ok", out)
