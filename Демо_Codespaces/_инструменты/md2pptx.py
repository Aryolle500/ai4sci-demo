#!/usr/bin/env python3
"""Сборка презентации лекции из .md (формат «## Слайд N. …» + «> **Комментарий лектора.**»)
в оформлении исходной презентации: тема, макеты, нижний колонтитул берутся из базового .pptx.

  python md2pptx.py lecture.md base.pptx out.pptx --img-dir DIR
"""
import argparse
import math
import re
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

TX1, ACC1, ACC2, ACC3, ACC4, BG1, BG2 = (MSO_THEME_COLOR.TEXT_1, MSO_THEME_COLOR.ACCENT_1, MSO_THEME_COLOR.ACCENT_2,
                                          MSO_THEME_COLOR.ACCENT_3, MSO_THEME_COLOR.ACCENT_4, MSO_THEME_COLOR.BACKGROUND_1,
                                          MSO_THEME_COLOR.BACKGROUND_2)
GREY_TXT = RGBColor(0xC9, 0xCB, 0xD6)
NUM_GREY = RGBColor(0x9A, 0xA0, 0xB5)
DARK = RGBColor(0x18, 0x1A, 0x2A)
HDR_GREY = RGBColor(0x7A, 0x7F, 0x8E)
LINE_GREY = RGBColor(0xC9, 0xCB, 0xD6)

L, W = 0.6, 12.1          # левое поле и ширина содержимого, дюймы
BOTTOM = 6.38             # нижняя граница содержимого
CW = 0.0072               # ширина символа на 1 pt, дюймы (Arial, кириллица, оценка)


# ---------------- разбор Markdown ----------------
def parse(md):
    slides = []
    for m in re.finditer(r"^## Слайд (\d+)\. (.+?)\n(.*?)(?=^## Слайд |\Z)", md, re.S | re.M):
        num, title, body = int(m.group(1)), m.group(2).strip(), m.group(3)
        body = re.sub(r"\n---\s*$", "", body.strip())
        comment = ""
        if "> **Комментарий лектора.**" in body:
            body, comment = body.split("> **Комментарий лектора.**", 1)
            comment = "\n".join(l[1:].strip() if l.startswith(">") else l for l in comment.strip().splitlines())
        slides.append({"num": num, "title": title, "body": body.strip(), "comment": comment.strip()})
    return slides


def blocks_of(body):
    lines, out, i = body.splitlines(), [], 0
    while i < len(lines):
        ln = lines[i].rstrip()
        if not ln.strip():
            i += 1
            continue
        if ln.startswith("```"):
            j = i + 1
            while j < len(lines) and not lines[j].startswith("```"):
                j += 1
            out.append(("code", lines[i + 1:j]))
            i = j + 1
            continue
        if ln.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                    rows.append(cells)
                i += 1
            out.append(("table", rows))
            continue
        m = re.match(r"\[\[(\w+):\s*(.*)\]\]$", ln.strip())
        if m:
            out.append((m.group(1), m.group(2)))
            i += 1
            continue
        if re.match(r"^(\s*[-•]\s+|\s*\d+\.\s+)", ln):
            items = []
            while i < len(lines) and lines[i].strip() and (re.match(r"^(\s*[-•]\s+|\s*\d+\.\s+)", lines[i])
                                                           or (items and lines[i].startswith("  "))):
                if re.match(r"^(\s*[-•]\s+|\s*\d+\.\s+)", lines[i]):
                    items.append(lines[i].strip())
                else:
                    items[-1] += " " + lines[i].strip()
                i += 1
            out.append(("list", items))
            continue
        if re.match(r"^Источник(и)?( методики)?:", ln.strip()):
            out.append(("source", ln.strip()))
            i += 1
            continue
        out.append(("para", ln.strip()))
        i += 1
    return out


def runs_of(text):
    """'a **b** c' -> [(a,False),(b,True),(c,False)]; `код` – без изменений, без кавычек."""
    text = text.replace("`", "").replace("▶", "►")
    parts = re.split(r"\*\*(.+?)\*\*", text)
    return [(p, k % 2 == 1) for k, p in enumerate(parts) if p]


# ---------------- примитивы ----------------
def tb(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    s = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = s.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    return s, tf


def add_runs(p, text, size, color=TX1, bold=False, rgb=None, font=None):
    for t, b in runs_of(text):
        r = p.add_run()
        r.text = t
        r.font.size = Pt(size)
        r.font.bold = bold or b
        if font:
            r.font.name = font
        if rgb is not None:
            r.font.color.rgb = rgb
        else:
            r.font.color.theme_color = color


def rect(slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.theme_color = color
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def bullet(p, numbered=None):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", "228600")
    pPr.set("indent", "-228600")
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for e in pPr.findall(qn(tag)):
            pPr.remove(e)
    if numbered:
        e = pPr.makeelement(qn("a:buAutoNum"), {"type": "arabicPeriod"})
    else:
        e = pPr.makeelement(qn("a:buChar"), {"char": "•"})
    pPr.append(e)


def lines_needed(text, size, width):
    text = text.replace("**", "").replace("`", "")
    per = max(1, int(width / (size * CW)))
    return sum(max(1, math.ceil(len(seg) / per)) for seg in text.split("\n"))


def line_h(size):
    return size * 1.22 / 72


# ---------------- блоки: высота и отрисовка ----------------
def table_layout(rows, size, width=W):
    ncol = max(len(r) for r in rows)
    rows = [r + [""] * (ncol - len(r)) for r in rows]
    weights = []
    for c in range(ncol):
        lens = [len(r[c].replace("**", "")) for r in rows]
        weights.append(max(6, min(60, (sum(lens) / len(lens)) * 0.6 + max(lens) * 0.4)))
    tot = sum(weights)
    widths = [width * w_ / tot for w_ in weights]
    # не уже самого длинного слова столбца
    mins = [max(len(wd) for r in rows[1:] or rows for wd in (r[c].replace("**", "").split() or [""])) * size * CW * 1.3 + 0.2
            for c in range(ncol)]
    for _ in range(3):
        short = [c for c in range(ncol) if widths[c] < mins[c]]
        if not short:
            break
        need = sum(mins[c] - widths[c] for c in short)
        donors = [c for c in range(ncol) if c not in short]
        dsum = sum(widths[c] for c in donors)
        for c in short:
            widths[c] = mins[c]
        for c in donors:
            widths[c] -= need * widths[c] / dsum
    heights = []
    for k, r in enumerate(rows):
        fs = 10 if k == 0 else size
        n = max(lines_needed(r[c], fs, widths[c] - 0.17) for c in range(ncol))
        heights.append(n * line_h(fs) + 0.17)
    return rows, widths, heights


def block_height(kind, data, scale):
    if kind == "table":
        return sum(table_layout(data, 14 * scale)[2]) + 0.05
    if kind == "list":
        fs = 15 * scale
        return sum(lines_needed(re.sub(r"^(\d+\.|[-•])\s+", "", it), fs, W - 0.6) for it in data) * line_h(fs) * 1.12 + 0.3
    if kind == "para":
        fs = 15 * scale
        return lines_needed(data, fs, W) * line_h(fs) + 0.08
    if kind == "code":
        fs = max(9, 12 * scale)
        return len(data) * line_h(fs) * 1.02 + 0.25
    if kind == "flow":
        return 1.05
    if kind == "stats":
        return 1.3
    if kind == "img":
        return float(data.split("|")[1]) if "|" in data else 2.5
    if kind == "ask":
        fs = 13.5 * scale
        return max(0.6, lines_needed("Вопрос аудитории. " + data, fs, W - 0.5) * line_h(fs) + 0.25)
    return 0


def draw_table(slide, rows, x, y, scale, width=W):
    size = 14 * scale
    rows, widths, heights = table_layout(rows, size, width)
    gs = slide.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y), Inches(width), Inches(sum(heights)))
    tbl = gs.table
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow"):
        tblPr.set(a, "0")
    st = tblPr.find(qn("a:tableStyleId"))
    if st is not None:
        tblPr.remove(st)
    for c, w_ in enumerate(widths):
        tbl.columns[c].width = Inches(w_)
    for r, row in enumerate(rows):
        tbl.rows[r].height = Inches(heights[r])
        for c, txt in enumerate(row):
            cell = tbl.cell(r, c)
            cell.margin_left = cell.margin_right = Emu(76200)
            cell.margin_top = cell.margin_bottom = Emu(45720)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            if r == 0:
                add_runs(p, txt.upper().replace("**", ""), 10, bold=True, rgb=HDR_GREY)
            else:
                add_runs(p, txt, size, bold=(c == 0 and len(widths) > 2 and len(txt) < 60), rgb=DARK)
            tcPr = cell._tc.get_or_add_tcPr()
            for tag in ("a:lnL", "a:lnR", "a:lnT"):
                ln = tcPr.makeelement(qn(tag), {"w": "0"})
                ln.append(ln.makeelement(qn("a:noFill"), {}))
                tcPr.append(ln)
            lnB = tcPr.makeelement(qn("a:lnB"), {"w": "12700" if r == 0 else "6350"})
            sf = lnB.makeelement(qn("a:solidFill"), {})
            sf.append(sf.makeelement(qn("a:srgbClr"), {"val": "181A2A" if r == 0 else "C9CBD6"}))
            lnB.append(sf)
            tcPr.append(lnB)
            tcPr.append(tcPr.makeelement(qn("a:noFill"), {}))
    return sum(heights)


def draw_list(slide, items, x, y, h, scale):
    rect(slide, x, y, W, h, BG2)
    _, tf = tb(slide, x + 0.17, y + 0.12, W - 0.34, h - 0.2)
    numbered = all(re.match(r"\d+\.", it) for it in items)
    fs = 15 * scale
    for k, it in enumerate(items):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        bullet(p, numbered)
        p.space_before = Pt(4)
        add_runs(p, re.sub(r"^(\d+\.|[-•])\s+", "", it), fs)


def draw_para(slide, text, x, y, h, scale):
    _, tf = tb(slide, x, y, W, h)
    add_runs(tf.paragraphs[0], text, 15 * scale)


def draw_code(slide, lines, x, y, h, scale):
    rect(slide, x, y, W, h, TX1)
    _, tf = tb(slide, x + 0.2, y + 0.12, W - 0.4, h - 0.2)
    for k, ln in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = ln if ln else " "
        r.font.size = Pt(max(9, 12 * scale))
        r.font.name = "Consolas"
        r.font.color.theme_color = BG1


def draw_flow(slide, spec, x, y):
    items = [s.split("::") for s in spec.split("|")]
    n, gap = len(items), 0.3
    bw = (W - gap * (n - 1)) / n
    for k, it in enumerate(items):
        bx = x + k * (bw + gap)
        rect(slide, bx, y, bw, 1.0, ACC1 if k % 2 == 0 else ACC2)
        _, tf = tb(slide, bx + 0.08, y, bw - 0.16, 1.0, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_runs(p, it[0].strip(), 13 if n <= 4 else 12, color=BG1, bold=True)
        if len(it) > 1:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            add_runs(p2, it[1].strip(), 10, color=BG1)
        if k < n - 1:
            rect(slide, bx + bw + 0.03, y + 0.38, 0.24, 0.26, ACC3, MSO_SHAPE.RIGHT_ARROW)


def draw_stats(slide, spec, x, y):
    items = [s.split("::") for s in spec.split("|")]
    n, gap = len(items), 0.25
    bw = (W - gap * (n - 1)) / n
    for k, it in enumerate(items):
        bx = x + k * (bw + gap)
        rect(slide, bx, y, bw, 1.25, ACC4 if k == n - 1 else (ACC1 if k % 2 == 0 else ACC2))
        _, tf = tb(slide, bx + 0.2, y + 0.12, bw - 0.4, 1.0)
        add_runs(tf.paragraphs[0], it[0].strip(), 28 if len(it[0].strip()) < 10 else 22, color=BG1, bold=True)
        p2 = tf.add_paragraph()
        add_runs(p2, it[1].strip() if len(it) > 1 else "", 11, color=BG1)


def draw_img(slide, spec, x, y, img_dir):
    name, h = (spec.split("|") + ["2.5"])[:2]
    path = Path(img_dir) / name.strip()
    h = float(h)
    iw, ih = Image.open(path).size
    w = min(W, h * iw / ih)
    h = w * ih / iw
    slide.shapes.add_picture(str(path), Inches(x + (W - w) / 2), Inches(y), Inches(w), Inches(h))
    return h


def draw_ask(slide, text, x, y, h, scale):
    rect(slide, x, y, W, h, ACC4)
    _, tf = tb(slide, x + 0.25, y, W - 0.5, h, MSO_ANCHOR.MIDDLE)
    p = tf.paragraphs[0]
    add_runs(p, "**Вопрос аудитории.** " + text, 13.5 * scale, color=BG1)


# ---------------- слайды ----------------
def kicker_of(title):
    t = re.sub(r"^\d{2}\s*·\s*", "", title)
    if t.startswith("▶"):
        return "ДЕМОНСТРАЦИЯ"
    return t.split(":")[0].upper()[:70]


def number(slide, n, dark=False):
    _, tf = tb(slide, 11.25, 7.0, 0.6, 0.3, MSO_ANCHOR.MIDDLE)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    add_runs(p, str(n), 9, color=ACC3)


def build(md_path, base, out, img_dir, lecture_label):
    prs = Presentation(base)
    layouts = {l.name: l for l in prs.slide_layouts}
    sld = prs.slides._sldIdLst
    for s in list(sld):
        prs.part.drop_rel(s.rId)
        sld.remove(s)
    slides = parse(Path(md_path).read_text(encoding="utf-8"))
    warnings = []
    for sd in slides:
        title, body, n = sd["title"], sd["body"], sd["num"]
        if title.startswith("Титульный"):
            s = prs.slides.add_slide(layouts["TITLE_DARK"])
            lines = [l.strip("*").strip() for l in body.splitlines() if l.strip()]
            _, tf = tb(s, 0.75, 2.55, 8.5, 0.6)
            add_runs(tf.paragraphs[0], lines[0], 13, rgb=GREY_TXT)
            _, tf = tb(s, 0.75, 3.3, 11.8, 1.1)
            add_runs(tf.paragraphs[0], lines[1], 26, color=BG1, bold=True)
            _, tf = tb(s, 0.75, 4.75, 10, 0.45)
            add_runs(tf.paragraphs[0], lines[2], 18, color=BG1)
            _, tf = tb(s, 0.75, 6.55, 10, 0.35)
            add_runs(tf.paragraphs[0], lines[3], 12, rgb=NUM_GREY)
        elif title == "Выводы":
            s = prs.slides.add_slide(layouts["SECTION_DARK"])
            _, tf = tb(s, 0.75, 0.55, 11, 0.7)
            add_runs(tf.paragraphs[0], "Выводы", 30, color=BG1, bold=True)
            items = [re.sub(r"^\d+\.\s*", "", l.strip()) for l in body.splitlines() if re.match(r"\d+\.", l.strip())]
            step = min(0.98, 5.4 / len(items))
            fs = 16 if len(items) <= 5 else 15
            for k, it in enumerate(items):
                yy = 1.45 + k * step
                _, tf = tb(s, 0.75, yy, 0.8, step - 0.1)
                add_runs(tf.paragraphs[0], f"{k + 1:02d}", 20, rgb=NUM_GREY, bold=True)
                _, tf = tb(s, 1.6, yy, 11, step - 0.1)
                add_runs(tf.paragraphs[0], it, fs, color=BG1)
            number(s, n, True)
        else:
            s = prs.slides.add_slide(layouts["CONTENT"])
            _, tf = tb(s, L, 0.35, 12, 0.3, MSO_ANCHOR.MIDDLE)
            r = tf.paragraphs[0].add_run()
            r.text = kicker_of(title)
            r.font.size, r.font.bold = Pt(10), True
            r.font.color.theme_color = ACC3
            r._r.get_or_add_rPr().set("spc", "200")
            bl = blocks_of(body)
            head = title
            if bl and bl[0][0] == "para" and re.fullmatch(r"\*\*.+\*\*", bl[0][1]):
                head = bl[0][1].strip("*")
                bl = bl[1:]
            elif title.startswith("Источники"):
                head = "Литература к лекции"
            head = re.sub(r"^\d{2}\s*·\s*", "", head).replace("▶", "►")
            hs = 22 if len(head) < 75 else 19
            hl = lines_needed(head, hs * 1.15, W)
            _, tf = tb(s, L, 0.62, W, hl * line_h(hs))
            add_runs(tf.paragraphs[0], head, hs, bold=True)
            y0 = 0.62 + hl * line_h(hs) + 0.3
            sources = [d for k, d in bl if k == "source"]
            bl = [b for b in bl if b[0] != "source"]
            bottom = BOTTOM - (0.12 * len(sources) if sources else 0)
            if title.startswith("Источники"):
                items = [d for k, d in bl if k == "list"]
                items = items[0] if items else []
                fs = 10.5 if len(items) <= 11 else 9.5
                _, tf = tb(s, L, y0, W, bottom - y0)
                for k, it in enumerate(items):
                    p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                    p.space_before = Pt(3)
                    add_runs(p, it, fs)
            else:
                gap = 0.14
                scale = 1.12
                while True:
                    hs_ = [block_height(k, d, scale) for k, d in bl]
                    total = sum(hs_) + gap * (len(bl) - 1)
                    if total <= bottom - y0 or scale <= 0.66:
                        break
                    scale -= 0.04
                if total > bottom - y0 + 0.05:
                    warnings.append(f"слайд {n}: не помещается ({total:.2f} > {bottom - y0:.2f})")
                y = y0
                for (k, d), h in zip(bl, hs_):
                    if k == "table":
                        h = draw_table(s, d, L, y, scale)
                    elif k == "list":
                        draw_list(s, d, L, y, h, scale)
                    elif k == "para":
                        draw_para(s, d, L, y, h, scale)
                    elif k == "code":
                        draw_code(s, d, L, y, h, scale)
                    elif k == "flow":
                        draw_flow(s, d, L, y)
                    elif k == "stats":
                        draw_stats(s, d, L, y)
                    elif k == "img":
                        h = draw_img(s, d, L, y, img_dir)
                    elif k == "ask":
                        draw_ask(s, d, L, y, h, scale)
                    y += h + gap
            if sources:
                _, tf = tb(s, L, 6.45, W, 0.4, MSO_ANCHOR.BOTTOM)
                for k, src in enumerate(sources):
                    p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                    add_runs(p, src, 8.5, color=ACC3)
            number(s, n)
        if sd["comment"]:
            s.notes_slide.notes_text_frame.text = sd["comment"].replace("**", "")
    prs.save(out)
    for w_ in warnings:
        print("ВНИМАНИЕ:", w_, file=sys.stderr)
    print(f"{out}: слайдов {len(slides)}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("md")
    ap.add_argument("base")
    ap.add_argument("out")
    ap.add_argument("--img-dir", default=".")
    a = ap.parse_args()
    build(a.md, a.base, a.out, a.img_dir, "")
