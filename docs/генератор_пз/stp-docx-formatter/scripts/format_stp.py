#!/usr/bin/env python3
"""Format a Word (.docx) document according to СТП 01–2024 (БГУИР), section 2.

    python3 format_stp.py INPUT.docx OUTPUT.docx [--report REPORT.md]
                          [--kind diploma|coursework] [--line-spacing single|exact18]
                          [--no-h1-new-page] [--no-clause-blank] [--front-pages N]

What it does (see SKILL.md for the rules it implements):
  * page: A4, margins L30 / R15 / T20 / B20 mm, page number bottom-right 10 mm from the edge,
    no number on title page / abstract / task (numbers start at СОДЕРЖАНИЕ, counted continuously);
  * styles: Times New Roman 14, justified, indent 1.25 cm, single spacing; headings, captions, TOC styles;
  * recognises section/subsection headings, unnumbered headings (ВВЕДЕНИЕ …), appendices,
    figure/table captions, formulas (OMML), lists, bibliography, notes, tables, pictures;
  * cleans manual formatting (fake indents, blank lines, fonts, colours) and prints a report with
    everything that needs human attention (missing parts, unreferenced figures, gaps in numbering …).
It never invents content: missing parts (title page, abstract …) are only reported.
"""
from __future__ import annotations

import argparse
import copy
import re
import sys
from collections import Counter, defaultdict

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.text.paragraph import Paragraph

# --------------------------------------------------------------------------- configuration
FONT = "Times New Roman"
SIZE_PT = 14
MARGIN_MM = {"left": 30, "right": 15, "top": 20, "bottom": 20}
FOOTER_MM = 10
INDENT_CM = 1.25
TEXT_WIDTH_CM = 21.0 - 3.0 - 1.5          # 16.5 cm for portrait A4
EN_DASH = "–"

# letters for lettered enumerations (ГОСТ 2.105: without ё з й о ч ъ ы ь)
RU_LETTERS = "абвгдежиклмнпрстуфхцшщэюя"

UNNUMBERED = {
    "содержание": "toc_heading",
    "реферат": "abstract_heading",
    "введение": "unnum",
    "предисловие": "unnum",
    "заключение": "unnum",
    "список использованных источников": "biblio_heading",
    "список литературы": "biblio_heading",
    "библиографический список": "biblio_heading",
    "перечень условных обозначений, символов и терминов": "unnum",
    "перечень условных обозначений": "unnum",
    "перечень сокращений": "unnum",
    "перечень элементов": "unnum",
    "ведомость документов": "unnum",
    "приложения": "unnum",
}
SPECIAL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "cambria math", "webdings",
                 "ms gothic", "ms mincho", "segoe ui symbol"}

RE_H1 = re.compile(r"^(\d{1,2})\.?\s+(\S.*)$")
RE_H2 = re.compile(r"^(\d{1,2}\.\d{1,2})\.?\s+(\S.*)$")
RE_H3 = re.compile(r"^(\d{1,2}\.\d{1,2}\.\d{1,2})\.?\s+(\S.*)$")
RE_CLAUSE = re.compile(r"^\d{1,2}(?:\.\d{1,3}){2,4}\s+\S")
RE_FIG = re.compile(r"^\s*(?:Рисунок|Рис\.)\s*([А-ЯA-Z]?\d+(?:\.\d+)?)\s*([–—\-.:])\s*(\S.*)$", re.S)
RE_TAB = re.compile(r"^\s*(?:Таблица|Табл\.)\s*([А-ЯA-Z]?\d+(?:\.\d+)?)\s*([–—\-.:])\s*(\S.*)$", re.S)
RE_TAB_CONT = re.compile(r"^\s*Продолжение\s+таблицы\s+([А-ЯA-Z]?\d+(?:\.\d+)?)\.?\s*$", re.I)
RE_APPX = re.compile(r"^\s*ПРИЛОЖЕНИЕ\s+([А-ЯЁA-Z])\b", re.I)
RE_APPX_KIND = re.compile(r"^\(\s*(обязательное|рекомендуемое|справочное|информационное)\s*\)$", re.I)
RE_FORMULA_NO = re.compile(r"^[,.;]?\s*\(\s*([А-ЯA-Z]?\d+(?:\.\d+)?)\s*\)\s*$")
RE_DASH_ITEM = re.compile(r"^[–—−\-]\s*(?=[A-Za-zА-Яа-яЁё«\"(])")
RE_NOTE = re.compile(r"^\s*Примечани[ея]")


class Report:
    def __init__(self):
        self.fixes = Counter()
        self.warns: list[str] = []
        self.notes: list[str] = []

    def fix(self, what: str, n: int = 1):
        self.fixes[what] += n

    def warn(self, msg: str):
        if msg not in self.warns:
            self.warns.append(msg)

    def note(self, msg: str):
        if msg not in self.notes:
            self.notes.append(msg)

    def markdown(self) -> str:
        out = ["# Отчёт об оформлении по СТП 01–2024", ""]
        out.append("## Что исправлено")
        if self.fixes:
            for k, v in self.fixes.most_common():
                out.append(f"- {k}: {v}")
        else:
            out.append("- (изменений не потребовалось)")
        out.append("")
        out.append("## Требует внимания человека")
        if self.warns:
            out += [f"- {w}" for w in self.warns]
        else:
            out.append("- замечаний нет")
        if self.notes:
            out += ["", "## Примечания", *[f"- {n}" for n in self.notes]]
        return "\n".join(out) + "\n"


# --------------------------------------------------------------------------- low-level XML helpers
def el_text(p_el) -> str:
    """Text of a paragraph element (tabs as \\t, line breaks as \\n); math is ignored."""
    parts = []
    for node in p_el.iter():
        tag = node.tag
        if tag == qn("w:t"):
            parts.append(node.text or "")
        elif tag == qn("w:tab") and node.getparent().tag == qn("w:r"):
            parts.append("\t")
        elif tag == qn("w:br") and node.get(qn("w:type")) in (None, "textWrapping"):
            parts.append("\n")
    return "".join(parts)


def text_nodes(p_el):
    return [t for t in p_el.iter(qn("w:t"))
            if not any(a.tag in (qn("w:del"), qn("w:moveFrom")) for a in t.iterancestors())]


def set_t(t, text: str):
    t.text = text
    if text != text.strip() or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def has_math(p_el) -> bool:
    return p_el.find(".//" + qn("m:oMath")) is not None or p_el.find(".//" + qn("m:oMathPara")) is not None


def has_drawing(p_el) -> bool:
    return (p_el.find(".//" + qn("w:drawing")) is not None or p_el.find(".//" + qn("w:pict")) is not None
            or p_el.find(".//" + qn("w:object")) is not None)


def has_page_break(p_el) -> bool:
    return any(b.get(qn("w:type")) == "page" for b in p_el.iter(qn("w:br")))


def is_blank(p_el) -> bool:
    if has_math(p_el) or has_drawing(p_el):
        return False
    if p_el.find(".//" + qn("w:fldChar")) is not None or p_el.find(".//" + qn("w:fldSimple")) is not None:
        return False
    if p_el.find(".//" + qn("w:sectPr")) is not None:
        return False
    return el_text(p_el).strip() == "" and not has_page_break(p_el)


def only_page_break(p_el) -> bool:
    return has_page_break(p_el) and el_text(p_el).strip() == "" and not has_drawing(p_el) \
        and p_el.find(".//" + qn("w:sectPr")) is None


def ppr(p_el, create=True):
    pp = p_el.find(qn("w:pPr"))
    if pp is None and create:
        pp = OxmlElement("w:pPr")
        p_el.insert(0, pp)
    return pp


PPR_RESET = ["w:ind", "w:jc", "w:spacing", "w:tabs", "w:keepNext", "w:keepLines", "w:pageBreakBefore",
             "w:suppressAutoHyphens", "w:contextualSpacing", "w:widowControl", "w:textAlignment",
             "w:snapToGrid", "w:mirrorIndents", "w:autoSpaceDE", "w:autoSpaceDN", "w:adjustRightInd",
             "w:shd", "w:pBdr"]


def reset_ppr(p_el, drop_num=False):
    pp = ppr(p_el)
    for tag in PPR_RESET + (["w:numPr"] if drop_num else []):
        for e in pp.findall(qn(tag)):
            pp.remove(e)
    return pp


def suppress_hyphens(p_el):
    pp = ppr(p_el)
    if pp.find(qn("w:suppressAutoHyphens")) is None:
        pp.append(OxmlElement("w:suppressAutoHyphens"))


def strip_leading_ws(p_el) -> int:
    """Remove fake indents: leading spaces/tabs. Returns number of characters removed."""
    removed = 0
    for node in list(p_el.iter()):
        if node.tag == qn("w:tab") and node.getparent().tag == qn("w:r"):
            r = node.getparent()
            if all(c.tag in (qn("w:rPr"), qn("w:tab")) for c in r):
                r.getparent().remove(r)
                removed += 1
                continue
            break
        if node.tag == qn("w:t"):
            s = node.text or ""
            ns = s.lstrip(" \t   ")
            removed += len(s) - len(ns)
            set_t(node, ns)
            if ns:
                break
    return removed


def first_text_node(p_el):
    ts = text_nodes(p_el)
    for t in ts:
        if (t.text or "") != "":
            return t
    return None


def last_text_node(p_el):
    for t in reversed(text_nodes(p_el)):
        if (t.text or "") != "":
            return t
    return None


def prepend_text(p_el, prefix: str):
    t = first_text_node(p_el)
    if t is not None:
        set_t(t, prefix + (t.text or ""))
        return
    r = OxmlElement("w:r")
    nt = OxmlElement("w:t")
    set_t(nt, prefix)
    r.append(nt)
    pp = p_el.find(qn("w:pPr"))
    p_el.insert(1 if pp is not None else 0, r)


def strip_trailing_period(p_el) -> bool:
    t = last_text_node(p_el)
    if t is None:
        return False
    s = (t.text or "").rstrip()
    if s.endswith("...") or s.endswith("…") or re.search(r"\b[А-Яа-я]\.$", s):
        return False
    if s.endswith("."):
        set_t(t, s[:-1])
        return True
    return False


def map_text(p_el, fn):
    """Apply fn(text, is_first_char_of_paragraph) to every text node."""
    first = True
    for t in text_nodes(p_el):
        s = t.text or ""
        if s == "":
            continue
        set_t(t, fn(s, first))
        first = False


def run_props_cleanup(root, rep: Report, strip_underline=False):
    """Remove manual fonts / sizes / colours / highlight from runs so that styles apply."""
    n = 0
    for r in root.iter(qn("w:r")):
        rp = r.find(qn("w:rPr"))
        if rp is None:
            continue
        rf = rp.find(qn("w:rFonts"))
        if rf is not None:
            names = {(rf.get(qn(a)) or "").lower() for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia")}
            if not (names & SPECIAL_FONTS):
                rp.remove(rf)
                n += 1
        for tag in ("w:sz", "w:szCs", "w:color", "w:highlight", "w:shd", "w:spacing", "w:w", "w:kern",
                    "w:position"):
            for e in rp.findall(qn(tag)):
                rp.remove(e)
                n += 1
        if strip_underline:
            for e in rp.findall(qn("w:u")):
                rp.remove(e)
    if n:
        rep.fix("убраны ручные шрифты/размеры/цвета в тексте (run-level)", n)


# --------------------------------------------------------------------------- styles
def set_style_font(style, bold=None, italic=None, caps=None):
    f = style.font
    f.name = FONT
    f.size = Pt(SIZE_PT)
    f.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if caps is not None:
        f.all_caps = caps
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    szcs = rpr.find(qn("w:szCs"))
    if szcs is None:
        szcs = OxmlElement("w:szCs")
        rpr.append(szcs)
    szcs.set(qn("w:val"), str(SIZE_PT * 2))
    # drop theme colour attributes
    for c in rpr.findall(qn("w:color")):
        for a in ("w:themeColor", "w:themeShade", "w:themeTint"):
            if c.get(qn(a)) is not None:
                del c.attrib[qn(a)]


def get_or_add_style(doc, name, base="Normal", builtin_name=None):
    try:
        st = doc.styles[name]
    except KeyError:
        st = doc.styles.add_style(builtin_name or name, WD_STYLE_TYPE.PARAGRAPH)
        if base:
            st.base_style = doc.styles[base]
    return st


def set_outline(style_or_p_el, level: int | None):
    el = style_or_p_el.element if hasattr(style_or_p_el, "element") else style_or_p_el
    pp = el.find(qn("w:pPr"))
    if pp is None:
        pp = OxmlElement("w:pPr")
        el.insert(0, pp) if el.tag == qn("w:p") else el.append(pp)
    for e in pp.findall(qn("w:outlineLvl")):
        pp.remove(e)
    if level is not None:
        o = OxmlElement("w:outlineLvl")
        o.set(qn("w:val"), str(level))
        pp.append(o)


class Cfg:
    def __init__(self, a):
        self.kind = a.kind
        self.h1_new_page = not a.no_h1_new_page
        self.clause_blank = not a.no_clause_blank
        self.exact18 = a.line_spacing == "exact18"
        self.front_pages = a.front_pages
        self.italic_latin = not a.no_italic_latin
        self.line_pt = 18.0 if self.exact18 else 16.0
        self.blank = Pt(self.line_pt)


def apply_line(pf, cfg: Cfg):
    if cfg.exact18:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(18)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE


def setup_styles(doc, cfg: Cfg, rep: Report):
    # document defaults
    st_el = doc.styles.element
    dd = st_el.find(qn("w:docDefaults"))
    if dd is not None:
        rpr = dd.find(".//" + qn("w:rPr"))
        if rpr is not None:
            for e in rpr.findall(qn("w:rFonts")):
                rpr.remove(e)
            rf = OxmlElement("w:rFonts")
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), FONT)
            rpr.insert(0, rf)
            for tag in ("w:sz", "w:szCs"):
                for e in rpr.findall(qn(tag)):
                    rpr.remove(e)
                e = OxmlElement(tag)
                e.set(qn("w:val"), str(SIZE_PT * 2))
                rpr.append(e)
            for e in rpr.findall(qn("w:lang")):
                rpr.remove(e)
            lang = OxmlElement("w:lang")
            lang.set(qn("w:val"), "ru-RU")
            lang.set(qn("w:eastAsia"), "ru-RU")
            rpr.append(lang)

    normal = doc.styles["Normal"]
    set_style_font(normal, bold=False, italic=False)
    pf = normal.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.first_line_indent = Cm(INDENT_CM)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.widow_control = True
    apply_line(pf, cfg)

    def heading_style(name, caps, align, outline):
        st = get_or_add_style(doc, name, builtin_name=name)
        set_style_font(st, bold=True, italic=False, caps=caps)
        st.font.underline = False
        p = st.paragraph_format
        p.alignment = align
        p.keep_with_next = True
        p.keep_together = True
        p.space_before = Pt(0)
        p.space_after = cfg.blank
        p.first_line_indent = Cm(INDENT_CM)
        p.left_indent = Cm(0)
        apply_line(p, cfg)
        set_outline(st, outline)
        return st

    heading_style("Heading 1", True, WD_ALIGN_PARAGRAPH.LEFT, 0)
    h2 = heading_style("Heading 2", False, WD_ALIGN_PARAGRAPH.LEFT, 1)
    h3 = heading_style("Heading 3", False, WD_ALIGN_PARAGRAPH.LEFT, 2)
    h2.paragraph_format.space_before = cfg.blank     # пробельная строка перед подразделом
    h3.paragraph_format.space_before = cfg.blank

    # unnumbered headings: centred, bold, caps, in TOC
    st = get_or_add_style(doc, "СТП Заголовок без номера")
    set_style_font(st, bold=True, italic=False, caps=True)
    p = st.paragraph_format
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.first_line_indent = Cm(0)
    p.left_indent = Cm(0)
    p.keep_with_next = True
    p.space_before = Pt(0)
    p.space_after = cfg.blank
    apply_line(p, cfg)
    set_outline(st, 0)
    # the same, but not listed in the TOC (СОДЕРЖАНИЕ, РЕФЕРАТ)
    st2 = get_or_add_style(doc, "СТП Заголовок вне оглавления")
    set_style_font(st2, bold=True, italic=False, caps=True)
    p = st2.paragraph_format
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.first_line_indent = Cm(0)
    p.left_indent = Cm(0)
    p.keep_with_next = True
    p.space_before = Pt(0)
    p.space_after = cfg.blank
    apply_line(p, cfg)
    set_outline(st2, None)
    # appendix header
    st3 = get_or_add_style(doc, "СТП Приложение")
    set_style_font(st3, bold=True, italic=False, caps=False)
    p = st3.paragraph_format
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.first_line_indent = Cm(0)
    p.left_indent = Cm(0)
    p.keep_with_next = True
    p.space_before = Pt(0)
    p.space_after = cfg.blank
    apply_line(p, cfg)
    set_outline(st3, 0)

    # captions
    cap = get_or_add_style(doc, "Caption", builtin_name="Caption")
    set_style_font(cap, bold=False, italic=False, caps=False)
    cap.paragraph_format.first_line_indent = Cm(0)
    apply_line(cap.paragraph_format, cfg)

    # table of contents levels
    for lvl in (1, 2, 3):
        name = f"toc {lvl}"
        try:
            st = doc.styles[f"TOC {lvl}"]
        except KeyError:
            try:
                st = doc.styles[name]
            except KeyError:
                st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
                st.base_style = normal
        set_style_font(st, bold=False, italic=False, caps=False)
        p = st.paragraph_format
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.first_line_indent = Cm(0)
        p.left_indent = Cm(0.5 * (lvl - 1))      # shift of ~2 characters per level (2.2.7)
        p.right_indent = Cm(0)
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        apply_line(p, cfg)
        p.tab_stops.clear_all()
        p.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    # footnotes
    for nm in ("footnote text", "Footnote Text"):
        try:
            st = doc.styles[nm]
        except KeyError:
            continue
        set_style_font(st, bold=False, italic=False)
        st.paragraph_format.first_line_indent = Cm(INDENT_CM)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        apply_line(st.paragraph_format, cfg)
        break
    rep.fix("настроены стили (Normal, Заголовки, Подпись, Оглавление)")


# --------------------------------------------------------------------------- sections / footer / page numbers
def make_page_field_paragraph(footer):
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    for ch in list(p._p):
        if ch.tag != qn("w:pPr"):
            p._p.remove(ch)
    pp = reset_ppr(p._p)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "right")
    pp.append(jc)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:left"), "0")
    pp.append(ind)

    def run(child):
        r = OxmlElement("w:r")
        rp = OxmlElement("w:rPr")
        rf = OxmlElement("w:rFonts")
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(a), FONT)
        rp.append(rf)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(SIZE_PT * 2))
        rp.append(sz)
        r.append(rp)
        r.append(child)
        p._p.append(r)

    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin"); run(b)
    it = OxmlElement("w:instrText"); it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = " PAGE "; run(it)
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate"); run(s)
    t = OxmlElement("w:t"); t.text = "1"; run(t)
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end"); run(e)


def clear_footer(footer):
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    for ch in list(p._p):
        if ch.tag != qn("w:pPr"):
            p._p.remove(ch)
    for extra in footer.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def body_children(doc):
    return list(doc.element.body)


def sectpr_of_paragraph(el):
    pp = el.find(qn("w:pPr")) if el.tag == qn("w:p") else None
    return pp.find(qn("w:sectPr")) if pp is not None else None


def governing_sectpr(doc, idx):
    """sectPr that governs the section containing body child #idx."""
    kids = body_children(doc)
    for el in kids[idx:]:
        sp = sectpr_of_paragraph(el)
        if sp is not None:
            return sp
    return doc.element.body.find(qn("w:sectPr"))


def page_setup(doc, rep: Report):
    n = 0
    for s in doc.sections:
        landscape = s.page_width > s.page_height
        if landscape:
            s.page_width, s.page_height = Mm(297), Mm(210)
        else:
            s.page_width, s.page_height = Mm(210), Mm(297)
        s.left_margin = Mm(MARGIN_MM["left"])
        s.right_margin = Mm(MARGIN_MM["right"])
        s.top_margin = Mm(MARGIN_MM["top"])
        s.bottom_margin = Mm(MARGIN_MM["bottom"])
        s.gutter = Mm(0)
        s.footer_distance = Mm(FOOTER_MM)
        s.header_distance = Mm(FOOTER_MM)
        sp = s._sectPr
        for e in sp.findall(qn("w:pgNumType")):      # numbering is continuous (title page etc. are counted)
            if e.get(qn("w:start")) is not None:
                del e.attrib[qn("w:start")]
        n += 1
    rep.fix("страница A4 и поля 30/15/20/20 мм (по секциям)", n)
    if any(s.page_width > s.page_height for s in doc.sections):
        rep.note("В документе есть альбомные секции: поля заданы по СТП, ориентация сохранена.")


def remove_manual_break_before(doc, el):
    pp = el.find(qn("w:pPr"))
    if pp is not None:
        for e in pp.findall(qn("w:pageBreakBefore")):
            pp.remove(e)
    for b in list(el.iter(qn("w:br"))):
        if b.get(qn("w:type")) == "page":
            r = b.getparent()
            r.remove(b)
            if len(r) == 0 or all(c.tag == qn("w:rPr") for c in r):
                r.getparent().remove(r)
    prev = el.getprevious()
    while prev is not None and prev.tag == qn("w:p") and (only_page_break(prev) or is_blank(prev)) \
            and sectpr_of_paragraph(prev) is None:
        nxt = prev.getprevious()
        prev.getparent().remove(prev)
        prev = nxt


def setup_sections_and_footers(doc, toc_el, cfg: Cfg, rep: Report):
    """Footer with page number, none on front matter (title/abstract/task)."""
    sections_before = 0
    if toc_el is not None:
        kids = body_children(doc)
        idx = kids.index(toc_el)
        # existing section boundary directly before the heading?
        prev = toc_el.getprevious()
        while prev is not None and prev.tag == qn("w:p") and is_blank(prev) and sectpr_of_paragraph(prev) is None:
            prev = prev.getprevious()
        has_boundary = prev is not None and sectpr_of_paragraph(prev) is not None
        if not has_boundary and idx > 0:
            gov = governing_sectpr(doc, idx)
            remove_manual_break_before(doc, toc_el)
            kids = body_children(doc)
            idx = kids.index(toc_el)
            prev = toc_el.getprevious()
            if prev is None or prev.tag != qn("w:p"):
                holder = OxmlElement("w:p")
                toc_el.addprevious(holder)
                prev = holder
            pp = ppr(prev)
            new_sp = copy.deepcopy(gov)
            for e in new_sp.findall(qn("w:type")):
                new_sp.remove(e)
            for e in new_sp.findall(qn("w:footerReference")) + new_sp.findall(qn("w:headerReference")):
                new_sp.remove(e)
            pp.append(new_sp)
            rep.fix("добавлен разрыв раздела перед СОДЕРЖАНИЕМ (нумерация страниц с содержания)")
        # the section that starts with СОДЕРЖАНИЕ must start on a new page
        kids = body_children(doc)
        gov = governing_sectpr(doc, kids.index(toc_el))
        for e in gov.findall(qn("w:type")):
            gov.remove(e)
        # count sections before toc
        sections_before = sum(1 for el in kids[:kids.index(toc_el)] if sectpr_of_paragraph(el) is not None)
    first_numbered = sections_before if toc_el is not None else None

    secs = doc.sections
    for i, s in enumerate(secs):
        s.different_first_page_header_footer = False
        s.footer.is_linked_to_previous = False
        front = (toc_el is not None and i < first_numbered)
        if toc_el is None and cfg.front_pages is None and i == 0:
            s.different_first_page_header_footer = True
            s.first_page_footer.is_linked_to_previous = False
            clear_footer(s.first_page_footer)
            make_page_field_paragraph(s.footer)
        elif front:
            clear_footer(s.footer)
        else:
            make_page_field_paragraph(s.footer)
    if toc_el is None:
        rep.warn("Не найден заголовок «СОДЕРЖАНИЕ»: номер скрыт только на первой странице (титульный лист). "
                 "Номера не должны стоять также на листах реферата и задания – проверьте.")
    else:
        rep.fix("номер страницы справа внизу (10 мм от края), скрыт до «СОДЕРЖАНИЕ»", len(secs))


# --------------------------------------------------------------------------- numbering helpers (Word lists)
def numpr_of(doc, p_el):
    pp = p_el.find(qn("w:pPr"))
    if pp is None:
        return None
    npr = pp.find(qn("w:numPr"))
    if npr is not None:
        nid = npr.find(qn("w:numId"))
        il = npr.find(qn("w:ilvl"))
        if nid is not None and nid.get(qn("w:val")) not in (None, "0"):
            return int(nid.get(qn("w:val"))), int(il.get(qn("w:val"))) if il is not None else 0
        return None
    # style-level numbering
    ps = pp.find(qn("w:pStyle"))
    if ps is not None:
        try:
            st = doc.styles.element.xpath(f'w:style[@w:styleId="{ps.get(qn("w:val"))}"]')[0]
            for _ in range(5):
                spp = st.find(qn("w:pPr"))
                if spp is not None and spp.find(qn("w:numPr")) is not None:
                    n2 = spp.find(qn("w:numPr"))
                    nid = n2.find(qn("w:numId"))
                    il = n2.find(qn("w:ilvl"))
                    if nid is not None and nid.get(qn("w:val")) not in (None, "0"):
                        return int(nid.get(qn("w:val"))), int(il.get(qn("w:val"))) if il is not None else 0
                based = st.find(qn("w:basedOn"))
                if based is None:
                    break
                st = doc.styles.element.xpath(f'w:style[@w:styleId="{based.get(qn("w:val"))}"]')[0]
        except Exception:
            return None
    return None


def numfmt(doc, num_id, ilvl) -> str | None:
    try:
        numbering = doc.part.numbering_part.element
    except Exception:
        return None
    absid = None
    for num in numbering.findall(qn("w:num")):
        if num.get(qn("w:numId")) == str(num_id):
            a = num.find(qn("w:abstractNumId"))
            absid = a.get(qn("w:val")) if a is not None else None
            break
    if absid is None:
        return None
    for ab in numbering.findall(qn("w:abstractNum")):
        if ab.get(qn("w:abstractNumId")) == absid:
            for lv in ab.findall(qn("w:lvl")):
                if lv.get(qn("w:ilvl")) == str(ilvl):
                    nf = lv.find(qn("w:numFmt"))
                    return nf.get(qn("w:val")) if nf is not None else None
    return None


# --------------------------------------------------------------------------- classification
def norm_name(s: str) -> str:
    s = re.sub(r"\s+", " ", s.strip().lower())
    return s.rstrip(".:")


def style_name(doc, p_el) -> str:
    ps = p_el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
    if ps is None:
        return "Normal"
    sid = ps.get(qn("w:val"))
    try:
        st = doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')[0]
        nm = st.find(qn("w:name")).get(qn("w:val"))
        return nm
    except Exception:
        return sid or "Normal"


def is_bold_par(p_el) -> bool:
    ts = [t for t in text_nodes(p_el) if (t.text or "").strip()]
    if not ts:
        return False
    for t in ts:
        r = t.getparent()
        rp = r.find(qn("w:rPr")) if r is not None else None
        b = rp.find(qn("w:b")) if rp is not None else None
        if b is None or b.get(qn("w:val")) in ("0", "false"):
            return False
    return True


def letters_upper_ratio(s: str) -> float:
    letters = [c for c in s if c.isalpha()]
    if not letters:
        return 0.0
    return sum(c.isupper() for c in letters) / len(letters)


def classify(doc, p_el, ctx) -> str:
    txt = el_text(p_el).replace("\n", " ").strip()
    sname = style_name(doc, p_el).lower()
    if is_blank(p_el):
        return "blank"
    if sname.startswith("toc") or sname.startswith("оглавление") or sname in ("table of contents", "toc heading"):
        return "toc_entry"
    if has_math(p_el):
        non_math = el_text(p_el).strip()
        if non_math == "" or RE_FORMULA_NO.match(non_math) or len(non_math) <= 4:
            return "formula"
    if has_drawing(p_el) and txt == "":
        return "picture"
    if RE_APPX.match(txt) and len(txt) < 60:
        return "appendix"
    key = norm_name(txt)
    if key in UNNUMBERED and len(txt) < 80:
        return UNNUMBERED[key]
    if RE_TAB_CONT.match(txt):
        return "table_cont"
    if RE_FIG.match(txt) and len(txt) < 300:
        return "fig_caption"
    if RE_TAB.match(txt) and len(txt) < 300:
        return "tab_caption"
    h = re.match(r"heading (\d)", sname) or re.match(r"заголовок (\d)", sname)
    if h:
        lvl = int(h.group(1))
        if lvl >= 4:
            return "clause_heading"
        if lvl == 1:
            return "h1" if (RE_H1.match(txt) or numpr_of(doc, p_el)) else "unnum"
        if lvl == 2:
            return "h2"
        return "h3"
    # unstyled headings: numbered + (bold or caps), short, no sentence end
    if len(txt) <= 130 and not txt.endswith((";", ",", ":")) and (is_bold_par(p_el) or letters_upper_ratio(txt) > 0.8):
        if RE_H3.match(txt) and not re.search(r"[.!?]$", txt):
            return "h3"
        if RE_H2.match(txt) and not re.search(r"[.!?]$", txt):
            return "h2"
        m = RE_H1.match(txt)
        if m and not re.match(r"^\d+\s*(мм|см|кг|В|Вт|Гц|%)\b", txt) and not re.search(r"[.!?]$", txt.rstrip(".")) \
                and (letters_upper_ratio(m.group(2)) > 0.8 or is_bold_par(p_el)):
            return "h1"
    if ctx.get("in_biblio"):
        return "biblio_entry"
    if RE_NOTE.match(txt):
        return "note"
    if numpr_of(doc, p_el) is not None:
        return "word_list"
    if RE_DASH_ITEM.match(txt):
        return "dash_item"
    if re.match(r"^[а-яa-z]\)\s", txt) or re.match(r"^\d{1,2}\)\s", txt):
        return "paren_item"
    if re.match(r"^\d{1,2}[.]\s+\S", txt) and len(txt) < 400 and not RE_H2.match(txt):
        return "num_item"
    if txt.startswith("где ") or txt == "где":
        return "where"
    return "body"


# --------------------------------------------------------------------------- paragraph formatters
def fmt_common(p_el, cfg: Cfg, *, align, first=0.0, left=0.0, right=0.0, before=0.0, after=0.0, keep_next=False,
               keep_lines=False, page_break=False, hyphen_off=False, drop_num=False):
    pp = reset_ppr(p_el, drop_num=drop_num)

    def add(tag, **attrs):
        e = OxmlElement(tag)
        for k, v in attrs.items():
            e.set(qn("w:" + k), str(v))
        pp.append(e)
        return e

    if keep_next:
        add("w:keepNext")
    if keep_lines:
        add("w:keepLines")
    if page_break:
        add("w:pageBreakBefore")
    if hyphen_off:
        add("w:suppressAutoHyphens")
    add("w:spacing", before=int(round(before * 20)), after=int(round(after * 20)),
        line=360 if cfg.exact18 else 240, lineRule="exact" if cfg.exact18 else "auto")
    ind = {"left": int(round(left * 567)), "right": int(round(right * 567))}
    if first >= 0:
        ind["firstLine"] = int(round(first * 567))
    else:
        ind["hanging"] = int(round(-first * 567))
    add("w:ind", **ind)
    add("w:jc", val={"left": "left", "center": "center", "right": "right", "both": "both"}[align])
    if drop_num:      # also switches off numbering inherited from the paragraph style
        npr = OxmlElement("w:numPr")
        il = OxmlElement("w:ilvl"); il.set(qn("w:val"), "0")
        ni = OxmlElement("w:numId"); ni.set(qn("w:val"), "0")
        npr.append(il); npr.append(ni)
        pp.append(npr)
    # schema order of pPr children is strict: re-sort
    order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
             "sectPr", "pPrChange"]
    kids = list(pp)
    kids.sort(key=lambda e: order.index(e.tag.split("}")[1]) if e.tag.split("}")[1] in order else 99)
    for k in kids:
        pp.remove(k)
    for k in kids:
        pp.append(k)


def set_pstyle(doc, p_el, style_name_):
    st = doc.styles[style_name_]
    pp = ppr(p_el)
    ps = pp.find(qn("w:pStyle"))
    if ps is None:
        ps = OxmlElement("w:pStyle")
        pp.insert(0, ps)
    ps.set(qn("w:val"), st.style_id)


def num_width_pt(num: str, bold=True) -> float:
    w = 0.0
    for ch in num:
        w += SIZE_PT * (0.5 if ch.isdigit() else 0.25)
    return w + SIZE_PT * 0.25     # + one space


def fmt_heading(doc, p_el, level, cfg: Cfg, rep: Report, acronyms: set[str], auto_num: bool):
    txt = el_text(p_el).strip()
    strip_leading_ws(p_el)
    if strip_trailing_period(p_el):
        rep.fix("убрана точка в конце заголовка")
    # normalise typed numbering "1." -> "1"
    t = first_text_node(p_el)
    if t is not None:
        s = t.text or ""
        m = re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,2})\.\s+", s)
        if m:
            set_t(t, m.group(1) + " " + s[m.end():])
            rep.fix("в номере заголовка убрана точка после цифры")
        else:
            set_t(t, re.sub(r"^(\d{1,2}(?:\.\d{1,2}){0,2})[ \t ]+", r"\1 ", s))
    # sentence case for all-caps sub-headings
    full = el_text(p_el).strip()
    if level in (2, 3) and letters_upper_ratio(full) > 0.8 and len(re.findall(r"[А-Яа-яA-Za-z]", full)) > 4:
        def conv(s, first, _state={"done": False}):
            return s
        state = {"done": False}

        def sentence(s, first):
            out = []
            for tok in re.split(r"(\W+)", s):
                if tok and tok.isalpha() and tok.isupper() and tok not in acronyms:
                    tok = tok.lower()
                if tok and tok.isalpha() and not state["done"]:
                    tok = tok[0].upper() + tok[1:]
                    state["done"] = True
                out.append(tok)
            return "".join(out)
        # skip leading number tokens
        state["done"] = False
        map_text(p_el, sentence)
        rep.fix("заголовок подраздела: ПРОПИСНЫЕ -> строчные с первой прописной")
    # indents
    m = re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,2})\s", el_text(p_el))
    if m and not auto_num:
        w_cm = num_width_pt(m.group(1)) / 28.3465
        left, first = INDENT_CM + w_cm, -w_cm
    elif auto_num:
        w_cm = {1: 1.0, 2: 1.0, 3: 1.25}[level]
        left, first = INDENT_CM + w_cm, -w_cm
    else:
        left, first = 0.0, INDENT_CM
    page_break = cfg.h1_new_page and level == 1
    # blank line before subsections (H2/H3); H1 is separated by the page break / previous spacing
    before = cfg.line_pt if level >= 2 else 0
    fmt_common(p_el, cfg, align="left", first=first, left=left, before=before, after=cfg.line_pt,
               keep_next=True, keep_lines=True, page_break=page_break, hyphen_off=True)
    set_pstyle(doc, p_el, {1: "Heading 1", 2: "Heading 2", 3: "Heading 3"}[level])


def fmt_unnumbered(doc, p_el, kind, cfg: Cfg, rep: Report, in_toc=True):
    strip_leading_ws(p_el)
    strip_trailing_period(p_el)
    txt = el_text(p_el).strip()
    if letters_upper_ratio(txt) > 0.99 and len(txt) > 3:      # ВВЕДЕНИЕ typed in caps -> «Введение» (caps via style)
        map_text(p_el, lambda s, first: s.capitalize() if first else s.lower())
    fmt_common(p_el, cfg, align="center", first=0, left=0, before=0, after=cfg.line_pt, keep_next=True,
               keep_lines=True, page_break=cfg.h1_new_page or kind in ("toc_heading", "abstract_heading"),
               hyphen_off=True)
    if kind in ("toc_heading", "abstract_heading"):
        set_pstyle(doc, p_el, "СТП Заголовок вне оглавления")
    else:
        set_pstyle(doc, p_el, "СТП Заголовок без номера")


def merge_appendix_header(doc, p_el, cfg: Cfg, rep: Report):
    """ПРИЛОЖЕНИЕ А / (обязательное) / Название -> one centred paragraph with line breaks (TOC friendly)."""
    strip_leading_ws(p_el)
    # make "ПРИЛОЖЕНИЕ X" uppercase
    map_text(p_el, lambda s, first: re.sub(r"(?i)приложение", "ПРИЛОЖЕНИЕ", s) if first else s)

    def add_break_and_move(src):
        br_run = OxmlElement("w:r")
        br_run.append(OxmlElement("w:br"))
        p_el.append(br_run)
        for ch in list(src):
            if ch.tag != qn("w:pPr"):
                p_el.append(ch)
        src.getparent().remove(src)

    nxt = p_el.getnext()
    merged = 0
    # kind line
    while nxt is not None and nxt.tag == qn("w:p") and is_blank(nxt):
        tmp = nxt.getnext()
        nxt.getparent().remove(nxt)
        nxt = tmp
    if nxt is not None and nxt.tag == qn("w:p") and RE_APPX_KIND.match(el_text(nxt).strip()):
        map_text(nxt, lambda s, first: s.lower())
        add_break_and_move(nxt)
        merged += 1
        nxt = p_el.getnext()
        while nxt is not None and nxt.tag == qn("w:p") and is_blank(nxt):
            tmp = nxt.getnext()
            nxt.getparent().remove(nxt)
            nxt = tmp
    # title line: short, no terminal period, not another structural element
    if nxt is not None and nxt.tag == qn("w:p"):
        t = el_text(nxt).strip()
        if t and len(t) < 220 and not t.endswith(".") and not has_drawing(nxt) and not has_math(nxt) \
                and not RE_FIG.match(t) and not RE_TAB.match(t) and classify(doc, nxt, {}) in ("body",) \
                and (is_bold_par(nxt) or letters_upper_ratio(t) > 0.5 or merged):
            strip_leading_ws(nxt)
            map_text(nxt, lambda s, first: (s[0].upper() + s[1:]) if (first and s) else s)
            add_break_and_move(nxt)
            merged += 1
    fmt_common(p_el, cfg, align="center", first=0, left=0, before=0, after=cfg.line_pt, keep_next=True,
               keep_lines=True, page_break=True, hyphen_off=True)
    set_pstyle(doc, p_el, "СТП Приложение")
    rep.fix("оформлен заголовок приложения (по центру, с новой страницы, в оглавлении)")


def fmt_body(p_el, cfg: Cfg, *, first=INDENT_CM, before=0.0, after=0.0, drop_num=False):
    strip_leading_ws(p_el)
    fmt_common(p_el, cfg, align="both", first=first, before=before, after=after, drop_num=drop_num)


def fmt_caption_fig(doc, p_el, cfg: Cfg, rep: Report):
    strip_leading_ws(p_el)
    full = el_text(p_el).strip()
    m = RE_FIG.match(full)
    num, sep, title = m.group(1), m.group(2), m.group(3).strip()
    first = first_text_node(p_el)
    # normalise "Рис. 1 - Название" -> "Рисунок 1 – Название" only if the text sits in one node
    if first is not None and (first.text or "").strip() and len((first.text or "")) >= len(full) - 2:
        new = f"Рисунок {num} {EN_DASH} {title[0].upper() + title[1:] if title else title}"
        if new != full:
            set_t(first, new)
            for t in text_nodes(p_el):
                if t is not first:
                    set_t(t, "")
            rep.fix("подпись рисунка приведена к виду «Рисунок N – Название»")
    else:
        map_text(p_el, lambda s, f: re.sub(r"^\s*Рис\.\s*", "Рисунок ", s) if f else s)
        map_text(p_el, lambda s, f: re.sub(r"^(\s*Рисунок\s*[А-ЯA-Z]?\d+(?:\.\d+)?)\s*[\-—–:]\s*", rf"\1 {EN_DASH} ", s) if f else s)
    strip_trailing_period(p_el)
    fmt_common(p_el, cfg, align="center", first=0, before=0, after=cfg.line_pt, keep_lines=True, hyphen_off=True)
    set_pstyle(doc, p_el, "Caption")


def fmt_caption_tab(doc, p_el, cfg: Cfg, rep: Report):
    strip_leading_ws(p_el)
    full = el_text(p_el).strip()
    m = RE_TAB.match(full)
    num, title = m.group(1), m.group(3).strip()
    first = first_text_node(p_el)
    if first is not None and len((first.text or "")) >= len(full) - 2:
        new = f"Таблица {num} {EN_DASH} {title[0].upper() + title[1:] if title else title}"
        if new != full:
            set_t(first, new)
            for t in text_nodes(p_el):
                if t is not first:
                    set_t(t, "")
            rep.fix("название таблицы приведено к виду «Таблица N – Название»")
    strip_trailing_period(p_el)
    fmt_common(p_el, cfg, align="left", first=0, before=cfg.line_pt, after=0, keep_next=True, keep_lines=True,
               hyphen_off=True)
    set_pstyle(doc, p_el, "Caption")


def fmt_formula(p_el, cfg: Cfg, rep: Report, numbered_hint=None):
    """Formula on its own line, centred; number in parentheses at the right edge."""
    kids = list(p_el)
    non_math = el_text(p_el).strip()
    m = RE_FORMULA_NO.match(non_math)
    pp = reset_ppr(p_el)
    pp_el = pp
    if m:
        # rebuild: [tab] formula [tab] number ; center tab + right tab
        for r in list(p_el.findall(qn("w:r"))):
            if r.find(qn("w:t")) is not None or r.find(qn("w:tab")) is not None:
                p_el.remove(r)
        tabs = OxmlElement("w:tabs")
        t1 = OxmlElement("w:tab"); t1.set(qn("w:val"), "center"); t1.set(qn("w:pos"), str(int(TEXT_WIDTH_CM / 2 * 567)))
        t2 = OxmlElement("w:tab"); t2.set(qn("w:val"), "right"); t2.set(qn("w:pos"), str(int(TEXT_WIDTH_CM * 567)))
        tabs.append(t1); tabs.append(t2)
        pp_el.append(tabs)

        def tab_run():
            r = OxmlElement("w:r"); r.append(OxmlElement("w:tab")); return r

        first_math = None
        for ch in p_el:
            if ch.tag in (qn("m:oMath"), qn("m:oMathPara")):
                first_math = ch
                break
        if first_math is not None and first_math.tag == qn("m:oMathPara"):
            # display-math paragraph with a number: unwrap oMathPara -> inline oMath so that tabs work
            for om in first_math.findall(qn("m:oMath")):
                first_math.addprevious(om)
            first_math.getparent().remove(first_math)
            first_math = p_el.find(qn("m:oMath"))
        if first_math is not None:
            first_math.addprevious(tab_run())
        p_el.append(tab_run())
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = f"({m.group(1)})"
        r.append(t)
        p_el.append(r)
        fmt_common(p_el, cfg, align="left", first=0, before=cfg.line_pt, after=cfg.line_pt, keep_lines=True)
        # restore tabs (fmt_common reset them)
        pp2 = p_el.find(qn("w:pPr"))
        pp2.append(tabs)
        order_ppr(pp2)
        rep.fix("формула: по центру, номер у правого края")
    else:
        fmt_common(p_el, cfg, align="center", first=0, before=cfg.line_pt, after=cfg.line_pt, keep_lines=True)
        rep.warn("Есть формула без номера: по п. 2.4.6 формулы в отдельных строках нумеруются – добавьте номер вида (2.1).")


def order_ppr(pp):
    order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
             "sectPr", "pPrChange"]
    kids = list(pp)
    kids.sort(key=lambda e: order.index(e.tag.split("}")[1]) if e.tag.split("}")[1] in order else 99)
    for k in kids:
        pp.remove(k)
    for k in kids:
        pp.append(k)


def fmt_picture(doc, p_el, cfg: Cfg, rep: Report):
    fmt_common(p_el, cfg, align="center", first=0, before=cfg.line_pt, after=cfg.line_pt, keep_next=True,
               keep_lines=True)
    # single line spacing so that the picture is never clipped
    sp = p_el.find(qn("w:pPr")).find(qn("w:spacing"))
    sp.set(qn("w:line"), "240")
    sp.set(qn("w:lineRule"), "auto")


# --------------------------------------------------------------------------- tables
def set_borders(tbl_el):
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tblPr)
    for e in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(e)
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + side)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        b.append(e)
    # schema order: ... tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc
    # tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook
    anchor = None
    for tag in ("w:tblInd", "w:tblCellSpacing", "w:jc", "w:tblW"):
        anchor = tblPr.find(qn(tag))
        if anchor is not None:
            break
    if anchor is not None:
        anchor.addnext(b)
    else:
        st = tblPr.find(qn("w:tblStyle"))
        (st.addnext(b) if st is not None else tblPr.insert(0, b))


def fmt_table(doc, tbl, cfg: Cfg, rep: Report, idx: int):
    tbl_el = tbl._tbl
    set_borders(tbl_el)
    # shrink to text width if wider
    sec_w = TEXT_WIDTH_CM
    grid = tbl_el.find(qn("w:tblGrid"))
    if grid is not None:
        cols = grid.findall(qn("w:gridCol"))
        total = sum(int(c.get(qn("w:w")) or 0) for c in cols)
        limit = int(sec_w * 567)
        if total > limit and total > 0:
            k = limit / total
            for c in cols:
                c.set(qn("w:w"), str(int(int(c.get(qn("w:w"))) * k)))
            for tc in tbl_el.iter(qn("w:tcW")):
                if tc.get(qn("w:type")) == "dxa":
                    tc.set(qn("w:w"), str(int(int(tc.get(qn("w:w"))) * k)))
            tw = tbl_el.find(qn("w:tblPr") + "/" + qn("w:tblW"))
            if tw is not None and tw.get(qn("w:type")) == "dxa":
                tw.set(qn("w:w"), str(min(int(tw.get(qn("w:w"))), limit)))
            rep.fix("таблица сужена до ширины текстового поля")
    # header row repeats on new pages
    rows = tbl_el.findall(qn("w:tr"))
    if rows:
        trPr = rows[0].find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            rows[0].insert(0 if rows[0].find(qn("w:tblPrEx")) is None else 1, trPr)
        if trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))
    # cell paragraphs
    for ri, tr in enumerate(rows):
        cells = tr.findall(qn("w:tc"))
        for ci, tc in enumerate(cells):
            for p_el in tc.iter(qn("w:p")):
                txt = el_text(p_el).strip()
                strip_leading_ws(p_el)
                if ri == 0:
                    align = "center"
                elif ci == 0:
                    align = "left"
                else:
                    align = "center" if re.fullmatch(r"[\d\s,.\-–−+%()/]+|[–—-]|", txt) else "left"
                fmt_common(p_el, cfg, align=align, first=0, before=0, after=0)
            # vertical centre
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            va = tcPr.find(qn("w:vAlign"))
            if va is None:
                va = OxmlElement("w:vAlign")
                tcPr.append(va)
            va.set(qn("w:val"), "center")
    # "Номер по порядку" column is not allowed (2.6.5)
    if rows:
        head = " ".join(el_text(tc).lower() for tc in rows[0].findall(qn("w:tc")))
        if re.search(r"№\s*п\s*/?\s*п|номер по порядку|№ по порядку", head):
            rep.warn(f"Таблица {idx}: есть графа «№ п/п» / «Номер по порядку» – по п. 2.6.5 её включать нельзя "
                     f"(номера пишут в первой графе перед названием: «1 Текст»).")
    run_props_cleanup(tbl_el, rep)
    rep.fix("оформлены таблицы (рамка, шапка повторяется, выравнивание)")


# --------------------------------------------------------------------------- pictures
def fix_pictures(doc, rep: Report):
    limit = Cm(TEXT_WIDTH_CM)
    n = 0
    for sh in doc.inline_shapes:
        if sh.width > limit:
            k = limit / sh.width
            sh.height = int(sh.height * k)
            sh.width = int(limit)
            n += 1
    if n:
        rep.fix("рисунки уменьшены до ширины текстового поля", n)
    anchors = len(doc.element.body.findall(".//" + qn("wp:anchor")))
    if anchors:
        rep.warn(f"Есть {anchors} плавающих (обтекаемых) рисунков/фигур – они не центрируются автоматически; "
                 f"по п. 2.5.3 рисунок должен стоять по центру между абзацами (поместите «В тексте»).")



# --------------------------------------------------------------------------- Latin text in italics
_LT = r"[A-Za-z](?:[A-Za-z0-9_.:/@#%?=&+~\-]*[A-Za-z0-9/])?"
LAT_PHRASE = re.compile(_LT + r"(?:[ \u00a0]+" + _LT + r")*")
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
             "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
             "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
             "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]


def set_italic(run):
    rp = run.find(qn("w:rPr"))
    if rp is None:
        rp = OxmlElement("w:rPr")
        run.insert(0, rp)
    for tag in ("w:i", "w:iCs"):
        for e in rp.findall(qn(tag)):
            rp.remove(e)
    rp.append(OxmlElement("w:i"))
    rp.append(OxmlElement("w:iCs"))
    kids = list(rp)
    kids.sort(key=lambda e: RPR_ORDER.index(e.tag.split("}")[1]) if e.tag.split("}")[1] in RPR_ORDER else 99)
    for k in kids:
        rp.remove(k)
    for k in kids:
        rp.append(k)


def italicize_latin(doc, body, rep: Report):
    """All Latin-script text (English words, URLs, Latin symbols) -> italic. Formulas (OMML) are untouched."""
    n = 0
    for r in list(body.iter(qn("w:r"))):
        if any(a.tag in (qn("m:oMath"), qn("m:oMathPara")) for a in r.iterancestors()):
            continue
        par = next((a for a in r.iterancestors() if a.tag == qn("w:p")), None)
        if par is not None and style_name(doc, par).lower().startswith(("toc", "оглавление")):
            continue
        kids = [c for c in r if c.tag != qn("w:rPr")]
        if not any(c.tag == qn("w:t") and LAT_PHRASE.search(c.text or "") for c in kids):
            continue
        rpr = r.find(qn("w:rPr"))
        # split a multi-child run into one run per child, keeping formatting
        pieces = [r]
        if len(kids) > 1:
            prev = r
            for c in kids[1:]:
                nr = OxmlElement("w:r")
                if rpr is not None:
                    nr.append(copy.deepcopy(rpr))
                nr.append(c)
                prev.addnext(nr)
                pieces.append(nr)
                prev = nr
        for run in pieces:
            t = run.find(qn("w:t"))
            if t is None:
                continue
            s = t.text or ""
            ms = list(LAT_PHRASE.finditer(s))
            if not ms:
                continue
            if len(ms) == 1 and ms[0].start() == 0 and ms[0].end() == len(s):
                set_italic(run)
                n += 1
                continue
            segs, pos = [], 0
            for m in ms:
                if m.start() > pos:
                    segs.append((s[pos:m.start()], False))
                segs.append((m.group(0), True))
                pos = m.end()
            if pos < len(s):
                segs.append((s[pos:], False))
            base = copy.deepcopy(run)
            new_runs = []
            for text, lat in segs:
                nr = copy.deepcopy(base)
                set_t(nr.find(qn("w:t")), text)
                if lat:
                    set_italic(nr)
                    n += 1
                new_runs.append(nr)
            prev = run
            for nr in new_runs:
                prev.addnext(nr)
                prev = nr
            run.getparent().remove(run)
    if n:
        rep.fix("латинский (английский) текст выделен курсивом", n)

# --------------------------------------------------------------------------- main driver
def collect_acronyms(doc) -> set[str]:
    acr = set()
    for p in doc.paragraphs:
        t = p.text
        if letters_upper_ratio(t) < 0.6:
            acr.update(re.findall(r"\b[А-ЯЁA-Z]{2,8}\b", t))
    return acr


def alpha_label(n: int) -> str:
    return RU_LETTERS[(n - 1) % len(RU_LETTERS)]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("output")
    ap.add_argument("--report")
    ap.add_argument("--kind", choices=["diploma", "coursework"], default="diploma")
    ap.add_argument("--line-spacing", choices=["single", "exact18"], default="single")
    ap.add_argument("--no-h1-new-page", action="store_true", help="do not start every section on a new page")
    ap.add_argument("--no-clause-blank", action="store_true", help="(reserved) no blank line before clauses")
    ap.add_argument("--no-italic-latin", action="store_true", help="do not italicise Latin-script text")
    ap.add_argument("--front-pages", type=int, default=None, help="number of unnumbered front pages if there is no СОДЕРЖАНИЕ")
    a = ap.parse_args()
    cfg = Cfg(a)
    rep = Report()

    doc = Document(a.input)
    body = doc.element.body
    setup_styles(doc, cfg, rep)
    page_setup(doc, rep)
    acronyms = collect_acronyms(doc)

    # ---- pass 1: classify + format top-level paragraphs ------------------------------------------
    ctx = {"in_biblio": False}
    roles: list[tuple] = []          # (element, role)
    toc_el = None
    sdt_toc = 0
    removed_blank = 0
    fig_numbers, tab_numbers, formula_numbers = [], [], []
    h1_numbers, h2_numbers = [], []
    bibl_entries = 0
    biblio_counter = 0
    list_counters = defaultdict(int)
    last_list_key = None
    seen_heading_names = {}
    in_appendix = False
    appendix_letters = []

    HEAD_ROLES = {"toc_heading", "abstract_heading", "unnum", "biblio_heading", "h1", "appendix"}
    first_head = None
    all_kids = list(body)
    for i, e0 in enumerate(all_kids):
        if e0.tag == qn("w:p") and classify(doc, e0, {}) in HEAD_ROLES:
            first_head = i
            break
    kid_index = {id(e0): i for i, e0 in enumerate(all_kids)}

    for el in list(body):
        if el.tag == qn("w:sdt"):
            sdt_toc += 1
            continue
        if el.tag == qn("w:p") and first_head is not None and kid_index[id(el)] < first_head \
                and sectpr_of_paragraph(el) is None:
            # title page: keep the author's layout, only neutralise inherited indent/justification
            pp0 = ppr(el)
            if pp0.find(qn("w:ind")) is None:
                ind0 = OxmlElement("w:ind"); ind0.set(qn("w:firstLine"), "0"); ind0.set(qn("w:left"), "0")
                pp0.append(ind0)
            if pp0.find(qn("w:jc")) is None:
                jc0 = OxmlElement("w:jc"); jc0.set(qn("w:val"), "left"); pp0.append(jc0)
            order_ppr(pp0)
            roles.append((el, "title"))
            continue
        if el.tag != qn("w:p"):
            roles.append((el, "tbl" if el.tag == qn("w:tbl") else "other"))
            ctx["in_biblio"] = ctx["in_biblio"] and el.tag == qn("w:tbl")
            continue
        role = classify(doc, el, ctx)
        txt = el_text(el).replace("\n", " ").strip()

        if role == "toc_entry":
            pp = ppr(el)
            for tag in ("w:ind", "w:tabs", "w:jc", "w:spacing"):
                for e in pp.findall(qn(tag)):
                    pp.remove(e)
            roles.append((el, role))
            continue

        if role in ("toc_heading", "abstract_heading", "unnum", "biblio_heading"):
            if role == "toc_heading" and toc_el is None:
                toc_el = el
            seen_heading_names[norm_name(txt)] = True
            fmt_unnumbered(doc, el, role, cfg, rep)
            ctx["in_biblio"] = role == "biblio_heading"
            in_appendix = in_appendix and role == "unnum"
            roles.append((el, role))
            continue
        if role == "appendix":
            ctx["in_biblio"] = False
            m = RE_APPX.match(txt)
            appendix_letters.append(m.group(1).upper())
            merge_appendix_header(doc, el, cfg, rep)
            in_appendix = True
            roles.append((el, role))
            continue
        if role in ("h1", "h2", "h3"):
            ctx["in_biblio"] = False
            lvl = int(role[1])
            auto = numpr_of(doc, el) is not None and not re.match(r"^\d", txt)
            if auto:
                rep.note("Заголовки с автоматической нумерацией Word: номера не видны скрипту, "
                         "проверьте вид «1», «1.1» (без точки) и отступы переноса.")
            fmt_heading(doc, el, lvl, cfg, rep, acronyms, auto)
            mm = re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,2})\s", el_text(el))
            if mm:
                (h1_numbers if lvl == 1 else h2_numbers if lvl == 2 else []).append(mm.group(1))
            roles.append((el, role))
            continue
        if role == "clause_heading":
            fmt_body(el, cfg)
            roles.append((el, "body"))
            continue
        if role == "blank":
            roles.append((el, "blank"))
            continue
        if role == "picture":
            fmt_picture(doc, el, cfg, rep)
            roles.append((el, role))
            continue
        if role == "formula":
            fmt_formula(el, cfg, rep)
            mm = RE_FORMULA_NO.match(el_text(el).replace("\t", "").strip())
            if mm:
                formula_numbers.append(mm.group(1))
            roles.append((el, role))
            continue
        if role == "fig_caption":
            m = RE_FIG.match(txt)
            fig_numbers.append(m.group(1))
            fmt_caption_fig(doc, el, cfg, rep)
            roles.append((el, role))
            continue
        if role in ("tab_caption", "table_cont"):
            m = RE_TAB.match(txt) or RE_TAB_CONT.match(txt)
            if role == "tab_caption":
                tab_numbers.append(m.group(1))
                fmt_caption_tab(doc, el, cfg, rep)
            else:
                strip_leading_ws(el)
                fmt_common(el, cfg, align="left", first=0, before=cfg.line_pt, after=0, keep_next=True)
                set_pstyle(doc, el, "Caption")
            roles.append((el, role))
            continue
        if role == "biblio_entry":
            bibl_entries += 1
            strip_leading_ws(el)
            np_ = numpr_of(doc, el)
            if np_ is not None:
                biblio_counter += 1
                prepend_text(el, f"[{biblio_counter}] ")
                rep.fix("список источников: автонумерация Word заменена на «[N]»")
                drop = True
            else:
                biblio_counter += 1
                t = first_text_node(el)
                if t is not None:
                    s = t.text or ""
                    m = re.match(r"^\s*\[?(\d{1,3})\s*[\].)]\s*", s)
                    if m:
                        if m.group(0).strip() != f"[{m.group(1)}]":
                            set_t(t, f"[{m.group(1)}] " + s[m.end():])
                            rep.fix("список источников: номер приведён к виду «[N]»")
                    else:
                        prepend_text(el, f"[{biblio_counter}] ")
                        rep.fix("список источников: добавлен номер «[N]»")
                drop = False
            fmt_body(el, cfg, drop_num=True)
            roles.append((el, role))
            continue
        if role == "word_list":
            nid, il = numpr_of(doc, el)
            nf = numfmt(doc, nid, il)
            key = (nid, il)
            if nf == "bullet":
                strip_leading_ws(el)
                prepend_text(el, EN_DASH + " ")
                fmt_body(el, cfg, drop_num=True)
                rep.fix("маркированный список Word заменён на «– пункт;»")
            elif nf in ("decimal", "lowerLetter", "russianLower", "decimalZero"):
                list_counters[key] = list_counters[key] + 1 if last_list_key == key else 1
                last_list_key = key
                n = list_counters[key]
                strip_leading_ws(el)
                if nf == "decimal" or nf == "decimalZero":
                    prepend_text(el, ("%d " % n) if il == 0 else ("%d) " % n))
                else:
                    prepend_text(el, alpha_label(n) + ") ")
                fmt_body(el, cfg, drop_num=True)
                if il:
                    pp = el.find(qn("w:pPr")).find(qn("w:ind"))
                    pp.set(qn("w:firstLine"), str(int(2 * INDENT_CM * 567)))
                rep.fix("нумерованный список Word заменён на текстовую нумерацию по СТП")
            else:
                fmt_body(el, cfg)
                rep.warn(f"Список Word с форматом нумерации «{nf}» оставлен как есть – проверьте вручную (п. 2.3.5–2.3.8).")
            roles.append((el, role))
            continue
        # plain text roles
        last_list_key = None
        if role == "dash_item":
            strip_leading_ws(el)
            t = first_text_node(el)
            if t is not None:
                s = t.text or ""
                ns = re.sub(r"^[–—−\-]\s*", EN_DASH + " ", s)
                if ns != s:
                    set_t(t, ns)
                    rep.fix("пункт перечисления: дефис -> «– »")
            fmt_body(el, cfg)
        elif role == "paren_item":
            fmt_body(el, cfg)
        elif role == "num_item":
            strip_leading_ws(el)
            t = first_text_node(el)
            if t is not None:
                s = t.text or ""
                set_t(t, re.sub(r"^(\d{1,2})\.\s+", r"\1 ", s))
                rep.fix("перечисление: «1.» -> «1 » (без точки)")
            fmt_body(el, cfg)
        elif role == "note":
            strip_leading_ws(el)
            t = first_text_node(el)
            if t is not None:
                s = t.text or ""
                ns = re.sub(r"^(Примечани[ея])\s*[\-—:]\s*", rf"\1 {EN_DASH} ", s)
                if ns != s:
                    set_t(t, ns)
            fmt_body(el, cfg)
        elif role == "where":
            strip_leading_ws(el)
            fmt_common(el, cfg, align="both", first=0)
        else:
            fmt_body(el, cfg)
        roles.append((el, role))

    # ---- pass 2: tidy blank paragraphs, spacing collapse, captions after tables -------------------
    kids = list(body)
    pos = {id(e): i for i, e in enumerate(kids)}
    role_of = {id(e): r for e, r in roles}
    # blank paragraphs next to elements that carry their own spacing are redundant
    SPACED = {"h1", "h2", "h3", "unnum", "toc_heading", "abstract_heading", "biblio_heading", "appendix", "formula",
              "picture", "fig_caption", "tab_caption", "table_cont", "tbl"}
    for e, r in roles:
        if r != "blank" or e.getparent() is None:
            continue
        prv, nxt = e.getprevious(), e.getnext()
        pr = role_of.get(id(prv)) if prv is not None else None
        nr = role_of.get(id(nxt)) if nxt is not None else None
        if sectpr_of_paragraph(e) is not None:
            continue
        if (pr in SPACED) or (nr in SPACED) or (pr == "blank"):
            e.getparent().remove(e)
            removed_blank += 1
    if removed_blank:
        rep.fix("удалены пустые строки, заменённые интервалами (до/после заголовков, формул, рисунков, таблиц)", removed_blank)

    # a caption that stands right after a table (and none before) -> move above
    moved = 0
    for e, r in roles:
        if r == "tab_caption" and e.getparent() is not None:
            prv = e.getprevious()
            if prv is not None and prv.tag == qn("w:tbl"):
                before_prev = prv.getprevious()
                if before_prev is None or role_of.get(id(before_prev)) not in ("tab_caption", "table_cont"):
                    prv.addprevious(e)
                    moved += 1
    if moved:
        rep.fix("название таблицы перенесено над таблицу", moved)

    # tables
    for i, tbl in enumerate(doc.tables, 1):
        fmt_table(doc, tbl, cfg, rep, i)
    # paragraph right after a table: blank line
    for e, r in roles:
        if r == "tbl" and e.getparent() is not None:
            nxt = e.getnext()
            if nxt is not None and nxt.tag == qn("w:p") and role_of.get(id(nxt)) not in SPACED:
                sp = ppr(nxt).find(qn("w:spacing"))
                if sp is not None:
                    sp.set(qn("w:before"), str(int(cfg.line_pt * 20)))

    # collapse spacing: when previous paragraph already has space after, the next one drops its space before
    ps = [e for e in body if e.tag == qn("w:p")]
    for prev, cur in zip(ps, ps[1:]):
        if cur.getprevious() is not prev:
            continue
        sp_p = prev.find(qn("w:pPr")).find(qn("w:spacing")) if prev.find(qn("w:pPr")) is not None else None
        sp_c = cur.find(qn("w:pPr")).find(qn("w:spacing")) if cur.find(qn("w:pPr")) is not None else None
        if sp_p is None or sp_c is None:
            continue
        after = int(sp_p.get(qn("w:after")) or 0)
        before = int(sp_c.get(qn("w:before")) or 0)
        if after and before:
            sp_c.set(qn("w:before"), "0") if after >= before else None
            if after < before:
                sp_p.set(qn("w:after"), "0")
    # headings that start a new page need no space before
    # fake text cleaning inside body: multiple spaces, " - " between words
    n_sp = n_dash = 0
    for p_el in body.iter(qn("w:p")):
        if p_el.getparent() is not None and p_el.getparent().tag == qn("w:sdtContent"):
            continue
        for t in text_nodes(p_el):
            s = t.text or ""
            ns = re.sub(r"(?<=\S)[  ]{2,}(?=\S)", " ", s)
            ns2 = re.sub(r"(?<=\s)[\-—](?=\s)", EN_DASH, ns)
            if ns != s:
                n_sp += 1
            if ns2 != ns:
                n_dash += 1
            if ns2 != s:
                set_t(t, ns2)
    if n_sp:
        rep.fix("лишние пробелы между словами", n_sp)
    if n_dash:
        rep.fix("дефис/длинное тире между словами заменено на «–»", n_dash)

    # fonts / sizes / colours in runs
    run_props_cleanup(body, rep)
    # appendix headers are bold as a whole
    for e, r in roles:
        if r == "appendix":
            for b in list(e.iter(qn("w:b"))):
                if b.getparent().tag == qn("w:rPr"):
                    b.getparent().remove(b)
    # headings: no underline
    for e, r in roles:
        if r in ("h1", "h2", "h3", "unnum", "toc_heading", "abstract_heading", "biblio_heading", "appendix"):
            for u in e.iter(qn("w:u")):
                u.getparent().remove(u)

    fix_pictures(doc, rep)
    if cfg.italic_latin:
        italicize_latin(doc, body, rep)
    setup_sections_and_footers(doc, toc_el, cfg, rep)

    # TOC field -> update on open
    has_toc_field = sdt_toc > 0 or any("TOC" in (i.text or "") for i in body.iter(qn("w:instrText")))
    if has_toc_field:
        st = doc.settings.element
        if st.find(qn("w:updateFields")) is None:
            uf = OxmlElement("w:updateFields")
            uf.set(qn("w:val"), "true")
            st.append(uf)
        rep.note("В документе есть поле оглавления: при открытии Word предложит обновить поля – нажмите «Да», "
                 "чтобы номера страниц и заголовки в оглавлении стали актуальными.")
    elif toc_el is not None:
        rep.warn("Заголовок «СОДЕРЖАНИЕ» есть, но автоматического оглавления (поля) нет: вставьте его "
                 "(Ссылки → Оглавление) или проверьте ручное содержание: заголовки соединены отточием с номером страницы справа, "
                 "подразделы смещены вправо на 2 знака.")

    # ---- checks ------------------------------------------------------------------------------------
    full_text = "\n".join(el_text(p) for p in body.iter(qn("w:p")))
    wanted = {"реферат": "РЕФЕРАТ", "содержание": "СОДЕРЖАНИЕ", "введение": "ВВЕДЕНИЕ", "заключение": "ЗАКЛЮЧЕНИЕ",
              "список использованных источников": "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"}
    for k, v in wanted.items():
        if k not in seen_heading_names and not (k == "список использованных источников" and
                                                  ("список литературы" in seen_heading_names or
                                                   "библиографический список" in seen_heading_names)):
            rep.warn(f"Не найден обязательный элемент пояснительной записки: {v} (п. 1.2.5).")
    if "список литературы" in seen_heading_names or "библиографический список" in seen_heading_names:
        rep.warn("Раздел называется «Список литературы» – по СТП (п. 1.2.5, 2.8.1) он должен называться "
                 "«СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ». Переименуйте при необходимости.")
    if re.search(r"wikipedia|википеди", full_text, re.I):
        rep.warn("В тексте встречается «Wikipedia/Википедия»: по п. 1.2.16 вики-ресурсы нельзя использовать как источники.")
    if a.kind == "diploma" and "введение" in seen_heading_names and "выполнен мной лично" not in full_text:
        rep.warn("Во введении нет заключительного предложения: «Данный дипломный проект выполнен мной лично, проверен на "
                 "заимствования, процент оригинальности составляет ХХ% (отчет о проверке на заимствования прилагается).» (п. 1.2.11).")
    rep.note("Титульный лист, задание, реферат, перечень элементов и ведомость документов не создаются автоматически "
             "– их форма задана приложениями А–Д СТП; проверьте их вручную.")

    def check_refs(nums, kind_word, pattern):
        for n in dict.fromkeys(nums):
            n_esc = re.escape(n)
            if not re.search(pattern % n_esc, full_text, re.I):
                # references are everything except the caption itself
                rep.warn(f"{kind_word} {n}: в тексте нет ссылки (п. 2.5.6 / 2.6.1 требуют ссылки на все рисунки и таблицы).")

    def count_mentions(nums, pat):
        res = {}
        for n in dict.fromkeys(nums):
            res[n] = len(re.findall(pat % re.escape(n), full_text, re.I))
        return res

    for p in body.iter(qn("w:p")):
        t = el_text(p)
        if "1.2" in t:
            print("P with 1.2 text:", repr(t[:60]))
    for p in body.iter(qn("w:p")):
        t = el_text(p)
        if "Страница курса на платформе Stepik" in t or "Рисунок 1.2" in t:
            print("FOUND P94:", repr(t))
    print("DEBUG count_mentions fig_numbers:", count_mentions(fig_numbers, r"рисун(?:ок|ке|ка|ку|ком|ки)\s+%s(?![\d.]*\d)"))
    for n, c in count_mentions(fig_numbers, r"рисун(?:ок|ке|ка|ку|ком|ки)\s+%s(?![\d.]*\d)").items():
        if c < 2:        # one mention is the caption itself
            rep.warn(f"Рисунок {n}: в тексте нет ссылки на него (п. 2.5.6).")
    for n, c in count_mentions(tab_numbers, r"таблиц[аеуыой]*\s+%s(?![\d.]*\d)").items():
        if c < 2:
            rep.warn(f"Таблица {n}: в тексте нет ссылки на неё (п. 2.6.1).")
    for L in appendix_letters:
        if len(re.findall(r"приложени[еяию]\s+" + re.escape(L) + r"\b", full_text, re.I)) < 2:
            rep.warn(f"Приложение {L}: в тексте нет ссылки на него (п. 2.7.2).")
    for L in appendix_letters:
        if L in "ЁЗЙОЧЪЫЬ":
            rep.warn(f"Приложение {L}: буквы Ё, З, Й, О, Ч, Ъ, Ы, Ь для обозначения приложений не применяются (п. 2.7.2).")
    if appendix_letters:
        exp = [c for c in "АБВГДЕЖИКЛМНПРСТУФХЦШЩЭЮЯ"][:len(appendix_letters)]
        if appendix_letters != exp:
            rep.warn(f"Приложения идут не подряд по алфавиту: {', '.join(appendix_letters)} (ожидалось {', '.join(exp)}).")

    # citations in order
    body_text = re.sub(r"\n\[\d{1,3}\][^\n]*", "", full_text)
    raw_cites = re.findall(r"\[([0-9\s,\–\-]+)\]", body_text)
    cites = []
    for rc in raw_cites:
        for part in re.split(r"[,–\-]", rc):
            part = part.strip()
            if part.isdigit():
                cites.append(int(part))
    seen, maxn, bad = set(), 0, None
    for c in cites:
        if c not in seen:
            seen.add(c)
            if c != maxn + 1 and bad is None and c > maxn + 1:
                bad = (c, maxn + 1)
            maxn = max(maxn, c)
    if bad:
        rep.warn(f"Ссылки на источники в тексте идут не в порядке появления: первой встретилась [{bad[0]}], ожидалась [{bad[1]}] (п. 2.8.3).")
    if bibl_entries and cites and max(cites) > bibl_entries:
        rep.warn(f"В тексте есть ссылка [{max(cites)}], а в списке только {bibl_entries} источников.")

    # numbering sequences
    def seq_check(nums, label):
        if not nums:
            return
        groups = defaultdict(list)
        for n in nums:
            if "." in n:
                a_, b_ = n.rsplit(".", 1)
                groups[a_].append(int(b_) if b_.isdigit() else 0)
            else:
                groups[""].append(int(n) if n.isdigit() else 0)
        for g, lst in groups.items():
            if lst != list(range(1, len(lst) + 1)):
                rep.warn(f"{label}: нумерация {'в разделе ' + g if g else 'сквозная'} не последовательна: {lst} (ожидалось 1..{len(lst)}).")
        if len(groups) > 1 and "" in groups:
            rep.warn(f"{label}: смешана сквозная и пораздельная нумерация (п. 2.5.5/2.6.2/2.4.6).")

    seq_check(fig_numbers, "Рисунки")
    seq_check(tab_numbers, "Таблицы")
    seq_check(formula_numbers, "Формулы")
    if h1_numbers:
        ints = [int(x) for x in h1_numbers]
        if ints != list(range(1, len(ints) + 1)):
            rep.warn(f"Номера разделов не последовательны: {ints}.")
    by = defaultdict(list)
    for n in h2_numbers:
        a_, b_ = n.split(".")
        by[a_].append(int(b_))
    for k, lst in by.items():
        if lst != list(range(1, len(lst) + 1)):
            rep.warn(f"Номера подразделов раздела {k} не последовательны: {lst}.")

    doc.save(a.output)
    md = rep.markdown()
    if a.report:
        open(a.report, "w", encoding="utf-8").write(md)
    print(md)


if __name__ == "__main__":
    main()
