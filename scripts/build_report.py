"""
Formal Chinese Report DOCX Generator (formal-report skill).

Produces publication-grade Chinese reports (.docx) strictly conforming to:
- A4 paper, Normal margins (Top/Bottom 2.54 cm, Left/Right 3.18 cm)
- Pure black text & headings (#000000); no decorative separators or weird cover graphics
- Body: SimSun (宋体) + Times New Roman, 小四 (12 pt), 1.2x line spacing, 2-char first-line indent, justified
- Headings 1-3: SimHei (黑体) + Times New Roman, bold black, numeric multi-level (1 / 1.1 / 1.1.1)
- Tables: Strict three-line tables (三线表), light gray header (#EDEDED), white body (#FFFFFF), 五号 (10.5 pt)
- Captions: 五号 (10.5 pt), table captions above centered, figure captions below centered
- Equations: Centered native Word OMML (<m:oMath>), right-aligned continuous numbering (1), (2), ...
- Cover page (Section 1): Clean text-only layout (top-left optional metadata, middle-center title, bottom-center signature)
- TOC page (Section 2, enabled by default): Native Word TOC field styled in black SimSun + Times New Roman
- Body (Section 3): Brief header + right-aligned "PAGE / SECTIONPAGES" (e.g. 1 / 12) footer starting at 1

Usage:
    python build_report.py --spec report.json --out output.docx
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from latex_omml import latex_to_omml  # noqa: E402

# ---------------------------------------------------------------------------
# Constants (Formal Chinese Report Standard)
# ---------------------------------------------------------------------------

PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7
MARGIN_TOP_CM = 2.54
MARGIN_BOTTOM_CM = 2.54
MARGIN_LEFT_CM = 3.18
MARGIN_RIGHT_CM = 3.18
PRINTABLE_WIDTH_CM = round(PAGE_WIDTH_CM - MARGIN_LEFT_CM - MARGIN_RIGHT_CM, 2)  # 14.64 cm

FONT_CN_BODY = "宋体"
FONT_CN_HEADING = "黑体"
FONT_LATIN = "Times New Roman"

COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)
HEX_BLACK = "000000"
HEX_TABLE_HEADER_BG = "EDEDED"
HEX_WHITE = "FFFFFF"

# Disallowed decorative/clutter patterns in formal text
_DIVIDER_RE = re.compile(r"^\s*([-=_*─━═—]{3,})\s*$")
_EMOJI_RE = re.compile(
    r"[\U0001F300-\U0001FAFF\u2600-\u27BF\u25A0-\u25FF]"
)

# Inline tokenizer: supports **bold** and $inline math$
_INLINE_RE = re.compile(r"(\*\*[^*]+\*\*|\$[^$\n]+\$)")


# ---------------------------------------------------------------------------
# Low-level OOXML Helpers
# ---------------------------------------------------------------------------

def _clear_theme_fonts(rFonts: OxmlElement) -> None:
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        key = qn(f"w:{attr}")
        if key in rFonts.attrib:
            del rFonts.attrib[key]


def set_rpr_fonts(
    rPr: OxmlElement,
    east_asia: str = FONT_CN_BODY,
    latin: str = FONT_LATIN,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = HEX_BLACK,
    underline: Optional[bool] = None,
) -> None:
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    _clear_theme_fonts(rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:cs"), latin)
    rFonts.set(qn("w:eastAsia"), east_asia)

    if size_pt is not None:
        half_pts = str(int(round(size_pt * 2)))
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), half_pts)

    if bold is not None:
        for tag in ("w:b", "w:bCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), "1" if bold else "0")

    if italic is not None:
        for tag in ("w:i", "w:iCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), "1" if italic else "0")

    if color_hex is not None:
        col = rPr.find(qn("w:color"))
        if col is None:
            col = OxmlElement("w:color")
            rPr.append(col)
        col.set(qn("w:val"), color_hex)
        for attr in ("themeColor", "themeTint", "themeShade"):
            k = qn(f"w:{attr}")
            if k in col.attrib:
                del col.attrib[k]

    if underline is not None:
        u = rPr.find(qn("w:u"))
        if u is None:
            u = OxmlElement("w:u")
            rPr.append(u)
        u.set(qn("w:val"), "single" if underline else "none")


def set_run_style(
    run,
    east_asia: str = FONT_CN_BODY,
    latin: str = FONT_LATIN,
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    color_hex: str = HEX_BLACK,
) -> None:
    run.font.name = latin
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = COLOR_BLACK if color_hex == HEX_BLACK else RGBColor.from_string(color_hex)
    rPr = run._r.get_or_add_rPr()
    set_rpr_fonts(
        rPr,
        east_asia=east_asia,
        latin=latin,
        size_pt=size_pt,
        bold=bold,
        italic=italic,
        color_hex=color_hex,
    )


def set_first_line_indent_chars(paragraph, chars: float = 2.0, font_size_pt: float = 12.0) -> None:
    """Set exact CJK first-line indent (firstLineChars) plus twips fallback."""
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))
    ind.set(qn("w:firstLine"), str(int(round(chars * font_size_pt * 20))))


def clear_paragraph_indent(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is not None:
        pPr.remove(ind)
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.left_indent = Pt(0)
    paragraph.paragraph_format.right_indent = Pt(0)


def set_paragraph_bottom_border(paragraph, sz_eighths: int = 4, color_hex: str = HEX_BLACK, space: int = 4) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    bottom = pBdr.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        pBdr.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz_eighths))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color_hex)


def set_section_page_setup(section) -> None:
    section.page_width = Cm(PAGE_WIDTH_CM)
    section.page_height = Cm(PAGE_HEIGHT_CM)
    section.top_margin = Cm(MARGIN_TOP_CM)
    section.bottom_margin = Cm(MARGIN_BOTTOM_CM)
    section.left_margin = Cm(MARGIN_LEFT_CM)
    section.right_margin = Cm(MARGIN_RIGHT_CM)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.75)


def set_section_start_page_number(section, start: int = 1) -> None:
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:start"), str(start))


def add_word_field(
    paragraph,
    field_instruction: str,
    placeholder: str = "",
    east_asia: str = FONT_CN_BODY,
    latin: str = FONT_LATIN,
    size_pt: float = 9.0,
    bold: bool = False,
) -> None:
    """Insert a proper Word complex field (begin -> instrText -> separate -> result -> end)."""
    r_begin = paragraph.add_run()
    set_run_style(r_begin, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=bold)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)

    r_instr = paragraph.add_run()
    set_run_style(r_instr, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=bold)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    set_run_style(r_sep, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=bold)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    if placeholder:
        r_res = paragraph.add_run(placeholder)
        set_run_style(r_res, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=bold)

    r_end = paragraph.add_run()
    set_run_style(r_end, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=bold)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def enable_auto_update_fields(doc: Document) -> None:
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        upd = OxmlElement("w:updateFields")
        upd.set(qn("w:val"), "true")
        settings.append(upd)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)


def set_cell_margins(cell, top_pt: float = 4.5, bottom_pt: float = 4.5, left_pt: float = 6.0, right_pt: float = 6.0) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for side, val_pt in (("top", top_pt), ("bottom", bottom_pt), ("left", left_pt), ("right", right_pt)):
        el = tcMar.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcMar.append(el)
        el.set(qn("w:w"), str(int(round(val_pt * 20))))
        el.set(qn("w:type"), "dxa")


def set_cell_borders(cell, **borders: Tuple[str, int, str]) -> None:
    """borders: side -> (val, sz_eighths, color_hex), e.g., bottom=('single', 6, '000000')."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, (bval, sz, col) in borders.items():
        el = tcBorders.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcBorders.append(el)
        el.set(qn("w:val"), bval)
        if bval != "none" and bval != "nil":
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), col)


def set_table_borders_none(table) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblBorders = parse_xml(
        f"<w:tblBorders {nsdecls('w')}>"
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(tblBorders)


def set_table_three_line_borders(table) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    # 1.5 pt = 12 eighths of a point
    tblBorders = parse_xml(
        f"<w:tblBorders {nsdecls('w')}>"
        f'<w:top w:val="single" w:sz="12" w:space="0" w:color="{HEX_BLACK}"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="{HEX_BLACK}"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(tblBorders)


def set_table_fixed_width(table, col_widths_cm: List[float]) -> None:
    total_dxa = int(round(sum(col_widths_cm) * 566.929))
    tblPr = table._tbl.tblPr

    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is None:
        tblLayout = OxmlElement("w:tblLayout")
        tblPr.append(tblLayout)
    tblLayout.set(qn("w:type"), "fixed")

    # Update tblGrid
    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w_cm in col_widths_cm:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w_cm * 566.929))))
            tblGrid.append(gc)

    for row in table.rows:
        for cell, w_cm in zip(row.cells, col_widths_cm):
            cell.width = Cm(w_cm)
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(int(round(w_cm * 566.929))))
            tcW.set(qn("w:type"), "dxa")


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def set_row_tbl_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def set_row_exact_height(row, height_cm: float) -> None:
    trPr = row._tr.get_or_add_trPr()
    trHeight = trPr.find(qn("w:trHeight"))
    if trHeight is None:
        trHeight = OxmlElement("w:trHeight")
        trPr.append(trHeight)
    trHeight.set(qn("w:val"), str(int(round(height_cm * 566.929))))
    trHeight.set(qn("w:hRule"), "exact")


# ---------------------------------------------------------------------------
# Document Style Configuration
# ---------------------------------------------------------------------------

def configure_styles(doc: Document) -> None:
    # Normal style
    normal = doc.styles["Normal"]
    normal.font.name = FONT_LATIN
    normal.font.size = Pt(12)
    normal.font.color.rgb = COLOR_BLACK
    set_rpr_fonts(normal._element.get_or_add_rPr(), east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=12, bold=False, color_hex=HEX_BLACK)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.line_spacing = 1.2
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    # Headings 1-3: SimHei + Times New Roman, bold, pure black, left-aligned
    heading_specs = {
        "Heading 1": (16.0, 12.0, 6.0),  # 三号
        "Heading 2": (14.0, 8.0, 4.0),   # 四号
        "Heading 3": (12.0, 6.0, 2.0),   # 小四
    }
    for style_name, (size_pt, before_pt, after_pt) in heading_specs.items():
        st = doc.styles[style_name]
        st.font.name = FONT_LATIN
        st.font.size = Pt(size_pt)
        st.font.bold = True
        st.font.color.rgb = COLOR_BLACK
        set_rpr_fonts(
            st._element.get_or_add_rPr(),
            east_asia=FONT_CN_HEADING,
            latin=FONT_LATIN,
            size_pt=size_pt,
            bold=True,
            color_hex=HEX_BLACK,
        )
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.2
        pf.space_before = Pt(before_pt)
        pf.space_after = Pt(after_pt)
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        pf.keep_with_next = True

    # Ensure TOC 1 / TOC 2 / TOC 3 styles exist and look clean (black, dot leader, right-aligned page num)
    toc_specs = [
        ("TOC 1", "toc 1", 12.0, True, 0.0, 3.0, 2.0),
        ("TOC 2", "toc 2", 12.0, False, 0.74, 1.0, 1.0),
        ("TOC 3", "toc 3", 12.0, False, 1.48, 0.0, 1.0),
    ]
    for style_name, style_id_name, size_pt, is_bold, indent_cm, before_pt, after_pt in toc_specs:
        st = _get_or_create_paragraph_style(doc, style_name, style_id_name)
        set_rpr_fonts(
            st._element.get_or_add_rPr(),
            east_asia=FONT_CN_BODY,
            latin=FONT_LATIN,
            size_pt=size_pt,
            bold=is_bold,
            color_hex=HEX_BLACK,
            underline=False,
        )
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.left_indent = Cm(indent_cm)
        pf.first_line_indent = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.2
        pf.space_before = Pt(before_pt)
        pf.space_after = Pt(after_pt)
        pf.tab_stops.clear_all()
        pf.tab_stops.add_tab_stop(Cm(PRINTABLE_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    # Ensure Hyperlink style stays black & non-underlined (so TOC hyperlinks aren't blue)
    try:
        hl = doc.styles["Hyperlink"]
        set_rpr_fonts(hl._element.get_or_add_rPr(), east_asia=FONT_CN_BODY, latin=FONT_LATIN, color_hex=HEX_BLACK, underline=False)
    except KeyError:
        styles_el = doc.styles.element
        hl_el = parse_xml(
            f'<w:style {nsdecls("w")} w:type="character" w:styleId="Hyperlink">'
            '<w:name w:val="Hyperlink"/>'
            '<w:rPr><w:color w:val="000000"/><w:u w:val="none"/></w:rPr>'
            "</w:style>"
        )
        styles_el.append(hl_el)


def _get_or_create_paragraph_style(doc: Document, display_name: str, built_in_name: str):
    for candidate in (display_name, built_in_name):
        try:
            return doc.styles[candidate]
        except KeyError:
            pass
    style_id = display_name.replace(" ", "")
    styles_el = doc.styles.element
    st_el = parse_xml(
        f'<w:style {nsdecls("w")} w:type="paragraph" w:styleId="{style_id}">'
        f'<w:name w:val="{built_in_name}"/>'
        '<w:basedOn w:val="Normal"/>'
        '<w:pPr/><w:rPr/>'
        "</w:style>"
    )
    styles_el.append(st_el)
    return doc.styles[built_in_name]


# ---------------------------------------------------------------------------
# Inline Text Rendering (plain + **bold** + $inline math$)
# ---------------------------------------------------------------------------

def _sanitize_text(text: str, warnings: List[str], context: str) -> str:
    if _EMOJI_RE.search(text):
        warnings.append(f"[{context}] Removed decorative symbol/emoji from formal report text.")
        text = _EMOJI_RE.sub("", text)
    return text


def add_formatted_text(
    paragraph,
    text: str,
    east_asia: str = FONT_CN_BODY,
    latin: str = FONT_LATIN,
    size_pt: float = 12.0,
    base_bold: bool = False,
    warnings: Optional[List[str]] = None,
    context: str = "paragraph",
) -> None:
    if warnings is not None:
        text = _sanitize_text(text, warnings, context)

    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            set_run_style(r, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=base_bold)
        token = m.group(0)
        if token.startswith("**") and token.endswith("**"):
            inner = token[2:-2]
            r = paragraph.add_run(inner)
            set_run_style(r, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=True)
        elif token.startswith("$") and token.endswith("$"):
            latex = token[1:-1].strip()
            omml = latex_to_omml(latex, display="inline")
            if omml is not None:
                paragraph._p.append(omml)
            else:
                r = paragraph.add_run(latex)
                set_run_style(r, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=base_bold, italic=True)
        pos = m.end()

    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_style(r, east_asia=east_asia, latin=latin, size_pt=size_pt, bold=base_bold)


# ---------------------------------------------------------------------------
# Sections: Cover Page, TOC Page, Body Header/Footer
# ---------------------------------------------------------------------------

def _normalize_metadata_lines(raw: Any) -> List[str]:
    """Accept list[str], dict[str, str], or str; drop any empty values cleanly."""
    if not raw:
        return []
    if isinstance(raw, str):
        s = raw.strip()
        return [s] if s else []
    if isinstance(raw, dict):
        lines = []
        for k, v in raw.items():
            if v is not None and str(v).strip():
                lines.append(f"{str(k).strip()}：{str(v).strip()}")
        return lines
    if isinstance(raw, list):
        lines = []
        for item in raw:
            if isinstance(item, dict):
                lines.extend(_normalize_metadata_lines(item))
            elif item is not None and str(item).strip():
                lines.append(str(item).strip())
        return lines
    return []


def build_cover_page(doc: Document, cover: Dict[str, Any], warnings: List[str]) -> None:
    sec = doc.sections[0]
    set_section_page_setup(sec)
    # Keep Section 1 header and footer strictly empty
    sec.header.paragraphs[0].text = ""
    sec.footer.paragraphs[0].text = ""

    # 3-row invisible full-page layout table guarantees exact top-left / middle-center / bottom-center
    # positioning with zero decorative graphics and zero risk of overflowing to a blank page.
    tbl = doc.add_table(rows=3, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders_none(tbl)
    set_table_fixed_width(tbl, [PRINTABLE_WIDTH_CM])

    row_specs = [
        (4.5, WD_ALIGN_VERTICAL.TOP),
        (13.5, WD_ALIGN_VERTICAL.CENTER),
        (5.8, WD_ALIGN_VERTICAL.BOTTOM),
    ]
    for row, (h_cm, valign) in zip(tbl.rows, row_specs):
        set_row_exact_height(row, h_cm)
        set_row_cant_split(row)
        cell = row.cells[0]
        cell.vertical_alignment = valign
        set_cell_margins(cell, top_pt=0, bottom_pt=0, left_pt=0, right_pt=0)

    # Row 0: Top-left optional metadata (contract no, manuscript no, doc no, etc.)
    top_lines = _normalize_metadata_lines(cover.get("top_left"))
    cell_top = tbl.rows[0].cells[0]
    if top_lines:
        for idx, line in enumerate(top_lines):
            p = cell_top.paragraphs[0] if idx == 0 else cell_top.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            clear_paragraph_indent(p)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(_sanitize_text(line, warnings, "cover.top_left"))
            set_run_style(r, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=10.5, bold=False)
    else:
        p = cell_top.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

    # Row 1: Center main title + optional subtitle
    cell_mid = tbl.rows[1].cells[0]
    title = str(cover.get("title", "")).strip()
    subtitle = str(cover.get("subtitle", "")).strip()

    # Prevent awkward 1-3 char orphan wrapping on medium-long single-line titles
    title_size_pt = float(cover.get("title_size_pt", 22.0))
    if "title_size_pt" not in cover and "\n" not in title:
        cjk_units = sum(1.0 if ord(ch) > 127 else 0.55 for ch in title)
        if 17.0 < cjk_units <= 19.5:
            title_size_pt = 20.0
        elif 19.5 < cjk_units <= 21.5:
            title_size_pt = 18.5

    title_lines = [ln.strip() for ln in title.splitlines() if ln.strip()] or [""]
    for t_idx, t_line in enumerate(title_lines):
        p_title = cell_mid.paragraphs[0] if t_idx == 0 else cell_mid.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_paragraph_indent(p_title)
        p_title.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        p_title.paragraph_format.line_spacing = 1.3
        p_title.paragraph_format.space_before = Pt(0)
        is_last_tline = t_idx == len(title_lines) - 1
        p_title.paragraph_format.space_after = Pt(12 if (is_last_tline and subtitle) else (4 if not is_last_tline else 0))
        r_title = p_title.add_run(_sanitize_text(t_line, warnings, "cover.title"))
        set_run_style(r_title, east_asia=FONT_CN_HEADING, latin=FONT_LATIN, size_pt=title_size_pt, bold=True)

    if subtitle:
        p_sub = cell_mid.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_paragraph_indent(p_sub)
        p_sub.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        p_sub.paragraph_format.line_spacing = 1.3
        p_sub.paragraph_format.space_before = Pt(4)
        p_sub.paragraph_format.space_after = Pt(0)
        r_sub = p_sub.add_run(_sanitize_text(subtitle, warnings, "cover.subtitle"))
        set_run_style(r_sub, east_asia=FONT_CN_HEADING, latin=FONT_LATIN, size_pt=15.0, bold=False)

    # Row 2: Bottom-center signature block (organization, author, date, or custom bottom_info)
    bottom_lines: List[str] = []
    if cover.get("bottom_info"):
        bottom_lines.extend(_normalize_metadata_lines(cover.get("bottom_info")))
    else:
        for key in ("organization", "author", "date"):
            val = cover.get(key)
            if val is not None and str(val).strip():
                bottom_lines.append(str(val).strip())

    cell_bot = tbl.rows[2].cells[0]
    if bottom_lines:
        for idx, line in enumerate(bottom_lines):
            p = cell_bot.paragraphs[0] if idx == 0 else cell_bot.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            clear_paragraph_indent(p)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4 if idx < len(bottom_lines) - 1 else 0)
            r = p.add_run(_sanitize_text(line, warnings, "cover.bottom"))
            set_run_style(r, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=14.0, bold=False)
    else:
        p = cell_bot.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

    # Compact trailing paragraph (Word requires a paragraph after a table before a section break)
    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(0)
    p_end.paragraph_format.space_after = Pt(0)
    p_end.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p_end.paragraph_format.line_spacing = Pt(1)


def build_toc_section(doc: Document, toc_title: str = "目  录") -> None:
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_section_page_setup(sec)
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    sec.header.paragraphs[0].text = ""
    sec.footer.paragraphs[0].text = ""

    # TOC heading (styled directly, NOT using Heading 1, so it does not self-reference)
    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    clear_paragraph_indent(p_hdr)
    p_hdr.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    p_hdr.paragraph_format.line_spacing = 1.2
    p_hdr.paragraph_format.space_before = Pt(0)
    p_hdr.paragraph_format.space_after = Pt(12)
    r_hdr = p_hdr.add_run(toc_title)
    set_run_style(r_hdr, east_asia=FONT_CN_HEADING, latin=FONT_LATIN, size_pt=16.0, bold=True)

    # Native Word TOC field
    p_toc = doc.add_paragraph()
    clear_paragraph_indent(p_toc)
    p_toc.paragraph_format.space_before = Pt(0)
    p_toc.paragraph_format.space_after = Pt(0)
    add_word_field(
        p_toc,
        'TOC \\o "1-3" \\h \\z \\u',
        placeholder="（目录将在 Word 打开或后处理更新域时自动生成）",
        east_asia=FONT_CN_BODY,
        latin=FONT_LATIN,
        size_pt=12.0,
    )


def build_body_section(doc: Document, header_text: str, footer_left: str = "") -> None:
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_section_page_setup(sec)
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    set_section_start_page_number(sec, start=1)

    # Header: brief title, centered, 小五 (9 pt), pure black, clean thin bottom rule (0.5 pt)
    hp = sec.header.paragraphs[0]
    hp.text = ""
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    clear_paragraph_indent(hp)
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)
    if header_text.strip():
        hr = hp.add_run(header_text.strip())
        set_run_style(hr, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=9.0, bold=False)
        set_paragraph_bottom_border(hp, sz_eighths=4, color_hex=HEX_BLACK, space=4)

    # Footer: right-aligned "PAGE / SECTIONPAGES" (e.g., "1 / 12"), 小五 (9 pt), pure black
    fp = sec.footer.paragraphs[0]
    fp.text = ""
    clear_paragraph_indent(fp)
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)

    if footer_left.strip():
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fp.paragraph_format.tab_stops.clear_all()
        fp.paragraph_format.tab_stops.add_tab_stop(Cm(PRINTABLE_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
        r_left = fp.add_run(footer_left.strip() + "\t")
        set_run_style(r_left, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=9.0, bold=False)
    else:
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    add_word_field(fp, "PAGE", placeholder="1", east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=9.0)
    r_sep = fp.add_run(" / ")
    set_run_style(r_sep, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=9.0, bold=False)
    add_word_field(fp, "SECTIONPAGES", placeholder="1", east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=9.0)


# ---------------------------------------------------------------------------
# Body Block Builders
# ---------------------------------------------------------------------------

class ReportBuilder:
    def __init__(self, doc: Document, base_dir: Path):
        self.doc = doc
        self.base_dir = base_dir
        self.h_counts = [0, 0, 0]
        self.table_count = 0
        self.figure_count = 0
        self.equation_count = 0
        self.warnings: List[str] = []
        self._tmp_files: List[Path] = []

    def add_heading(self, block: Dict[str, Any]) -> None:
        level = int(block.get("level", 1))
        level = max(1, min(3, level))
        raw_text = _sanitize_text(str(block.get("text", "")).strip(), self.warnings, f"heading.L{level}")
        if not raw_text:
            return

        auto_num = block.get("auto_number", True)
        already_numbered = bool(re.match(r"^\d+(?:\.\d+)*\s+", raw_text))
        if auto_num and not already_numbered:
            if level == 1:
                self.h_counts[0] += 1
                self.h_counts[1] = 0
                self.h_counts[2] = 0
                prefix = f"{self.h_counts[0]}"
            elif level == 2:
                if self.h_counts[0] == 0:
                    self.h_counts[0] = 1
                self.h_counts[1] += 1
                self.h_counts[2] = 0
                prefix = f"{self.h_counts[0]}.{self.h_counts[1]}"
            else:
                if self.h_counts[0] == 0:
                    self.h_counts[0] = 1
                if self.h_counts[1] == 0:
                    self.h_counts[1] = 1
                self.h_counts[2] += 1
                prefix = f"{self.h_counts[0]}.{self.h_counts[1]}.{self.h_counts[2]}"
            display_text = f"{prefix}  {raw_text}"
        else:
            display_text = raw_text

        size_map = {1: 16.0, 2: 14.0, 3: 12.0}
        p = self.doc.add_paragraph(style=f"Heading {level}")
        r = p.add_run(display_text)
        set_run_style(r, east_asia=FONT_CN_HEADING, latin=FONT_LATIN, size_pt=size_map[level], bold=True)

    def add_paragraph(self, block: Dict[str, Any]) -> None:
        text = str(block.get("text", "")).strip()
        if not text:
            return
        if _DIVIDER_RE.match(text):
            self.warnings.append(f"Skipped disallowed horizontal divider paragraph: {text!r}")
            return

        indent = block.get("indent", True)
        align_str = str(block.get("align", "justify")).lower()
        align_map = {
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }

        p = self.doc.add_paragraph()
        p.alignment = align_map.get(align_str, WD_ALIGN_PARAGRAPH.JUSTIFY)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        if indent and align_str in ("justify", "left"):
            set_first_line_indent_chars(p, chars=2.0, font_size_pt=12.0)
        else:
            clear_paragraph_indent(p)

        add_formatted_text(
            p, text, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=12.0, warnings=self.warnings
        )

    def add_list(self, block: Dict[str, Any]) -> None:
        items = block.get("items", [])
        ordered = bool(block.get("ordered", False))
        marker_style = str(block.get("style", "paren"))  # "paren" -> (1), "arabic" -> 1.

        for idx, item in enumerate(items, start=1):
            text = str(item).strip()
            if not text or _DIVIDER_RE.match(text):
                continue
            if ordered:
                marker = f"{idx}. " if marker_style == "arabic" else f"({idx}) "
            else:
                marker = "• "

            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p.paragraph_format.line_spacing = 1.2
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            # Align marker cleanly with the 2-char paragraph indent (0.85 cm), hanging text neatly
            p.paragraph_format.left_indent = Cm(1.40 if ordered else 1.25)
            p.paragraph_format.first_line_indent = Cm(-0.55 if ordered else -0.40)

            r_m = p.add_run(marker)
            set_run_style(r_m, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=12.0, bold=False)
            add_formatted_text(
                p, text, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=12.0, warnings=self.warnings, context="list"
            )

    def add_table(self, block: Dict[str, Any]) -> None:
        headers: List[str] = [str(h) for h in block.get("headers", [])]
        rows: List[List[Any]] = block.get("rows", [])
        if not headers:
            return
        num_cols = len(headers)

        # Table caption above table, centered, 五号 (10.5 pt), keep_with_next
        caption_raw = str(block.get("caption", "")).strip()
        if caption_raw:
            self.table_count += 1
            if re.match(r"^表\s*\d+", caption_raw):
                cap_text = caption_raw
            else:
                cap_text = f"表 {self.table_count}  {caption_raw}"
            p_cap = self.doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            clear_paragraph_indent(p_cap)
            p_cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p_cap.paragraph_format.line_spacing = 1.2
            p_cap.paragraph_format.space_before = Pt(6)
            p_cap.paragraph_format.space_after = Pt(3)
            p_cap.paragraph_format.keep_with_next = True
            r_cap = p_cap.add_run(_sanitize_text(cap_text, self.warnings, "table.caption"))
            set_run_style(r_cap, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=10.5, bold=False)

        # Compute column widths summing to PRINTABLE_WIDTH_CM
        col_widths_raw = block.get("col_widths")
        if col_widths_raw and len(col_widths_raw) == num_cols:
            total_raw = float(sum(col_widths_raw))
            col_widths_cm = [round(PRINTABLE_WIDTH_CM * float(w) / total_raw, 2) for w in col_widths_raw]
            col_widths_cm[-1] = round(PRINTABLE_WIDTH_CM - sum(col_widths_cm[:-1]), 2)
        else:
            col_widths_cm = _infer_col_widths(headers, rows, PRINTABLE_WIDTH_CM)

        alignments_raw = block.get("alignments")
        align_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }
        if alignments_raw and len(alignments_raw) == num_cols:
            col_aligns = [align_map.get(str(a).lower(), WD_ALIGN_PARAGRAPH.CENTER) for a in alignments_raw]
        else:
            col_aligns = _infer_col_alignments(headers, rows)

        tbl = self.doc.add_table(rows=1 + len(rows), cols=num_cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_three_line_borders(tbl)

        # Header row: light gray fill, bold black, centered, bottom thin rule (0.75 pt = sz 6), repeat across pages
        hdr_row = tbl.rows[0]
        set_row_tbl_header(hdr_row)
        set_row_cant_split(hdr_row)
        for c_idx, h_text in enumerate(headers):
            cell = hdr_row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, HEX_TABLE_HEADER_BG)
            set_cell_margins(cell, top_pt=5.0, bottom_pt=5.0, left_pt=5.5, right_pt=5.5)
            set_cell_borders(
                cell,
                top=("single", 12, HEX_BLACK),
                bottom=("single", 6, HEX_BLACK),
                left=("none", 0, "auto"),
                right=("none", 0, "auto"),
            )
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            clear_paragraph_indent(p)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_formatted_text(
                p, h_text.strip(), east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=10.5, base_bold=True,
                warnings=self.warnings, context="table.header"
            )

        # Body rows: pure white fill, no inner borders; bottom row has 1.5 pt bottom rule (sz 12)
        for r_idx, row_vals in enumerate(rows):
            row = tbl.rows[r_idx + 1]
            set_row_cant_split(row)
            is_last = r_idx == len(rows) - 1
            for c_idx in range(num_cols):
                val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
                cell = row.cells[c_idx]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                set_cell_shading(cell, HEX_WHITE)
                set_cell_margins(cell, top_pt=4.5, bottom_pt=4.5, left_pt=5.5, right_pt=5.5)
                bottom_bdr = ("single", 12, HEX_BLACK) if is_last else ("none", 0, "auto")
                set_cell_borders(
                    cell,
                    top=("none", 0, "auto"),
                    bottom=bottom_bdr,
                    left=("none", 0, "auto"),
                    right=("none", 0, "auto"),
                )
                p = cell.paragraphs[0]
                p.alignment = col_aligns[c_idx]
                clear_paragraph_indent(p)
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                add_formatted_text(
                    p, val.strip(), east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=10.5, base_bold=False,
                    warnings=self.warnings, context="table.cell"
                )

        set_table_fixed_width(tbl, col_widths_cm)

        # Optional note or clean post-table spacing
        note = str(block.get("note", "")).strip()
        if note:
            p_note = self.doc.add_paragraph()
            p_note.alignment = WD_ALIGN_PARAGRAPH.LEFT
            clear_paragraph_indent(p_note)
            p_note.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p_note.paragraph_format.line_spacing = 1.15
            p_note.paragraph_format.space_before = Pt(3)
            p_note.paragraph_format.space_after = Pt(6)
            add_formatted_text(
                p_note, note, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=9.0, warnings=self.warnings
            )
        else:
            # Small spacing paragraph to separate table cleanly from following block
            p_sp = self.doc.add_paragraph()
            clear_paragraph_indent(p_sp)
            p_sp.paragraph_format.space_before = Pt(0)
            p_sp.paragraph_format.space_after = Pt(0)
            p_sp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            p_sp.paragraph_format.line_spacing = Pt(6)

    def add_figure(self, block: Dict[str, Any]) -> None:
        img_raw = str(block.get("path", "")).strip()
        if not img_raw:
            return
        img_path = Path(img_raw)
        if not img_path.is_absolute():
            img_path = (self.base_dir / img_path).resolve()
        if not img_path.is_file():
            raise FileNotFoundError(f"Figure image not found: {img_path}")

        width_cm = min(float(block.get("width_cm", 12.5)), PRINTABLE_WIDTH_CM)

        p_img = self.doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_paragraph_indent(p_img)
        p_img.paragraph_format.space_before = Pt(6)
        p_img.paragraph_format.space_after = Pt(3)
        p_img.paragraph_format.keep_with_next = True
        r_img = p_img.add_run()
        r_img.add_picture(str(img_path), width=Cm(width_cm))

        caption_raw = str(block.get("caption", "")).strip()
        if caption_raw:
            self.figure_count += 1
            if re.match(r"^图\s*\d+", caption_raw):
                cap_text = caption_raw
            else:
                cap_text = f"图 {self.figure_count}  {caption_raw}"
            p_cap = self.doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            clear_paragraph_indent(p_cap)
            p_cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            p_cap.paragraph_format.line_spacing = 1.2
            p_cap.paragraph_format.space_before = Pt(2)
            p_cap.paragraph_format.space_after = Pt(6)
            r_cap = p_cap.add_run(_sanitize_text(cap_text, self.warnings, "figure.caption"))
            set_run_style(r_cap, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=10.5, bold=False)

    def add_equation(self, block: Dict[str, Any]) -> None:
        latex = str(block.get("latex", "")).strip()
        if not latex:
            return
        self.equation_count += 1
        custom_num = block.get("number")
        eq_label = str(custom_num).strip() if custom_num is not None and str(custom_num).strip() else f"({self.equation_count})"

        # Symmetric 3-column borderless invisible table guarantees exact horizontal centering
        # of the equation and right-aligned vertical centering of "(1)" without wrapping issues.
        side_w = 1.80
        mid_w = round(PRINTABLE_WIDTH_CM - 2 * side_w, 2)  # 11.04 cm
        tbl = self.doc.add_table(rows=1, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders_none(tbl)

        row = tbl.rows[0]
        set_row_cant_split(row)
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top_pt=4.0, bottom_pt=4.0, left_pt=0.0, right_pt=0.0)

        # Left empty spacer
        p_left = row.cells[0].paragraphs[0]
        clear_paragraph_indent(p_left)
        p_left.paragraph_format.space_before = Pt(0)
        p_left.paragraph_format.space_after = Pt(0)

        # Center equation cell (native Word OMML preferred, matplotlib PNG fallback)
        p_mid = row.cells[1].paragraphs[0]
        p_mid.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_paragraph_indent(p_mid)
        p_mid.paragraph_format.space_before = Pt(2)
        p_mid.paragraph_format.space_after = Pt(2)

        omml = latex_to_omml(latex, display="block")
        if omml is not None:
            p_mid._p.append(omml)
        else:
            png_path = self._render_latex_fallback_png(latex)
            if png_path is not None:
                p_mid.add_run().add_picture(str(png_path))
            else:
                r_fb = p_mid.add_run(latex)
                set_run_style(r_fb, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=12.0, italic=True)

        # Right equation number cell
        p_right = row.cells[2].paragraphs[0]
        p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        clear_paragraph_indent(p_right)
        p_right.paragraph_format.space_before = Pt(0)
        p_right.paragraph_format.space_after = Pt(0)
        r_num = p_right.add_run(eq_label)
        set_run_style(r_num, east_asia=FONT_CN_BODY, latin=FONT_LATIN, size_pt=12.0, bold=False)

        set_table_fixed_width(tbl, [side_w, mid_w, side_w])

        # Small breathing gap below equation table
        p_sp = self.doc.add_paragraph()
        clear_paragraph_indent(p_sp)
        p_sp.paragraph_format.space_before = Pt(0)
        p_sp.paragraph_format.space_after = Pt(0)
        p_sp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p_sp.paragraph_format.line_spacing = Pt(4)

    def _render_latex_fallback_png(self, latex: str) -> Optional[Path]:
        try:
            import matplotlib
            matplotlib.use("Agg")
            import matplotlib.pyplot as plt

            fig = plt.figure(figsize=(0.01, 0.01), dpi=300)
            fig.patch.set_alpha(0.0)
            txt = fig.text(0, 0, f"${latex}$", fontsize=12, color="black", usetex=False)
            tmp = Path(tempfile.mkstemp(suffix=".png")[1])
            fig.savefig(tmp, dpi=300, bbox_inches="tight", pad_inches=0.04, transparent=True)
            plt.close(fig)
            self._tmp_files.append(tmp)
            return tmp
        except Exception:
            return None

    def cleanup(self) -> None:
        for p in self._tmp_files:
            try:
                p.unlink(missing_ok=True)
            except Exception:
                pass


def _visual_len(s: str) -> float:
    total = 0.0
    for ch in s:
        total += 1.8 if ord(ch) > 127 else 1.0
    return total


def _infer_col_widths(headers: List[str], rows: List[List[Any]], total_cm: float) -> List[float]:
    num_cols = len(headers)
    weights: List[float] = []
    for c in range(num_cols):
        lens = [_visual_len(headers[c])]
        for r in rows:
            if c < len(r):
                lens.append(_visual_len(str(r[c])))
        # Cap outliers so one long cell doesn't crush other columns
        w = max(4.0, min(32.0, max(lens)))
        weights.append(w)
    s = sum(weights)
    widths = [round(total_cm * w / s, 2) for w in weights]
    widths[-1] = round(total_cm - sum(widths[:-1]), 2)
    return widths


def _infer_col_alignments(headers: List[str], rows: List[List[Any]]) -> List[WD_ALIGN_PARAGRAPH]:
    aligns: List[WD_ALIGN_PARAGRAPH] = []
    for c in range(len(headers)):
        vals = [str(r[c]).strip() for r in rows if c < len(r) and str(r[c]).strip()]
        max_vlen = max((_visual_len(v) for v in vals), default=0.0)
        # Short values / numbers centered; longer explanatory prose left-aligned
        if max_vlen >= 22.0:
            aligns.append(WD_ALIGN_PARAGRAPH.LEFT)
        else:
            aligns.append(WD_ALIGN_PARAGRAPH.CENTER)
    return aligns


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------

def build_report(spec: Dict[str, Any], out_path: Path, base_dir: Path) -> List[str]:
    doc = Document()
    configure_styles(doc)
    enable_auto_update_fields(doc)

    cover = spec.get("cover", {}) or {}
    meta = spec.get("meta", {}) or {}
    include_toc = spec.get("include_toc", True)
    toc_title = str(spec.get("toc_title", "目  录"))

    builder = ReportBuilder(doc, base_dir=base_dir)
    try:
        # Section 1: Cover page
        build_cover_page(doc, cover, builder.warnings)

        # Section 2: TOC (enabled by default)
        if include_toc:
            build_toc_section(doc, toc_title=toc_title)

        # Section 3: Body
        header_text = str(meta.get("header_text") or cover.get("title") or "").strip()
        footer_left = str(meta.get("footer_left") or "").strip()
        build_body_section(doc, header_text=header_text, footer_left=footer_left)

        # Body blocks
        for block in spec.get("blocks", []):
            btype = str(block.get("type", "")).lower().strip()
            if btype == "heading":
                builder.add_heading(block)
            elif btype == "paragraph":
                builder.add_paragraph(block)
            elif btype == "list":
                builder.add_list(block)
            elif btype == "table":
                builder.add_table(block)
            elif btype == "figure":
                builder.add_figure(block)
            elif btype == "equation":
                builder.add_equation(block)
            elif btype == "page_break":
                doc.add_page_break()
            else:
                builder.warnings.append(f"Ignored unknown block type: {btype!r}")

        out_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(out_path))
        return builder.warnings
    finally:
        builder.cleanup()


def main() -> int:
    parser = argparse.ArgumentParser(description="Build a standardized formal Chinese report (.docx) from a JSON spec.")
    parser.add_argument("--spec", required=True, help="Path to JSON report specification file.")
    parser.add_argument("--out", required=True, help="Output .docx file path.")
    args = parser.parse_args()

    spec_path = Path(args.spec).resolve()
    out_path = Path(args.out).resolve()
    with spec_path.open("r", encoding="utf-8") as f:
        spec = json.load(f)

    warnings = build_report(spec, out_path, base_dir=spec_path.parent)
    print(f"OK: Generated DOCX -> {out_path}")
    for w in warnings:
        print(f"WARN: {w}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
