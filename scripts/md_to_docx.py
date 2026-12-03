"""Convert Markdown to a Word document with UrFU / GOST 7.32-2017 layout.

Body: Times New Roman 14, regular, black, justified, first line 1.25 cm,
spacing before/after 0, line spacing 1.5 (Word: «1,5 строки»).
Heading 1: Times New Roman 14 bold, uppercase, centered, no first-line indent.
Each heading 1 after the first body block starts a new page.
Heading 2: Times New Roman 14 bold, first line 1.25 cm, left.
Headings 3-6: Times New Roman 14 italic, first line 1.25 cm, left.
No heading ends with a period. Hyphenation is off.
Margins: top 2 cm, bottom 2 cm, left 3 cm, right 1.5 cm. A4.
Page number: Arabic, centered in the footer, no period, from the first page.
The red line lives on body paragraphs and headings 2-6, not on Normal or the
document defaults, so a table inserted later keeps indent 0.
Tables: Times New Roman 12, single spacing, no indents. Header row centered.
The first column of the body is left. A table is exactly as wide as the text.
Caption before a table, left, no indent, 14 pt, single spacing:
«Таблица N – Название»
Caption under a figure, centered, no indent, 12 pt, single spacing:
«Рисунок N – Название»
The dash in both captions is U+2013. Neither number is followed by a period.
A hyphen with a space before the next word becomes an en dash (U+2013), the
same sign Word inserts for " - ". A hyphen inside a word stays a hyphen.
An em dash (U+2014, U+2015) also becomes U+2013.
Multiplication dots (U+00B7, U+22C5, U+2219) and U+00D7 become "*".
The caption sits against its object. No blank line is inserted around it.
Lists: first line 1.25 cm. Marker is U+2013 or «1)».
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.image.image import Image as DocxImage
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Emu, Mm, Pt, RGBColor, Twips
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph
except ImportError:
    sys.stderr.write("Нужен пакет python-docx. Установите его: pip install python-docx\n")
    raise SystemExit(1)


FONT_NAME = "Times New Roman"
EN_DASH = "\u2013"
FIRST_LINE_TWIPS = str(int(Cm(1.25).twips))
TYPO_TABLE = str.maketrans({
    "\u2014": EN_DASH,
    "\u2015": EN_DASH,
    "\u00B7": "*",
    "\u22C5": "*",
    "\u2219": "*",
    "\u00D7": "*",
    "\u2715": "*",
})
# A hyphen that is not inside a word: Word turns " - " into an en dash.
STANDALONE_HYPHEN_RE = re.compile(r"(?<!\w)-+(?!\w)")
BODY_LINE = "360"
SINGLE_LINE = "240"
MARGIN_TOP_CM = 2
MARGIN_BOTTOM_CM = 2
MARGIN_LEFT_CM = 3
MARGIN_RIGHT_CM = 1.5

DASH = r"[\u2013\u2014-]"
TABLE_CAPTION_RE = re.compile(
    rf"^Таблица(?:"
    rf"\s*(?:№\s*)?\d+\s*[.:]\s*(?:{DASH}\s*)?(.*)"
    rf"|\s*(?:№\s*)?\d+\s*{DASH}\s*(.*)"
    rf"|\s*(?:№\s*)?\d+\s*"
    rf"|\s*[.:]\s*(?:{DASH}\s*)?(.*)"
    rf"|\s*{DASH}\s*(.*)"
    rf"|\s*"
    rf")$",
    re.IGNORECASE | re.DOTALL,
)
FIGURE_CAPTION_RE = re.compile(
    rf"^Рис(?:унок)?(?:"
    rf"\.\s*(?:№\s*)?(?:\d+\s*)?(?:{DASH}|[.:])\s*(.*)"
    rf"|\.\s*(?:№\s*)?(?:\d+\s*)?(.*)"
    rf"|\s+(?:№\s*)?\d+\s*(?:(?:{DASH}|[.:])\s*)?(.*)"
    rf"|\s*{DASH}\s*(.*)"
    rf"|\s*:\s*(.*)"
    rf")$",
    re.IGNORECASE | re.DOTALL,
)
TABLE_OUT_RE = re.compile(rf"^Таблица (\d+)(?: {EN_DASH} .+)?$")
FIGURE_OUT_RE = re.compile(rf"^Рисунок (\d+)(?: {EN_DASH} .+)?$")
HEADING_RE = re.compile(r"^(#{1,6})[ \t]+(.+?)[ \t]*#*[ \t]*$")
LIST_RE = re.compile(r"^([ \t]*)([-*+]|\d{1,9}[.)])[ \t]+(.*)$")
FENCE_RE = re.compile(r"^( {0,3})(`{3,}|~{3,})(.*)$")
HR_RE = re.compile(r"^(?:(?:-\s*){3,}|(?:\*\s*){3,}|(?:_\s*){3,})$")
DEF_RE = re.compile(r"^[ ]{0,3}\[([^\]]+)\]:[ \t]+(\S+)(?:[ \t]+(?:\"[^\"]*\"|'[^']*'|\([^)]*\)))?\s*$")
ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}
ENTITIES = {
    "amp": "&",
    "lt": "<",
    "gt": ">",
    "quot": '"',
    "apos": "'",
    "nbsp": "\u00a0",
    "mdash": "\u2014",
    "ndash": "\u2013",
    "middot": "\u00B7",
    "times": "\u00D7",
}
DEMOTED_IMAGE = (
    "Рисунок внутри списка или ячейки таблицы оставлен как текст. "
    "Чтобы получить подпись «Рисунок N – Название», поставьте рисунок отдельным абзацем: ![Название](файл.png)."
)


class ConversionError(Exception):
    pass


class VerifyError(ConversionError):
    pass


@dataclass
class Segment:
    kind: str
    text: str = ""
    bold: bool = False
    italic: bool = False
    strike: bool = False
    vertical: str | None = None
    alt: str = ""
    url: str = ""
    title: str = ""


@dataclass
class HeadingBlock:
    level: int
    segments: list[Segment]

    @property
    def plain(self) -> str:
        return plain_segments(self.segments)


@dataclass
class ParagraphBlock:
    segments: list[Segment]

    @property
    def plain(self) -> str:
        return plain_segments(self.segments)


@dataclass
class TableBlock:
    rows: list[list[list[Segment]]]
    aligns: list[str]
    title: str = ""
    has_caption: bool = False


@dataclass
class FigureBlock:
    url: str
    title: str


@dataclass
class CodeBlock:
    lines: list[str]


@dataclass
class ListItem:
    level: int
    ordered: bool
    suffix: str
    segments: list[Segment]


@dataclass
class ListBlock:
    items: list[ListItem] = field(default_factory=list)


@dataclass
class Result:
    warnings: list[str]
    tables: int
    figures: int
    output: Path


def configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8")
        except Exception:
            pass


def local_name(attr: str) -> str:
    return attr.split("}")[-1]


def set_toggle(rPr, tag: str, enabled: bool) -> None:
    element = rPr.find(qn(f"w:{tag}"))
    if element is None:
        element = OxmlElement(f"w:{tag}")
        rPr.append(element)
    element.set(qn("w:val"), "true" if enabled else "false")


def polish_rpr(rPr, size_pt: float, *, bold: bool, italic: bool, strike: bool = False, vertical: str | None = None) -> None:
    r_fonts = rPr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        rPr.insert(0, r_fonts)
    for attr in list(r_fonts.attrib):
        if "theme" in local_name(attr).lower():
            del r_fonts.attrib[attr]
    for name in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{name}"), FONT_NAME)

    set_toggle(rPr, "b", bold)
    set_toggle(rPr, "bCs", bold)
    set_toggle(rPr, "i", italic)
    set_toggle(rPr, "iCs", italic)
    set_toggle(rPr, "strike", strike)

    color = rPr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rPr.append(color)
    for attr in list(color.attrib):
        if local_name(attr) != "val":
            del color.attrib[attr]
    color.set(qn("w:val"), "000000")

    half = str(int(round(size_pt * 2)))
    for tag in ("sz", "szCs"):
        element = rPr.find(qn(f"w:{tag}"))
        if element is None:
            element = OxmlElement(f"w:{tag}")
            rPr.append(element)
        element.set(qn("w:val"), half)

    underline = rPr.find(qn("w:u"))
    if underline is None:
        underline = OxmlElement("w:u")
        rPr.append(underline)
    for attr in list(underline.attrib):
        if local_name(attr) != "val":
            del underline.attrib[attr]
    underline.set(qn("w:val"), "none")

    vert = rPr.find(qn("w:vertAlign"))
    if vertical == "sup":
        if vert is None:
            vert = OxmlElement("w:vertAlign")
            rPr.append(vert)
        vert.set(qn("w:val"), "superscript")
    elif vertical == "sub":
        if vert is None:
            vert = OxmlElement("w:vertAlign")
            rPr.append(vert)
        vert.set(qn("w:val"), "subscript")
    elif vert is not None:
        rPr.remove(vert)

    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "ru-RU")
    lang.set(qn("w:eastAsia"), "ru-RU")


def force_spacing(pPr, line_twips: str) -> None:
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), line_twips)
    spacing.set(qn("w:lineRule"), "auto")


def apply_paragraph_format(paragraph, *, align, line_twips: str, first_indent, left_indent=Cm(0), right_indent=Cm(0)) -> None:
    paragraph_format = paragraph.paragraph_format
    paragraph_format.alignment = align
    paragraph_format.space_before = Pt(0)
    paragraph_format.space_after = Pt(0)
    paragraph_format.left_indent = left_indent
    paragraph_format.right_indent = right_indent
    paragraph_format.first_line_indent = first_indent
    if line_twips == BODY_LINE:
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    else:
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    force_spacing(paragraph._p.get_or_add_pPr(), line_twips)


def set_paragraph_mark(paragraph, size_pt: float, *, bold: bool = False) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    polish_rpr(rPr, size_pt, bold=bold, italic=False)


def style_run(run, size_pt: float, *, bold: bool, italic: bool, strike: bool = False, vertical: str | None = None) -> None:
    polish_rpr(run._element.get_or_add_rPr(), size_pt, bold=bold, italic=italic, strike=strike, vertical=vertical)


def configure_style_font(style, size_pt: float, *, bold: bool, italic: bool) -> None:
    font = style.font
    font.name = FONT_NAME
    font.size = Pt(size_pt)
    font.bold = bold
    font.italic = italic
    font.color.rgb = RGBColor(0, 0, 0)
    font.underline = False
    font.all_caps = False
    polish_rpr(style.element.get_or_add_rPr(), size_pt, bold=bold, italic=italic)


def configure_style_paragraph(style, *, align, line_twips: str, first_indent, left_indent=Cm(0)) -> None:
    paragraph_format = style.paragraph_format
    paragraph_format.alignment = align
    paragraph_format.space_before = Pt(0)
    paragraph_format.space_after = Pt(0)
    paragraph_format.left_indent = left_indent
    paragraph_format.right_indent = Cm(0)
    paragraph_format.first_line_indent = first_indent
    if line_twips == BODY_LINE:
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    else:
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pPr = style.element.find(qn("w:pPr"))
    force_spacing(pPr, line_twips)
    contextual = pPr.find(qn("w:contextualSpacing"))
    if contextual is not None:
        pPr.remove(contextual)


def find_style(document, name: str):
    try:
        return document.styles[name]
    except KeyError:
        return None


def configure_document(document) -> dict:
    normal = document.styles["Normal"]
    configure_style_font(normal, 14, bold=False, italic=False)
    configure_style_paragraph(
        normal,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        line_twips=BODY_LINE,
        first_indent=Cm(0),
    )
    normal_ind = normal.element.find(qn("w:pPr")).find(qn("w:ind"))
    if normal_ind is not None:
        normal_ind.getparent().remove(normal_ind)

    defaults = document.styles.element.find(qn("w:docDefaults"))
    polish_rpr(defaults.find(qn("w:rPrDefault")).find(qn("w:rPr")), 14, bold=False, italic=False)
    default_pPr = defaults.find(qn("w:pPrDefault")).find(qn("w:pPr"))
    force_spacing(default_pPr, BODY_LINE)
    default_ind = default_pPr.find(qn("w:ind"))
    if default_ind is not None:
        default_pPr.remove(default_ind)
    jc = default_pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        default_pPr.append(jc)
    jc.set(qn("w:val"), "both")

    styles = {"Normal": normal}
    for level in range(1, 7):
        heading = document.styles[f"Heading {level}"]
        bold = level <= 2
        italic = level >= 3
        configure_style_font(heading, 14, bold=bold, italic=italic)
        configure_style_paragraph(
            heading,
            align=WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT,
            line_twips=BODY_LINE,
            first_indent=Cm(0) if level == 1 else Cm(1.25),
        )
        heading.paragraph_format.keep_with_next = True
        styles[f"Heading {level}"] = heading
        char_style = find_style(document, f"Heading {level} Char")
        if char_style is not None:
            configure_style_font(char_style, 14, bold=bold, italic=italic)

    specs = {
        "TableCaption": (WD_ALIGN_PARAGRAPH.LEFT, SINGLE_LINE, 14, False),
        "FigureCaption": (WD_ALIGN_PARAGRAPH.CENTER, SINGLE_LINE, 12, False),
        "FigurePicture": (WD_ALIGN_PARAGRAPH.CENTER, SINGLE_LINE, 14, False),
        "SourceCode": (WD_ALIGN_PARAGRAPH.LEFT, SINGLE_LINE, 12, False),
        "ListItem": (WD_ALIGN_PARAGRAPH.JUSTIFY, BODY_LINE, 14, False),
        "TableCell": (WD_ALIGN_PARAGRAPH.LEFT, SINGLE_LINE, 12, False),
    }
    for name, (align, line_twips, size, bold) in specs.items():
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = normal
        configure_style_font(style, size, bold=bold, italic=False)
        configure_style_paragraph(style, align=align, line_twips=line_twips, first_indent=Cm(0))
        styles[name] = style
    return styles


def set_white_background(document) -> None:
    background = document.element.find(qn("w:background"))
    if background is None:
        background = OxmlElement("w:background")
        document.element.insert(0, background)
    background.set(qn("w:color"), "FFFFFF")
    settings = document.settings.element
    if settings.find(qn("w:displayBackgroundShape")) is None:
        settings.append(OxmlElement("w:displayBackgroundShape"))


def disable_hyphenation(document) -> None:
    settings = document.settings.element
    hyphen = settings.find(qn("w:autoHyphenation"))
    if hyphen is None:
        hyphen = OxmlElement("w:autoHyphenation")
        settings.append(hyphen)
    hyphen.set(qn("w:val"), "false")


def suppress_hyphens(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    element = pPr.find(qn("w:suppressAutoHyphens"))
    if element is None:
        element = OxmlElement("w:suppressAutoHyphens")
        pPr.append(element)
    element.set(qn("w:val"), "true")


def add_page_number(section) -> None:
    section.different_first_page_header_footer = False
    section.footer.is_linked_to_previous = False
    paragraph = section.footer.paragraphs[0]
    apply_paragraph_format(paragraph, align=WD_ALIGN_PARAGRAPH.CENTER, line_twips=SINGLE_LINE, first_indent=Cm(0))
    set_paragraph_mark(paragraph, 14)
    run = paragraph.add_run()
    style_run(run, 14, bold=False, italic=False)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(end)


def configure_section(document) -> tuple:
    section = document.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(MARGIN_TOP_CM)
    section.bottom_margin = Cm(MARGIN_BOTTOM_CM)
    section.left_margin = Cm(MARGIN_LEFT_CM)
    section.right_margin = Cm(MARGIN_RIGHT_CM)
    disable_hyphenation(document)
    add_page_number(section)
    content_width = section.page_width - section.left_margin - section.right_margin
    max_height = section.page_height - section.top_margin - section.bottom_margin - Cm(3)
    return content_width, max_height


def clear_body(document) -> None:
    body = document.element.body
    for child in list(body):
        if child.tag == qn("w:p"):
            body.remove(child)


def plain_segments(segments: list[Segment]) -> str:
    parts: list[str] = []
    for segment in segments:
        if segment.kind == "text":
            parts.append(segment.text)
        elif segment.kind == "break":
            parts.append(" ")
    return re.sub(r"\s+", " ", "".join(parts)).strip()


def captured_title(match: re.Match) -> str:
    parts = [group for group in match.groups() if group is not None]
    if not parts:
        return ""
    return re.sub(r"\s+", " ", parts[-1]).strip()


def extract_table_title(plain: str) -> str | None:
    match = TABLE_CAPTION_RE.fullmatch(plain.strip())
    if not match:
        return None
    return captured_title(match)


def extract_figure_title(plain: str) -> str | None:
    match = FIGURE_CAPTION_RE.fullmatch(plain.strip())
    if not match:
        return None
    return captured_title(match)


def title_from_alt(alt: str) -> str:
    plain = plain_segments(parse_inline(alt))
    if not plain:
        return ""
    extracted = extract_figure_title(plain)
    if extracted is None:
        return plain
    return extracted


def normalize_typography(text: str) -> str:
    text = text.translate(TYPO_TABLE)
    return STANDALONE_HYPHEN_RE.sub(EN_DASH, text)


def caption_title(title: str) -> str:
    title = re.sub(r"\s+", " ", title).strip()
    if title.endswith("."):
        title = title[:-1].rstrip()
    if not title:
        return ""
    return title[:1].upper() + title[1:]


def format_table_caption(number: int, title: str) -> str:
    title = caption_title(title)
    if title:
        return f"Таблица {number} {EN_DASH} {title}"
    return f"Таблица {number}"


def format_figure_caption(number: int, title: str) -> str:
    title = caption_title(title)
    if title:
        return f"Рисунок {number} {EN_DASH} {title}"
    return f"Рисунок {number}"


def heading_segments(segments: list[Segment], *, upper: bool) -> list[Segment]:
    prepared = [Segment(**{**segment.__dict__}) for segment in segments]
    for segment in reversed(prepared):
        if segment.kind == "text" and segment.text.strip():
            text = segment.text.rstrip()
            if text.endswith("."):
                text = text[:-1].rstrip()
            segment.text = text
            break
    if upper:
        for segment in prepared:
            if segment.kind == "text":
                segment.text = segment.text.upper()
    return prepared


def can_open(text: str, index: int, char: str, length: int) -> bool:
    before = text[index - 1] if index > 0 else ""
    after_index = index + length
    after = text[after_index] if after_index < len(text) else ""
    if after == "" or after.isspace():
        return False
    if char == "_" and before.isalnum():
        return False
    if char != "_" and before.isalnum() and after.isalnum():
        return False
    return True


def can_close(text: str, index: int, char: str, length: int) -> bool:
    before = text[index - 1] if index > 0 else ""
    after_index = index + length
    after = text[after_index] if after_index < len(text) else ""
    if before == "" or before.isspace():
        return False
    if char == "_" and after.isalnum():
        return False
    if char != "_" and before.isalnum() and after.isalnum():
        return False
    return True


def find_closer(text: str, start: int, char: str, length: int) -> int | None:
    index = start
    limit = len(text)
    while index < limit:
        if text[index] == "\\" and index + 1 < limit:
            index += 2
            continue
        if text[index] == "`":
            end = text.find("`", index + 1)
            index = index + 1 if end == -1 else end + 1
            continue
        if text[index] == char:
            run = 1
            while index + run < limit and text[index + run] == char:
                run += 1
            if run == length and can_close(text, index, char, length):
                return index
            index += run
            continue
        index += 1
    return None


def find_closing(text: str, index: int, open_ch: str, close_ch: str) -> int | None:
    depth = 0
    cursor = index
    while cursor < len(text):
        if text[cursor] == "\\" and cursor + 1 < len(text):
            cursor += 2
            continue
        if text[cursor] == open_ch:
            depth += 1
        elif text[cursor] == close_ch:
            depth -= 1
            if depth == 0:
                return cursor
        cursor += 1
    return None


def read_bracket(text: str, index: int) -> tuple[str, int] | None:
    if index >= len(text) or text[index] != "[":
        return None
    end = find_closing(text, index, "[", "]")
    if end is None:
        return None
    return text[index + 1 : end], end


def parse_destination(inside: str) -> tuple[str, str]:
    inside = inside.strip()
    if not inside:
        return "", ""
    if inside[0] == "<":
        end = inside.find(">")
        if end != -1:
            url = inside[1:end]
            rest = inside[end + 1 :].strip()
            title = ""
            if len(rest) >= 2 and rest[0] in "\"'" and rest[-1] == rest[0]:
                title = rest[1:-1]
            return url, title
    parts = inside.split(None, 1)
    url = parts[0]
    title = ""
    if len(parts) == 2:
        rest = parts[1].strip()
        if len(rest) >= 2 and rest[0] in "\"'" and rest[-1] == rest[0]:
            title = rest[1:-1]
    return url, title


def clean_url(url: str) -> str:
    url = unquote(url.strip())
    if url.startswith("<") and url.endswith(">") and len(url) >= 2:
        url = url[1:-1].strip()
    return url


def read_target(text: str, bracket_end: int, link_defs: dict[str, str], label: str) -> tuple[str | None, str | None, int | None]:
    if bracket_end + 1 < len(text) and text[bracket_end + 1] == "(":
        close = find_closing(text, bracket_end + 1, "(", ")")
        if close is None:
            return None, None, None
        url, title = parse_destination(text[bracket_end + 2 : close])
        return url, title, close + 1
    if bracket_end + 1 < len(text) and text[bracket_end + 1] == "[":
        ref = read_bracket(text, bracket_end + 1)
        if ref is None:
            return None, None, None
        ref_text, ref_end = ref
        key = (ref_text or label).strip().lower()
        return link_defs.get(key, ""), "", ref_end + 1
    key = label.strip().lower()
    if key in link_defs:
        return link_defs[key], "", bracket_end + 1
    return None, None, None


def match_entity(text: str, index: int) -> tuple[str, int] | None:
    match = re.match(r"&(#x[0-9A-Fa-f]+|#\d+|[A-Za-z]+);", text[index:])
    if not match:
        return None
    token = match.group(1)
    try:
        if token.startswith("#x"):
            char = chr(int(token[2:], 16))
        elif token.startswith("#"):
            char = chr(int(token[1:]))
        else:
            char = ENTITIES.get(token)
            if char is None:
                return None
    except (ValueError, OverflowError):
        return None
    return char, index + match.end()


def match_html(text: str, index: int, bold: bool, italic: bool, strike: bool, link_defs: dict[str, str]):
    patterns = (
        (r"<br\s*/?>", "break"),
        (r"<sup>(.*?)</sup>", "sup"),
        (r"<sub>(.*?)</sub>", "sub"),
        (r"<(https?://[^>\s]+)>", "url"),
        (r"<([A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})>", "url"),
    )
    for pattern, kind in patterns:
        match = re.match(pattern, text[index:], flags=re.I | re.S)
        if not match:
            continue
        if kind == "break":
            return [Segment("break", bold=bold, italic=italic, strike=strike)], index + match.end()
        if kind == "url":
            return [Segment("text", text=match.group(1), bold=bold, italic=italic, strike=strike)], index + match.end()
        inner = parse_inline(match.group(1), bold=bold, italic=italic, strike=strike, link_defs=link_defs)
        for segment in inner:
            if segment.kind == "text":
                segment.vertical = kind
        return inner, index + match.end()
    return None


def match_emphasis(text: str, index: int, bold: bool, italic: bool, strike: bool, link_defs: dict[str, str]):
    char = text[index]
    length = 1
    while index + length < len(text) and text[index + length] == char and length < 3:
        length += 1
    if not can_open(text, index, char, length):
        return None
    closer = find_closer(text, index + length, char, length)
    if closer is None:
        return None
    next_bold, next_italic = bold, italic
    if length == 3:
        next_bold, next_italic = not bold, not italic
    elif length == 2:
        next_bold = not bold
    else:
        next_italic = not italic
    inner = parse_inline(
        text[index + length : closer],
        bold=next_bold,
        italic=next_italic,
        strike=strike,
        link_defs=link_defs,
    )
    return inner, closer + length


def match_strike(text: str, index: int, bold: bool, italic: bool, strike: bool, link_defs: dict[str, str]):
    if not text.startswith("~~", index) or not can_open(text, index, "~", 2):
        return None
    closer = find_closer(text, index + 2, "~", 2)
    if closer is None:
        return None
    inner = parse_inline(text[index + 2 : closer], bold=bold, italic=italic, strike=not strike, link_defs=link_defs)
    return inner, closer + 2


def match_image(text: str, index: int, link_defs: dict[str, str]):
    if not text.startswith("![", index):
        return None
    bracket = read_bracket(text, index + 1)
    if bracket is None:
        return None
    alt, end = bracket
    url, title, new_index = read_target(text, end, link_defs, alt)
    if new_index is None:
        return None
    return Segment("image", alt=alt, url=url or "", title=title or ""), new_index


def match_link(text: str, index: int, link_defs: dict[str, str], bold: bool, italic: bool, strike: bool):
    bracket = read_bracket(text, index)
    if bracket is None:
        return None
    label, end = bracket
    url, _title, new_index = read_target(text, end, link_defs, label)
    if new_index is None:
        return None
    inner = parse_inline(label, bold=bold, italic=italic, strike=strike, link_defs=link_defs)
    if not any(segment.kind == "text" and segment.text for segment in inner):
        shown = url or label
        inner = [Segment("text", text=shown, bold=bold, italic=italic, strike=strike)]
    return inner, new_index


def parse_inline(text: str, *, bold: bool = False, italic: bool = False, strike: bool = False, link_defs: dict[str, str] | None = None) -> list[Segment]:
    link_defs = link_defs or {}
    segments: list[Segment] = []
    index = 0
    limit = len(text)

    def add_text(value: str) -> None:
        if not value:
            return
        if (
            segments
            and segments[-1].kind == "text"
            and segments[-1].bold == bold
            and segments[-1].italic == italic
            and segments[-1].strike == strike
            and segments[-1].vertical is None
        ):
            segments[-1].text += value
            return
        segments.append(Segment("text", text=value, bold=bold, italic=italic, strike=strike))

    while index < limit:
        char = text[index]
        if char == "\\" and index + 1 < limit:
            add_text(text[index + 1])
            index += 2
            continue
        if char == "\n":
            segments.append(Segment("break", bold=bold, italic=italic, strike=strike))
            index += 1
            continue
        if char == "`":
            end = text.find("`", index + 1)
            if end != -1 and "\n" not in text[index + 1 : end]:
                segments.append(Segment("text", text=text[index + 1 : end]))
                index = end + 1
                continue
        if char == "<":
            matched = match_html(text, index, bold, italic, strike, link_defs)
            if matched is not None:
                segments.extend(matched[0])
                index = matched[1]
                continue
        if text.startswith("![", index):
            matched = match_image(text, index, link_defs)
            if matched is not None:
                segments.append(matched[0])
                index = matched[1]
                continue
        if char == "[":
            matched = match_link(text, index, link_defs, bold, italic, strike)
            if matched is not None:
                segments.extend(matched[0])
                index = matched[1]
                continue
        if text.startswith("~~", index):
            matched = match_strike(text, index, bold, italic, strike, link_defs)
            if matched is not None:
                segments.extend(matched[0])
                index = matched[1]
                continue
        if char in "*_":
            matched = match_emphasis(text, index, bold, italic, strike, link_defs)
            if matched is not None:
                segments.extend(matched[0])
                index = matched[1]
                continue
        if char == "&":
            entity = match_entity(text, index)
            if entity is not None:
                add_text(entity[0])
                index = entity[1]
                continue
        add_text(char)
        index += 1
    return segments


def is_visible(segments: list[Segment]) -> bool:
    for segment in segments:
        if segment.kind == "break":
            return True
        if segment.kind == "text" and segment.text.strip():
            return True
    return False


def demote_images(segments: list[Segment], warnings: list[str]) -> list[Segment]:
    output: list[Segment] = []
    changed = False
    for segment in segments:
        if segment.kind != "image":
            output.append(segment)
            continue
        changed = True
        label = segment.alt or segment.url
        if label:
            output.append(Segment("text", text=label))
    if changed and DEMOTED_IMAGE not in warnings:
        warnings.append(DEMOTED_IMAGE)
    return output


def explode(segments: list[Segment]) -> list:
    blocks = []
    buffer: list[Segment] = []

    def flush() -> None:
        nonlocal buffer
        if is_visible(buffer):
            blocks.append(ParagraphBlock(buffer))
        buffer = []

    for segment in segments:
        if segment.kind != "image":
            buffer.append(segment)
            continue
        flush()
        title = title_from_alt(segment.alt)
        if not title and segment.title:
            title = title_from_alt(segment.title)
        blocks.append(FigureBlock(clean_url(segment.url), title))
    flush()
    return blocks


def explode_heading(level: int, segments: list[Segment]) -> list:
    result = []
    used_heading = False
    for part in explode(segments):
        if isinstance(part, ParagraphBlock) and not used_heading:
            result.append(HeadingBlock(level, part.segments))
            used_heading = True
        else:
            result.append(part)
    return result


def join_paragraph_lines(lines: list[str]) -> str:
    chunks: list[str] = []
    for index, line in enumerate(lines):
        hard = False
        piece = line
        if line.endswith("\\") and not line.endswith("\\\\"):
            piece = line[:-1]
            hard = True
        elif line.endswith("  "):
            piece = line.rstrip(" ")
            hard = True
        chunks.append(piece)
        if index != len(lines) - 1:
            chunks.append("\n" if hard else " ")
    return "".join(chunks)


def is_hr(line: str) -> bool:
    return HR_RE.fullmatch(line.strip()) is not None


def is_heading(line: str) -> bool:
    return HEADING_RE.match(line) is not None


def is_fence(line: str) -> bool:
    return FENCE_RE.match(line) is not None


def is_list_item(line: str) -> bool:
    stripped = line.lstrip()
    if stripped.startswith("\\"):
        return False
    return LIST_RE.match(line) is not None


def is_quote(line: str) -> bool:
    return line.lstrip().startswith(">")


def split_row(line: str) -> list[str]:
    text = line.strip()
    if text.startswith("|"):
        text = text[1:]
    if text.endswith("|") and not text.endswith("\\|"):
        text = text[:-1]
    cells: list[str] = []
    buffer: list[str] = []
    index = 0
    while index < len(text):
        if text[index] == "\\" and index + 1 < len(text):
            buffer.append(text[index + 1])
            index += 2
            continue
        if text[index] == "|":
            cells.append("".join(buffer).strip())
            buffer = []
            index += 1
            continue
        buffer.append(text[index])
        index += 1
    cells.append("".join(buffer).strip())
    return cells


def is_delimiter(line: str) -> bool:
    if "-" not in line:
        return False
    cells = split_row(line)
    if not cells:
        return False
    return all(re.fullmatch(r":?-{3,}:?", cell.strip()) for cell in cells)


def parse_align(cell: str) -> str:
    text = cell.strip()
    left = text.startswith(":")
    right = text.endswith(":")
    if left and right:
        return "center"
    if right:
        return "right"
    return "left"


def is_table_start(lines: list[str], index: int) -> bool:
    if index + 1 >= len(lines) or "|" not in lines[index]:
        return False
    return is_delimiter(lines[index + 1])


def starts_block(lines: list[str], index: int) -> bool:
    line = lines[index]
    if not line.strip():
        return False
    return is_hr(line) or is_heading(line) or is_fence(line) or is_list_item(line) or is_quote(line) or is_table_start(lines, index)


def parse_table(lines: list[str], index: int, link_defs: dict[str, str], warnings: list[str]) -> tuple[TableBlock, int]:
    header = split_row(lines[index])
    delimiter = split_row(lines[index + 1])
    aligns = [parse_align(cell) for cell in delimiter]
    rows = [header]
    index += 2
    while index < len(lines):
        line = lines[index]
        if not line.strip() or "|" not in line:
            break
        if is_heading(line) or is_fence(line) or is_hr(line) or is_quote(line):
            break
        if is_list_item(line) and not line.lstrip().startswith("|"):
            break
        rows.append(split_row(line))
        index += 1
    width = max(max(len(row) for row in rows), len(aligns))
    while len(aligns) < width:
        aligns.append("left")
    parsed_rows: list[list[list[Segment]]] = []
    for row in rows:
        cells = row[:width] + [""] * (width - len(row))
        parsed_rows.append([demote_images(parse_inline(cell, link_defs=link_defs), warnings) for cell in cells])
    return TableBlock(parsed_rows, aligns[:width]), index


def assign_levels(raw_items: list[dict]) -> None:
    stack: list[int] = []
    for item in raw_items:
        indent = item["spaces"]
        while stack and indent < stack[-1]:
            stack.pop()
        if not stack or indent > stack[-1]:
            stack.append(indent)
        item["level"] = len(stack) - 1


def parse_list(lines: list[str], index: int, link_defs: dict[str, str], warnings: list[str]) -> tuple[ListBlock, int]:
    raw_items: list[dict] = []
    while index < len(lines):
        if not lines[index].strip():
            cursor = index + 1
            while cursor < len(lines) and not lines[cursor].strip():
                cursor += 1
            if cursor < len(lines) and is_list_item(lines[cursor]):
                index = cursor
                continue
            break
        match = LIST_RE.match(lines[index]) if is_list_item(lines[index]) else None
        if match:
            marker = match.group(2)
            raw_items.append(
                {
                    "spaces": len(match.group(1).expandtabs(4)),
                    "ordered": marker[0].isdigit(),
                    "suffix": ")" if marker.endswith(")") else ".",
                    "parts": [match.group(3)],
                }
            )
            index += 1
            continue
        if raw_items and (lines[index].startswith(" ") or lines[index].startswith("\t")):
            raw_items[-1]["parts"].append(lines[index].strip())
            index += 1
            continue
        break
    assign_levels(raw_items)
    items = []
    for raw in raw_items:
        segments = demote_images(parse_inline(join_paragraph_lines(raw["parts"]), link_defs=link_defs), warnings)
        items.append(ListItem(raw["level"], raw["ordered"], raw["suffix"], segments))
    return ListBlock(items), index


def parse_fence(lines: list[str], index: int, warnings: list[str]) -> tuple[CodeBlock, int]:
    match = FENCE_RE.match(lines[index])
    char = match.group(2)[0]
    length = len(match.group(2))
    index += 1
    content: list[str] = []
    while index < len(lines):
        closer = FENCE_RE.match(lines[index])
        if closer and closer.group(2)[0] == char and len(closer.group(2)) >= length and closer.group(3).strip() == "":
            return CodeBlock(content), index + 1
        content.append(lines[index])
        index += 1
    warnings.append("В Markdown не закрыт блок кода. Текст до конца файла включён в код.")
    return CodeBlock(content), index


def parse_quote(lines: list[str], index: int, link_defs: dict[str, str], warnings: list[str]) -> tuple[list, int]:
    quoted: list[str] = []
    while index < len(lines):
        line = lines[index]
        if not line.strip():
            if index + 1 < len(lines) and is_quote(lines[index + 1]):
                quoted.append("")
                index += 1
                continue
            break
        if not is_quote(line):
            break
        content = line.lstrip()[1:]
        if content.startswith(" "):
            content = content[1:]
        quoted.append(content)
        index += 1
    return parse_lines(quoted, link_defs, warnings), index


def parse_lines(lines: list[str], link_defs: dict[str, str], warnings: list[str]) -> list:
    blocks = []
    index = 0
    while index < len(lines):
        line = lines[index]
        if not line.strip() or is_hr(line):
            index += 1
            continue
        if is_fence(line):
            block, index = parse_fence(lines, index, warnings)
            blocks.append(block)
            continue
        heading = HEADING_RE.match(line)
        if heading:
            segments = parse_inline(heading.group(2).strip(), link_defs=link_defs)
            blocks.extend(explode_heading(len(heading.group(1)), segments))
            index += 1
            continue
        if is_table_start(lines, index):
            block, index = parse_table(lines, index, link_defs, warnings)
            blocks.append(block)
            continue
        if is_list_item(line):
            block, index = parse_list(lines, index, link_defs, warnings)
            blocks.append(block)
            continue
        if is_quote(line):
            inner, index = parse_quote(lines, index, link_defs, warnings)
            blocks.extend(inner)
            continue
        paragraph_lines = [line]
        index += 1
        while index < len(lines) and lines[index].strip() and not starts_block(lines, index):
            paragraph_lines.append(lines[index])
            index += 1
        segments = parse_inline(join_paragraph_lines(paragraph_lines), link_defs=link_defs)
        blocks.extend(explode(segments))
    return blocks


def extract_defs(text: str) -> tuple[dict[str, str], list[str]]:
    defs: dict[str, str] = {}
    kept: list[str] = []
    in_fence = False
    fence_char = ""
    fence_len = 0
    for line in text.splitlines():
        if not in_fence:
            fence = FENCE_RE.match(line)
            if fence:
                in_fence = True
                fence_char = fence.group(2)[0]
                fence_len = len(fence.group(2))
                kept.append(line)
                continue
            definition = DEF_RE.match(line)
            if definition:
                defs[definition.group(1).strip().lower()] = clean_url(definition.group(2))
                continue
        else:
            fence = FENCE_RE.match(line)
            if fence and fence.group(2)[0] == fence_char and len(fence.group(2)) >= fence_len and fence.group(3).strip() == "":
                in_fence = False
        kept.append(line)
    return defs, kept


def attach_captions(blocks: list) -> list:
    result = []
    index = 0
    while index < len(blocks):
        block = blocks[index]
        nxt = blocks[index + 1] if index + 1 < len(blocks) else None
        if isinstance(block, FigureBlock) and isinstance(nxt, ParagraphBlock):
            title = extract_figure_title(nxt.plain)
            if title is not None:
                if title or not block.title:
                    block.title = title
                result.append(block)
                index += 2
                continue
        if isinstance(block, ParagraphBlock) and isinstance(nxt, TableBlock):
            title = extract_table_title(block.plain)
            if title is not None:
                nxt.title = title
                nxt.has_caption = True
                index += 1
                continue
        result.append(block)
        index += 1
    return result


def parse_markdown(text: str) -> tuple[list, list[str]]:
    warnings: list[str] = []
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    link_defs, lines = extract_defs(text)
    blocks = attach_captions(parse_lines(lines, link_defs, warnings))
    return blocks, warnings


def add_segments(
    paragraph,
    segments: list[Segment],
    size_pt: float,
    *,
    force_bold: bool | None = None,
    force_italic: bool | None = None,
) -> None:
    wrote = False
    for segment in segments:
        if segment.kind == "break":
            run = paragraph.add_run()
            bold = segment.bold if force_bold is None else force_bold
            italic = False if force_italic is None else force_italic
            style_run(run, size_pt, bold=bold, italic=italic)
            run.add_break()
            wrote = True
            continue
        if segment.kind != "text" or segment.text == "":
            continue
        text = normalize_typography(segment.text)
        if text == "":
            continue
        run = paragraph.add_run(text)
        bold = segment.bold if force_bold is None else force_bold
        italic = segment.italic if force_italic is None else force_italic
        style_run(run, size_pt, bold=bold, italic=italic, strike=segment.strike, vertical=segment.vertical)
        wrote = True
    set_paragraph_mark(paragraph, size_pt, bold=bool(force_bold))
    return wrote


def set_outline(paragraph, level: int) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    outline = pPr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        pPr.append(outline)
    outline.set(qn("w:val"), str(level - 1))


def resolve_image(url: str, base: Path) -> Path:
    cleaned = clean_url(url)
    if not cleaned:
        raise ConversionError("У рисунка не указан путь к файлу.")
    if re.match(r"^[a-zA-Z][a-zA-Z0-9+.\-]*://", cleaned):
        raise ConversionError(f"Рисунок должен быть локальным файлом, а не ссылкой: {cleaned}")
    path = Path(cleaned)
    if not path.is_absolute():
        path = base / path
    path = path.resolve()
    if not path.is_file():
        raise ConversionError(f"Не найден файл рисунка: {cleaned}")
    return path


def picture_kwargs(path: Path, max_width, max_height) -> dict:
    image = DocxImage.from_blob(path.read_bytes())
    width = image.width
    height = image.height
    if width > max_width:
        scale = float(max_width) / float(width)
        width = Emu(int(float(width) * scale))
        height = Emu(int(float(height) * scale))
    if height > max_height:
        scale = float(max_height) / float(height)
        height = Emu(int(float(height) * scale))
        width = Emu(int(float(width) * scale))
    return {"width": width, "height": height}


def set_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")
        borders.append(element)
    tblPr.append(borders)


def place_before(parent, element, tags: tuple[str, ...]) -> None:
    for tag in tags:
        anchor = parent.find(qn(tag))
        if anchor is not None:
            anchor.addprevious(element)
            return
    parent.append(element)


CELL_MARGIN_TWIPS = 108


def set_table_width(table, content_width) -> None:
    # Word draws the border left of the caption by the left cell margin when
    # the indent is 0. A positive indent of that same margin puts the border
    # on the text edge. Width stays equal to the text block.
    table.autofit = False
    tblPr = table._tbl.tblPr
    total = int(Emu(int(content_width)).twips)
    tbl_w = tblPr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        place_before(tblPr, tbl_w, ("w:jc", "w:tblInd", "w:tblBorders", "w:tblLayout", "w:tblLook"))
    tbl_w.set(qn("w:w"), str(total))
    tbl_w.set(qn("w:type"), "dxa")
    jc = tblPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        place_before(tblPr, jc, ("w:tblInd", "w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblLook"))
    jc.set(qn("w:val"), "left")
    ind = tblPr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        place_before(tblPr, ind, ("w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"))
    ind.set(qn("w:w"), str(CELL_MARGIN_TWIPS))
    ind.set(qn("w:type"), "dxa")
    columns = list(table.columns)
    base, extra = divmod(total, len(columns))
    for index, column in enumerate(columns):
        width = Twips(base + (1 if index < extra else 0))
        column.width = width
        for cell in column.cells:
            cell.width = width
    look = tblPr.find(qn("w:tblLook"))
    if look is None:
        look = OxmlElement("w:tblLook")
        tblPr.append(look)
    look.set(qn("w:firstRow"), "0")
    look.set(qn("w:lastRow"), "0")
    look.set(qn("w:firstColumn"), "0")
    look.set(qn("w:lastColumn"), "0")
    look.set(qn("w:noHBand"), "1")
    look.set(qn("w:noVBand"), "1")
    order = (
        "w:tblStyle",
        "w:tblW",
        "w:jc",
        "w:tblInd",
        "w:tblBorders",
        "w:tblLayout",
        "w:tblCellMar",
        "w:tblLook",
    )
    children = {child.tag: child for child in list(tblPr)}
    for child in list(tblPr):
        tblPr.remove(child)
    for tag in order:
        child = children.pop(qn(tag), None)
        if child is not None:
            tblPr.append(child)
    for child in children.values():
        tblPr.append(child)


def shade_cell(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), "FFFFFF")


def clear_runs(paragraph) -> None:
    for run in list(paragraph.runs):
        parent = run._element.getparent()
        if parent is not None:
            parent.remove(run._element)


class Renderer:
    def __init__(self, document, styles, base_dir: Path, content_width, max_height):
        self.document = document
        self.styles = styles
        self.base_dir = base_dir
        self.content_width = content_width
        self.max_height = max_height
        self.started = False
        self.table_no = 0
        self.figure_no = 0
        self.warnings: list[str] = []

    def emit_paragraph(self, block: ParagraphBlock) -> None:
        if not is_visible(block.segments):
            return
        paragraph = self.document.add_paragraph()
        paragraph.style = self.styles["Normal"]
        apply_paragraph_format(paragraph, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_twips=BODY_LINE, first_indent=Cm(1.25))
        add_segments(paragraph, block.segments, 14)
        self.started = True

    def emit_heading(self, block: HeadingBlock) -> None:
        if not is_visible(block.segments):
            return
        level = min(max(block.level, 1), 6)
        paragraph = self.document.add_paragraph()
        paragraph.style = self.styles[f"Heading {level}"]
        centered = level == 1
        apply_paragraph_format(
            paragraph,
            align=WD_ALIGN_PARAGRAPH.CENTER if centered else WD_ALIGN_PARAGRAPH.LEFT,
            line_twips=BODY_LINE,
            first_indent=Cm(0) if centered else Cm(1.25),
        )
        if centered and self.started:
            paragraph.paragraph_format.page_break_before = True
        paragraph.paragraph_format.keep_with_next = True
        suppress_hyphens(paragraph)
        set_outline(paragraph, level)
        add_segments(
            paragraph,
            heading_segments(block.segments, upper=centered),
            14,
            force_bold=level <= 2,
            force_italic=level >= 3,
        )
        self.started = True

    def emit_code(self, block: CodeBlock) -> None:
        if not block.lines:
            return
        for line in block.lines:
            paragraph = self.document.add_paragraph()
            paragraph.style = self.styles["SourceCode"]
            apply_paragraph_format(paragraph, align=WD_ALIGN_PARAGRAPH.LEFT, line_twips=SINGLE_LINE, first_indent=Cm(0))
            if line:
                add_segments(paragraph, [Segment("text", text=line)], 12)
            else:
                set_paragraph_mark(paragraph, 12)
        self.started = True

    def emit_list(self, block: ListBlock) -> None:
        if not block.items:
            return
        counters: dict[int, int] = {}
        for item in block.items:
            level = min(item.level, 6)
            paragraph = self.document.add_paragraph()
            paragraph.style = self.styles["ListItem"]
            apply_paragraph_format(
                paragraph,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                line_twips=BODY_LINE,
                first_indent=Cm(1.25),
                left_indent=Cm(level * 0.75),
            )
            if item.ordered:
                counters[level] = counters.get(level, 0) + 1
                for key in [key for key in counters if key > level]:
                    del counters[key]
                marker = f"{counters[level]}) "
            else:
                marker = f"{EN_DASH} "
            style_run(paragraph.add_run(marker), 14, bold=False, italic=False)
            add_segments(paragraph, item.segments, 14)
        self.started = True

    def emit_table(self, block: TableBlock) -> None:
        self.table_no += 1
        title = block.title.strip()
        if not title:
            self.warnings.append(
                f"У таблицы {self.table_no} нет названия. Перед ней нужен абзац «Таблица: Название»."
            )
        caption = self.document.add_paragraph()
        caption.style = self.styles["TableCaption"]
        apply_paragraph_format(caption, align=WD_ALIGN_PARAGRAPH.LEFT, line_twips=SINGLE_LINE, first_indent=Cm(0))
        caption.paragraph_format.keep_with_next = True
        suppress_hyphens(caption)
        add_segments(caption, [Segment("text", text=format_table_caption(self.table_no, title))], 14, force_bold=False, force_italic=False)
        cols = len(block.aligns)
        table = self.document.add_table(rows=len(block.rows), cols=cols)
        table.style = "Table Grid"
        set_table_borders(table)
        set_table_width(table, self.content_width)
        for row_index, row in enumerate(block.rows):
            for col_index in range(cols):
                segments = row[col_index] if col_index < len(row) else []
                if row_index == 0:
                    align = WD_ALIGN_PARAGRAPH.CENTER
                elif col_index == 0:
                    align = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    align = ALIGN[block.aligns[col_index]]
                cell = table.cell(row_index, col_index)
                paragraph = cell.paragraphs[0]
                paragraph.style = self.styles["TableCell"]
                clear_runs(paragraph)
                apply_paragraph_format(paragraph, align=align, line_twips=SINGLE_LINE, first_indent=Cm(0))
                add_segments(paragraph, segments, 12)
                shade_cell(cell)
                cell.vertical_alignment = (
                    WD_CELL_VERTICAL_ALIGNMENT.CENTER if row_index == 0 else WD_CELL_VERTICAL_ALIGNMENT.TOP
                )
        tr_pr = table.rows[0]._tr.get_or_add_trPr()
        if tr_pr.find(qn("w:tblHeader")) is None:
            tr_pr.append(OxmlElement("w:tblHeader"))
        self.started = True

    def emit_figure(self, block: FigureBlock) -> None:
        path = resolve_image(block.url, self.base_dir)
        self.figure_no += 1
        if not block.title.strip():
            self.warnings.append(
                f"У рисунка {self.figure_no} нет названия. Укажите его так: ![Название]({block.url})."
            )
        picture = self.document.add_paragraph()
        picture.style = self.styles["FigurePicture"]
        apply_paragraph_format(picture, align=WD_ALIGN_PARAGRAPH.CENTER, line_twips=SINGLE_LINE, first_indent=Cm(0))
        picture.paragraph_format.keep_with_next = True
        run = picture.add_run()
        style_run(run, 14, bold=False, italic=False)
        try:
            run.add_picture(str(path), **picture_kwargs(path, self.content_width, self.max_height))
        except ConversionError:
            raise
        except Exception as exc:
            raise ConversionError(f"Не удалось вставить рисунок {path.name}: {exc}") from exc
        caption = self.document.add_paragraph()
        caption.style = self.styles["FigureCaption"]
        apply_paragraph_format(caption, align=WD_ALIGN_PARAGRAPH.CENTER, line_twips=SINGLE_LINE, first_indent=Cm(0))
        suppress_hyphens(caption)
        add_segments(
            caption,
            [Segment("text", text=format_figure_caption(self.figure_no, block.title))],
            12,
            force_bold=False,
            force_italic=False,
        )
        self.started = True

    def emit(self, blocks: list) -> None:
        for block in blocks:
            if isinstance(block, TableBlock):
                self.emit_table(block)
            elif isinstance(block, FigureBlock):
                self.emit_figure(block)
            elif isinstance(block, HeadingBlock):
                self.emit_heading(block)
            elif isinstance(block, ParagraphBlock):
                self.emit_paragraph(block)
            elif isinstance(block, ListBlock):
                self.emit_list(block)
            elif isinstance(block, CodeBlock):
                self.emit_code(block)
        if not self.started:
            paragraph = self.document.add_paragraph()
            paragraph.style = self.styles["Normal"]
            apply_paragraph_format(paragraph, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_twips=BODY_LINE, first_indent=Cm(1.25))
            set_paragraph_mark(paragraph, 14)


def is_on(rPr, tag: str) -> bool:
    element = rPr.find(qn(f"w:{tag}"))
    if element is None:
        return False
    value = element.get(qn("w:val"))
    if value is None:
        return True
    return value.lower() not in {"0", "false", "off"}


def check_rfonts(r_fonts, where: str, problems: list[str]) -> None:
    if r_fonts is None:
        problems.append(f"{where}: не задан Times New Roman")
        return
    seen = set()
    for attr, value in r_fonts.attrib.items():
        name = local_name(attr)
        if "theme" in name.lower():
            problems.append(f"{where}: шрифт темы {name}")
        elif name in {"ascii", "hAnsi", "cs", "eastAsia"}:
            seen.add(name)
            if value != FONT_NAME:
                problems.append(f"{where}: {name} = {value}")
    missing = {"ascii", "hAnsi", "cs", "eastAsia"} - seen
    if missing:
        problems.append(f"{where}: нет {', '.join(sorted(missing))}")


def check_run_rpr(
    rPr,
    size_half: str,
    where: str,
    problems: list[str],
    *,
    bold: bool | None = None,
    italic: bool | None = None,
) -> None:
    if rPr is None:
        problems.append(f"{where}: нет свойств шрифта")
        return
    check_rfonts(rPr.find(qn("w:rFonts")), where, problems)
    color = rPr.find(qn("w:color"))
    if color is None or color.get(qn("w:val")) != "000000":
        problems.append(f"{where}: текст не чёрный")
    elif any("theme" in local_name(attr).lower() for attr in color.attrib):
        problems.append(f"{where}: цвет темы")
    size = rPr.find(qn("w:sz"))
    if size is None or size.get(qn("w:val")) != size_half:
        actual = None if size is None else size.get(qn("w:val"))
        problems.append(f"{where}: размер {actual}, ожидался {size_half}")
    underline = rPr.find(qn("w:u"))
    if underline is not None and underline.get(qn("w:val")) not in {None, "none", "false", "0"}:
        problems.append(f"{where}: подчёркивание")
    if bold is True and not is_on(rPr, "b"):
        problems.append(f"{where}: заголовок не полужирный")
    if bold is False and is_on(rPr, "b"):
        problems.append(f"{where}: полужирное начертание")
    if italic is True and not is_on(rPr, "i"):
        problems.append(f"{where}: заголовок не курсивный")
    if italic is False and is_on(rPr, "i"):
        problems.append(f"{where}: курсив")


def spacing_attrs(pPr) -> tuple[str | None, str | None, str | None, str | None]:
    spacing = None if pPr is None else pPr.find(qn("w:spacing"))
    if spacing is None:
        return None, None, None, None
    return (
        spacing.get(qn("w:before")),
        spacing.get(qn("w:after")),
        spacing.get(qn("w:line")),
        spacing.get(qn("w:lineRule")),
    )


def indent_attrs(pPr) -> tuple[str | None, str | None, str | None, str | None]:
    ind = None if pPr is None else pPr.find(qn("w:ind"))
    if ind is None:
        return None, None, None, None
    return (
        ind.get(qn("w:left")),
        ind.get(qn("w:right")),
        ind.get(qn("w:firstLine")),
        ind.get(qn("w:hanging")),
    )


def expect_spacing(pPr, line: str, where: str, problems: list[str]) -> None:
    before, after, actual, rule = spacing_attrs(pPr)
    if before not in {"0", None} or after not in {"0", None}:
        problems.append(f"{where}: интервал перед/после {before}/{after}")
    if actual != line or rule != "auto":
        problems.append(f"{where}: межстрочный {actual}/{rule}, ожидался {line}/auto")


def expect_no_indent(pPr, where: str, problems: list[str]) -> None:
    left, right, first, hanging = indent_attrs(pPr)
    if left not in {"0", None} or right not in {"0", None} or first not in {"0", None} or hanging not in {None, "0"}:
        problems.append(f"{where}: отступ left={left} right={right} first={first} hanging={hanging}")


def expect_first_line(pPr, where: str, problems: list[str]) -> None:
    left, right, first, hanging = indent_attrs(pPr)
    if first != FIRST_LINE_TWIPS or left not in {"0", None} or right not in {"0", None} or hanging not in {None, "0"}:
        problems.append(f"{where}: красная строка {first}, left={left}, right={right}")


def body_items(document) -> list[tuple[str, object]]:
    items = []
    for child in document.element.body:
        if child.tag == qn("w:sectPr"):
            continue
        if child.tag == qn("w:p"):
            items.append(("p", DocxParagraph(child, document._body)))
        elif child.tag == qn("w:tbl"):
            items.append(("tbl", DocxTable(child, document._body)))
        else:
            items.append(("other", child))
    return items


def style_name(paragraph) -> str:
    try:
        return paragraph.style.name if paragraph.style is not None else "Normal"
    except Exception:
        return ""


def heading_level(name: str) -> int | None:
    match = re.fullmatch(r"Heading\s*(\d+)", name, flags=re.I)
    if not match:
        return None
    return int(match.group(1))


def has_drawing(paragraph) -> bool:
    return bool(paragraph._p.xpath(".//*[local-name()='drawing' or local-name()='pict']"))


def verify_style_font(style, size_half: str, *, bold: bool, italic: bool, where: str, problems: list[str]) -> None:
    check_run_rpr(style.element.find(qn("w:rPr")), size_half, where, problems, bold=bold, italic=italic)


def alignment_value(pPr) -> str | None:
    jc = None if pPr is None else pPr.find(qn("w:jc"))
    if jc is None:
        return None
    return jc.get(qn("w:val"))


def has_page_break(paragraph) -> bool:
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is None:
        return False
    element = pPr.find(qn("w:pageBreakBefore"))
    if element is None:
        return False
    value = element.get(qn("w:val"))
    if value is None:
        return True
    return value.lower() not in {"0", "false", "off"}


FORBIDDEN_TYPO = "\u2014\u2015\u00b7\u22c5\u2219\u00d7\u2715"


def expect_plain_typography(text: str, where: str, problems: list[str]) -> None:
    if any(char in text for char in FORBIDDEN_TYPO):
        problems.append(f"{where}: длинное тире или знак умножения")
    if STANDALONE_HYPHEN_RE.search(text):
        problems.append(f"{where}: дефис стоит вместо тире")


def expect_alignment(pPr, expected: str, where: str, problems: list[str]) -> None:
    actual = alignment_value(pPr)
    if actual != expected:
        problems.append(f"{where}: выравнивание {actual}, ожидалось {expected}")


def verify_normal_and_defaults(document, problems: list[str]) -> None:
    normal = document.styles["Normal"]
    pPr = normal.element.find(qn("w:pPr"))
    expect_spacing(pPr, BODY_LINE, "стиль Normal", problems)
    left, right, first, hanging = indent_attrs(pPr)
    if first not in {None, "0"} or left not in {"0", None} or right not in {"0", None} or hanging not in {None, "0"}:
        problems.append(f"стиль Normal: красная строка {first}, left={left}, right={right}")
    jc = None if pPr is None else pPr.find(qn("w:jc"))
    if jc is None or jc.get(qn("w:val")) != "both":
        problems.append("стиль Normal: нет выравнивания по ширине")
    if pPr is not None and pPr.find(qn("w:contextualSpacing")) is not None:
        problems.append("стиль Normal: включён интервал между абзацами одного стиля")
    verify_style_font(normal, "28", bold=False, italic=False, where="стиль Normal", problems=problems)

    defaults = document.styles.element.find(qn("w:docDefaults"))
    default_rPr = defaults.find(qn("w:rPrDefault")).find(qn("w:rPr"))
    check_run_rpr(default_rPr, "28", "шрифт документа", problems, bold=False, italic=False)
    default_pPr = defaults.find(qn("w:pPrDefault")).find(qn("w:pPr"))
    expect_spacing(default_pPr, BODY_LINE, "абзац документа", problems)
    _left, _right, first, _hanging = indent_attrs(default_pPr)
    if first not in {None, "0"}:
        problems.append(f"абзац документа: красная строка {first}")

    for level in range(1, 7):
        heading = document.styles[f"Heading {level}"]
        heading_pPr = heading.element.find(qn("w:pPr"))
        where = f"стиль Heading {level}"
        expect_spacing(heading_pPr, BODY_LINE, where, problems)
        if level == 1:
            expect_no_indent(heading_pPr, where, problems)
            expect_alignment(heading_pPr, "center", where, problems)
        else:
            expect_first_line(heading_pPr, where, problems)
            expect_alignment(heading_pPr, "left", where, problems)
        verify_style_font(
            heading,
            "28",
            bold=level <= 2,
            italic=level >= 3,
            where=where,
            problems=problems,
        )
        char_style = find_style(document, f"Heading {level} Char")
        if char_style is not None:
            verify_style_font(
                char_style,
                "28",
                bold=level <= 2,
                italic=level >= 3,
                where=f"стиль Heading {level} Char",
                problems=problems,
            )


def verify_flow(items: list[tuple[str, object]], problems: list[str]) -> None:
    names = []
    for kind, obj in items:
        names.append(style_name(obj) if kind == "p" else "TABLE")

    table_numbers = []
    figure_numbers = []
    seen_body = False
    for index, name in enumerate(names):
        if name == "BlankLine":
            problems.append("лишняя пустая строка")
        elif heading_level(name) == 1:
            paragraph = items[index][1]
            if seen_body and not has_page_break(paragraph):
                problems.append("заголовок первого уровня не с новой страницы")
            if not seen_body and has_page_break(paragraph):
                problems.append("разрыв страницы перед началом документа")
        if name == "TableCaption":
            paragraph = items[index][1]
            match = TABLE_OUT_RE.fullmatch(paragraph.text.strip())
            if not match:
                problems.append(f"подпись таблицы: {paragraph.text!r}")
            else:
                table_numbers.append(int(match.group(1)))
            if index + 1 >= len(names) or names[index + 1] != "TABLE":
                problems.append("подпись таблицы стоит не сразу перед таблицей")
        elif name == "FigureCaption":
            paragraph = items[index][1]
            match = FIGURE_OUT_RE.fullmatch(paragraph.text.strip())
            if not match:
                problems.append(f"подпись рисунка: {paragraph.text!r}")
            else:
                figure_numbers.append(int(match.group(1)))
            if index == 0 or names[index - 1] != "FigurePicture":
                problems.append("подпись рисунка стоит не сразу под рисунком")
        elif name == "FigurePicture":
            if index + 1 >= len(names) or names[index + 1] != "FigureCaption":
                problems.append("под рисунком нет подписи")
        elif name == "TABLE":
            if index == 0 or names[index - 1] != "TableCaption":
                problems.append("перед таблицей нет подписи")
        if name != "BlankLine":
            seen_body = True

    if table_numbers != list(range(1, len(table_numbers) + 1)):
        problems.append(f"номера таблиц: {table_numbers}")
    if figure_numbers != list(range(1, len(figure_numbers) + 1)):
        problems.append(f"номера рисунков: {figure_numbers}")


def verify_paragraph(paragraph, problems: list[str], index: int, *, only_empty: bool) -> None:
    name = style_name(paragraph)
    pPr = paragraph._p.find(qn("w:pPr"))
    where = f"абзац {index} ({name})"
    level = heading_level(name)
    expect_plain_typography(paragraph.text, where, problems)
    if name == "BlankLine":
        if paragraph.text.strip() or has_drawing(paragraph):
            problems.append(f"{where}: пустая строка содержит текст")
        expect_spacing(pPr, BODY_LINE, where, problems)
        expect_no_indent(pPr, where, problems)
        return
    if name == "FigurePicture":
        if paragraph.text.strip() or not has_drawing(paragraph):
            problems.append(f"{where}: это не рисунок")
        expect_spacing(pPr, SINGLE_LINE, where, problems)
        expect_no_indent(pPr, where, problems)
        jc = None if pPr is None else pPr.find(qn("w:jc"))
        if jc is None or jc.get(qn("w:val")) != "center":
            problems.append(f"{where}: рисунок не по центру")
    elif name == "TableCaption":
        expect_spacing(pPr, SINGLE_LINE, where, problems)
        expect_no_indent(pPr, where, problems)
        expect_alignment(pPr, "left", where, problems)
        if paragraph.text.strip().endswith("."):
            problems.append(f"{where}: точка в конце подписи")
    elif name == "FigureCaption":
        expect_spacing(pPr, SINGLE_LINE, where, problems)
        expect_no_indent(pPr, where, problems)
        expect_alignment(pPr, "center", where, problems)
        if paragraph.text.strip().endswith("."):
            problems.append(f"{where}: точка в конце подписи")
    elif name == "SourceCode":
        expect_spacing(pPr, SINGLE_LINE, where, problems)
        expect_no_indent(pPr, where, problems)
    elif name == "ListItem":
        expect_spacing(pPr, BODY_LINE, where, problems)
        _left, right, first, hanging = indent_attrs(pPr)
        if first != FIRST_LINE_TWIPS or right not in {"0", None} or hanging not in {None, "0"}:
            problems.append(f"{where}: перечисление без абзацного отступа 1,25 см")
        if not re.match(rf"^(?:{EN_DASH}|\d+\)) ", paragraph.text):
            problems.append(f"{where}: маркер не тире и не «1)»")
    elif level is not None:
        expect_spacing(pPr, BODY_LINE, where, problems)
        if level == 1:
            expect_no_indent(pPr, where, problems)
            expect_alignment(pPr, "center", where, problems)
            heading_text = paragraph.text.strip()
            if heading_text != heading_text.upper():
                problems.append(f"{where}: заголовок первого уровня не прописными")
        else:
            expect_first_line(pPr, where, problems)
            expect_alignment(pPr, "left", where, problems)
        if paragraph.text.strip().endswith("."):
            problems.append(f"{where}: точка в конце заголовка")
        hyphen = None if pPr is None else pPr.find(qn("w:suppressAutoHyphens"))
        if hyphen is None or (hyphen.get(qn("w:val")) or "true").lower() in {"0", "false", "off"}:
            problems.append(f"{where}: в заголовке разрешён перенос")
        outline = None if pPr is None else pPr.find(qn("w:outlineLvl"))
        if outline is None or outline.get(qn("w:val")) != str(level - 1):
            problems.append(f"{where}: неверный уровень заголовка")
    elif name == "Normal":
        if not paragraph.text.strip() and not has_drawing(paragraph):
            if not only_empty:
                problems.append(f"{where}: пустой абзац основного текста")
            return
        expect_spacing(pPr, BODY_LINE, where, problems)
        left, right, first, hanging = indent_attrs(pPr)
        if first != FIRST_LINE_TWIPS or left not in {"0", None} or right not in {"0", None} or hanging not in {None}:
            problems.append(f"{where}: красная строка {first}")
        jc = None if pPr is None else pPr.find(qn("w:jc"))
        if jc is None or jc.get(qn("w:val")) != "both":
            problems.append(f"{where}: нет выравнивания по ширине")
    else:
        problems.append(f"{where}: неожиданный стиль")

    if name in {"SourceCode", "FigureCaption"}:
        size = "24"
    else:
        size = "28"
    if level is not None:
        bold = level <= 2
        italic = level >= 3
    elif name in {"TableCaption", "FigureCaption"}:
        bold = False
        italic = False
    else:
        bold = None
        italic = None
    for run_index, run in enumerate(paragraph.runs, start=1):
        if run.text == "" and not has_drawing(paragraph):
            continue
        check_run_rpr(
            run._element.find(qn("w:rPr")),
            size,
            f"{where}, фрагмент {run_index}",
            problems,
            bold=bold,
            italic=italic,
        )


def verify_table(table, problems: list[str], index: int, content_width) -> None:
    where = f"таблица {index}"
    tblPr = table._tbl.tblPr
    tbl_w = None if tblPr is None else tblPr.find(qn("w:tblW"))
    actual_w = None if tbl_w is None else tbl_w.get(qn("w:w"))
    actual_type = None if tbl_w is None else tbl_w.get(qn("w:type"))
    content_twips = int(Emu(int(content_width)).twips)
    if actual_type != "dxa" or actual_w != str(content_twips):
        problems.append(f"{where}: ширина {actual_w}/{actual_type}, ожидалась {content_twips}/dxa")
    layout = None if tblPr is None else tblPr.find(qn("w:tblLayout"))
    if layout is None or layout.get(qn("w:type")) != "fixed":
        problems.append(f"{where}: раскладка не фиксированная")
    ind = None if tblPr is None else tblPr.find(qn("w:tblInd"))
    actual_ind = None if ind is None else ind.get(qn("w:w"))
    if actual_ind != str(CELL_MARGIN_TWIPS):
        problems.append(f"{where}: отступ {actual_ind}, ожидался {CELL_MARGIN_TWIPS}")
    grid = table._tbl.find(qn("w:tblGrid"))
    grid_sum = 0 if grid is None else sum(int(col.get(qn("w:w")) or 0) for col in grid.findall(qn("w:gridCol")))
    if grid_sum != content_twips:
        problems.append(f"{where}: сумма колонок {grid_sum}, ширина текста {content_twips}")
    borders = None if tblPr is None else tblPr.find(qn("w:tblBorders"))
    if borders is None:
        problems.append(f"{where}: нет рамки")
    else:
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            element = borders.find(qn(f"w:{edge}"))
            if element is None or element.get(qn("w:val")) != "single" or element.get(qn("w:color")) != "000000":
                problems.append(f"{where}: рамка {edge} не чёрная одинарная")
                break
    if not table.rows:
        problems.append(f"{where}: пустая")
        return
    for row_index, row in enumerate(table.rows):
        for cell_index, cell in enumerate(row.cells):
            for paragraph in cell.paragraphs:
                pPr = paragraph._p.find(qn("w:pPr"))
                cell_where = f"{where}, ячейка {row_index + 1}.{cell_index + 1}"
                expect_plain_typography(paragraph.text, cell_where, problems)
                expect_spacing(pPr, SINGLE_LINE, cell_where, problems)
                expect_no_indent(pPr, cell_where, problems)
                jc = None if pPr is None else pPr.find(qn("w:jc"))
                align = None if jc is None else jc.get(qn("w:val"))
                if row_index == 0 and align != "center":
                    problems.append(f"{cell_where}: голова не по центру")
                elif row_index > 0 and cell_index == 0 and align != "left":
                    problems.append(f"{cell_where}: заголовок строки не слева")
                elif row_index > 0 and align not in {"left", "center", "right"}:
                    problems.append(f"{cell_where}: выравнивание {align}")
                for run in paragraph.runs:
                    if run.text == "":
                        continue
                    check_run_rpr(run._element.find(qn("w:rPr")), "24", cell_where, problems)


def verify_page_number(document, problems: list[str]) -> None:
    section = document.sections[0]
    if section.different_first_page_header_footer:
        problems.append("номер снят с первой страницы, хотя титульного листа нет")
    footer = section.footer.paragraphs
    if len(footer) != 1:
        problems.append(f"в нижнем колонтитуле абзацев: {len(footer)}")
        return
    paragraph = footer[0]
    pPr = paragraph._p.find(qn("w:pPr"))
    expect_alignment(pPr, "center", "номер страницы", problems)
    expect_no_indent(pPr, "номер страницы", problems)
    instructions = paragraph._p.xpath(".//*[local-name()='instrText']")
    fields = [element.text or "" for element in instructions]
    if fields != [" PAGE "]:
        problems.append(f"номер страницы: {fields!r}")
    if "." in paragraph.text:
        problems.append("в номере страницы есть точка")
    for run in paragraph.runs:
        check_run_rpr(run._element.find(qn("w:rPr")), "28", "номер страницы", problems, bold=False, italic=False)
    hyphen = document.settings.element.find(qn("w:autoHyphenation"))
    if hyphen is None or (hyphen.get(qn("w:val")) or "").lower() not in {"0", "false", "off"}:
        problems.append("автоперенос не выключен")


def verify(document) -> list[str]:
    problems: list[str] = []
    verify_normal_and_defaults(document, problems)
    verify_page_number(document, problems)
    section = document.sections[0]
    width_cm = section.page_width.cm
    height_cm = section.page_height.cm
    if abs(width_cm - 21) > 0.05 or abs(height_cm - 29.7) > 0.05:
        problems.append(f"страница не A4: {width_cm:.2f} x {height_cm:.2f} см")
    expected_margins = (
        ("верхнее", section.top_margin, MARGIN_TOP_CM),
        ("нижнее", section.bottom_margin, MARGIN_BOTTOM_CM),
        ("левое", section.left_margin, MARGIN_LEFT_CM),
        ("правое", section.right_margin, MARGIN_RIGHT_CM),
    )
    for name, actual, expected in expected_margins:
        if int(actual.twips) != int(Cm(expected).twips):
            problems.append(f"поле {name}: {actual.cm:.2f} см, ожидалось {expected:g} см")
    content_width = section.page_width - section.left_margin - section.right_margin
    background = document.element.find(qn("w:background"))
    if background is None or background.get(qn("w:color")) != "FFFFFF":
        problems.append("фон документа не белый")
    items = body_items(document)
    only_empty = len(items) == 1 and items[0][0] == "p" and not items[0][1].text.strip()
    verify_flow(items, problems)
    paragraph_index = 0
    table_index = 0
    for kind, obj in items:
        if kind == "p":
            paragraph_index += 1
            verify_paragraph(obj, problems, paragraph_index, only_empty=only_empty)
        elif kind == "tbl":
            table_index += 1
            verify_table(obj, problems, table_index, content_width)
        else:
            problems.append("в документе есть посторонний объект")
    if len(problems) > 40:
        extra = len(problems) - 40
        problems = problems[:40] + [f"и ещё {extra}"]
    return problems


def convert(markdown_path: Path, output_path: Path) -> Result:
    try:
        text = markdown_path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError as exc:
        raise ConversionError(f"Файл Markdown должен быть в кодировке UTF-8: {markdown_path}") from exc
    blocks, warnings = parse_markdown(text)
    document = Document()
    styles = configure_document(document)
    set_white_background(document)
    content_width, max_height = configure_section(document)
    clear_body(document)
    renderer = Renderer(document, styles, markdown_path.parent, content_width, max_height)
    renderer.warnings.extend(warnings)
    renderer.emit(blocks)
    problems = verify(document)
    if problems:
        raise VerifyError("Проверка оформления не пройдена:\n" + "\n".join(f"- {problem}" for problem in problems))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        document.save(output_path)
    except PermissionError as exc:
        raise ConversionError(f"Не удалось записать {output_path}. Закройте файл в Word и повторите.") from exc
    return Result(renderer.warnings, renderer.table_no, renderer.figure_no, output_path)


def main(argv: list[str] | None = None) -> int:
    configure_stdio()
    parser = argparse.ArgumentParser(description="Преобразовать Markdown в Word с фиксированным оформлением.")
    parser.add_argument("markdown", type=Path, help="Исходный файл .md")
    parser.add_argument("-o", "--output", type=Path, help="Куда записать .docx. По умолчанию — рядом с исходным файлом.")
    args = parser.parse_args(argv)
    markdown_path = args.markdown.expanduser().resolve()
    if not markdown_path.is_file():
        print(f"Нет файла: {markdown_path}", file=sys.stderr)
        return 1
    output_path = args.output.expanduser().resolve() if args.output else markdown_path.with_suffix(".docx")
    if output_path == markdown_path:
        print("Выходной файл совпадает с исходным Markdown.", file=sys.stderr)
        return 1
    try:
        result = convert(markdown_path, output_path)
    except VerifyError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    except ConversionError as exc:
        print(str(exc), file=sys.stderr)
        return 1
    for warning in result.warnings:
        print(f"Предупреждение: {warning}")
    print(f"Готово: {result.output}")
    print(f"Таблиц: {result.tables}, рисунков: {result.figures}")
    print("Проверка оформления: ок")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
