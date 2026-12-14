# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "lxml>=5.0.0",
# ]
# ///
"""Data-driven OOXML patcher for .docx manuscripts with native Word comments.

Supports exact-anchor paragraph operations (replace, replace_substring,
comment_only, delete, insert_after), occurrence disambiguation, <w:sym>
decoding, native Word sub/superscripts (_{...}, ^{...}), inline bold/italic
(<b>...</b>, <i>...</i>), hyperlink unwrapping, native Word comments (with
replace_existing_comments), self-contradictory assertion pre-validation, and
strict pre-commit structural validation via a candidate archive.
"""

from __future__ import annotations

import argparse
import copy
import io
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass, field
from datetime import UTC, datetime
from enum import StrEnum
from pathlib import Path
from typing import Literal

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_BLIP_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
R = f"{{{R_NS}}}"
CT = f"{{{CT_NS}}}"
REL = f"{{{REL_NS}}}"
A = f"{{{A_NS}}}"
WP = f"{{{WP_NS}}}"
PIC = f"{{{PIC_NS}}}"
ASVG = f"{{{ASVG_NS}}}"

COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)
IMAGE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
)
IMAGE_CONTENT_TYPES: dict[str, str] = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "svg": "image/svg+xml",
}
PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
PNG_MIN_IHDR_BYTES = 24
PNG_WIDTH_START = 16
PNG_WIDTH_END = 20
PNG_HEIGHT_END = 24
TIFF_MAGIC = 42
TIFF_TAG_WIDTH = 256
TIFF_TAG_HEIGHT = 257
TIFF_TYPE_SHORT = 3
TIFF_TYPE_LONG = 4
JPEG_SOF_MARKERS = frozenset(
    {
        0xC0,
        0xC1,
        0xC2,
        0xC3,
        0xC5,
        0xC6,
        0xC7,
        0xC9,
        0xCA,
        0xCB,
        0xCD,
        0xCE,
        0xCF,
    }
)
EMU_PER_CM = 360000
EMU_PER_PT = 12700
DEFAULT_OBJECT_WIDTH_EMU = 4572000
DRAWING_TAGS = (
    f"{W}drawing",
    f"{W}pict",
)
NON_DRAWING_PROTECTED_TAGS = (
    f"{M}oMath",
    f"{W}object",
)
PROTECTED_TAGS = NON_DRAWING_PROTECTED_TAGS + DRAWING_TAGS
VALID_TAB_STOP_VALS = frozenset({"left", "center", "right", "decimal", "bar", "clear"})
VALID_HIGHLIGHT_COLORS = frozenset(
    {
        "yellow",
        "cyan",
        "green",
        "magenta",
        "blue",
        "red",
        "lightGray",
        "darkYellow",
    }
)
MARKUP_TOKEN_RE = re.compile(
    r"<b>|</b>|<i>|</i>|<hl:([a-zA-Z]+)>|</hl>|\^\{|_\{|\}"
)
PRESERVED_MATH_FONTS = frozenset({"Symbol", "Cambria Math"})
SYMBOL_PUA_OFFSET = 0xF000
SYMBOL_PUA_MAX = 0xF0FF
ASCII_PRINTABLE_MIN = 0x20
ASCII_PRINTABLE_MAX = 0x7E
DEFAULT_TABLE_WIDTH_DXA = 9355


class PatchOp(StrEnum):
    REPLACE = "replace"
    REPLACE_SUBSTRING = "replace_substring"
    COMMENT_ONLY = "comment_only"
    FORMAT_ONLY = "format_only"
    DELETE = "delete"
    INSERT_AFTER = "insert_after"
    INSERT_TABLE_AFTER = "insert_table_after"
    REPLACE_WITH_TABLE = "replace_with_table"
    REPLACE_MEDIA = "replace_media"


class TableBorderStyle(StrEnum):
    GRID = "grid"
    ACADEMIC = "academic"


class TableVMerge(StrEnum):
    RESTART = "restart"
    CONTINUE = "continue"


class TableCellAlign(StrEnum):
    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"


@dataclass(frozen=True)
class TableCellSpec:
    markup: str
    bold: bool = False
    align: TableCellAlign = TableCellAlign.CENTER
    v_merge: TableVMerge | None = None
    col_span: int = 1


@dataclass(frozen=True)
class TableBuildOutcome:
    table: etree._Element
    created_paragraphs: int
    removed_rids: tuple[str, ...] = ()
    drawings_removed: int = 0


@dataclass(frozen=True)
class TableSpec:
    headers: tuple[tuple[TableCellSpec, ...], ...]
    rows: tuple[tuple[TableCellSpec, ...], ...]
    col_widths_dxa: tuple[int, ...] = ()
    borders: TableBorderStyle = TableBorderStyle.GRID
    font_name: str = "Times New Roman"
    font_size_pt: float = 12.0
    note: str | None = None


@dataclass(frozen=True)
class MatchRule:
    equals: str | None = None
    startswith: str | None = None
    contains: tuple[str, ...] = ()
    occurrence: int | None = None
    has_drawing: bool | None = None

    def matches(self, normalized_text: str) -> bool:
        if self.equals is not None and normalized_text != self.equals:
            return False
        if self.startswith is not None and not normalized_text.startswith(
            self.startswith
        ):
            return False
        return all(part in normalized_text for part in self.contains)

    def matches_element(self, p: etree._Element) -> bool:
        if self.has_drawing is not None and _has_drawing_nodes(p) != self.has_drawing:
            return False
        return self.matches(_norm(_para_text(p)))


@dataclass(frozen=True)
class SubstringReplacement:
    old: str
    new: str
    expected_count: int | None = None
    clear_vert_align: bool = False
    set_bold: bool | None = None
    set_italic: bool | None = None


@dataclass(frozen=True)
class TextSpan:
    element: etree._Element
    start: int
    end: int


@dataclass(frozen=True)
class ImageDimensions:
    width: int
    height: int


@dataclass(frozen=True)
class MediaInput:
    extension: str
    data: bytes
    svg_data: bytes | None = None


@dataclass(frozen=True)
class MediaWrite:
    archive_path: str
    data: bytes


@dataclass(frozen=True)
class TabStopSpec:
    val: str
    pos_dxa: int


@dataclass(frozen=True)
class ParagraphFormatSpec:
    style: str | None = None
    align: str | None = None
    first_line_dxa: int | None = None
    left_dxa: int | None = None
    hanging_dxa: int | None = None
    space_before_dxa: int | None = None
    space_after_dxa: int | None = None
    line_dxa: int | None = None
    clear_run_bold: bool = False
    clear_run_italic: bool = False
    font_size_pt: float | None = None
    clear_num_pr: bool = False
    clear_direct_ppr: bool = False
    set_bold: bool | None = None
    set_italic: bool | None = None
    keep_next: bool = False
    keep_lines: bool = False
    clear_caps: bool = False
    clear_tabs: bool = False
    tab_stops: tuple[TabStopSpec, ...] = ()
    display_name: str | None = None
    based_on: str | None = None


@dataclass(frozen=True)
class StyleNormalizationSpec:
    font_name: str = "Times New Roman"
    body_font_size_pt: float = 12.0
    body_line_dxa: int = 360
    body_space_before_dxa: int = 0
    body_space_after_dxa: int = 0
    body_first_line_dxa: int = 709
    body_align: str = "both"
    table_font_size_pt: float = 10.0
    table_line_dxa: int = 240
    style_overrides: dict[str, ParagraphFormatSpec] = field(default_factory=dict)
    rename_styles: dict[str, str] = field(default_factory=dict)
    clear_direct_color: bool = False
    clear_direct_highlight: bool = False
    clear_direct_shading: bool = False
    use_style_inheritance: bool = False
    strip_non_math_rfonts: bool = False
    remove_empty_paragraphs: bool = False
    keep_tables_together: bool = False


@dataclass(frozen=True)
class EditSpec:
    edit_id: str
    op: PatchOp
    match: MatchRule
    markup: str | None = None
    strip_bold_base: bool = False
    strip_italic_base: bool = False
    comment: str | None = None
    replace_existing_comments: bool = False
    replacements: tuple[SubstringReplacement, ...] = ()
    table: TableSpec | None = None
    allow_drawing_replacement: bool = False
    allow_protected_delete: bool = False
    media_path: str | None = None
    svg_path: str | None = None
    preserve_aspect_ratio: bool = True
    target_width_cm: float | None = None
    clear_src_rect: bool = False
    clear_pic_descr: bool = False
    allow_object_to_drawing: bool = False
    center_tab_equation: bool = False
    p_format: ParagraphFormatSpec | None = None


@dataclass(frozen=True)
class AssertionsSpec:
    forbidden_substrings: tuple[str, ...] = ()
    required_substrings: tuple[str, ...] = ()
    max_removed_hyperlinks: int | None = None


@dataclass(frozen=True)
class PatchManifest:
    comment_author: str
    comment_initials: str
    edits: tuple[EditSpec, ...]
    assertions: AssertionsSpec
    style_normalization: StyleNormalizationSpec | None = None


@dataclass(frozen=True)
class RunSegment:
    text: str
    bold: bool
    italic: bool
    vert_align: str | None
    highlight: str | None = None


class OutputFormat(StrEnum):
    JSON = "json"
    MARKDOWN = "markdown"


class DocxPatchError(RuntimeError):
    """Base domain error for OOXML patching failures."""


class DocxLockError(DocxPatchError):
    """Raised when a Microsoft Word lock file (~$...) is present."""


class AnchorMatchError(DocxPatchError):
    """Raised when an edit anchor matches zero or multiple paragraphs."""


class ProtectedNodeError(DocxPatchError):
    """Raised when a destructive edit targets oMath, OLE, or drawing nodes."""


class InvariantViolationError(DocxPatchError):
    """Raised when post-patch archive or XML invariant validation fails."""


@dataclass(frozen=True)
class DocxStats:
    paragraphs: int
    tables: int
    omath: int
    ole_objects: int
    drawings: int
    hyperlinks: int
    comment_starts: int
    comment_ends: int
    comment_refs: int
    vert_aligns: int


@dataclass(frozen=True)
class ZipEntry:
    info: zipfile.ZipInfo
    data: bytes


@dataclass(frozen=True)
class ResolvedEdit:
    spec: EditSpec
    paragraph_index: int
    element: etree._Element


@dataclass(frozen=True)
class OoxmlParts:
    document_xml: bytes
    content_types_xml: bytes
    rels_xml: bytes
    comments_xml: bytes | None = None
    styles_xml: bytes | None = None


@dataclass(frozen=True)
class CommentInfo:
    comment_id: str
    author: str
    text: str
    paragraph_indices: tuple[int, ...]


@dataclass(frozen=True)
class TableInfo:
    index: int
    rows: int
    cols_first_row: int


@dataclass(frozen=True)
class ParagraphInfo:
    index: int
    in_table: bool
    style: str | None
    protected_tags: tuple[str, ...]
    hyperlinks: int
    comment_ids: tuple[str, ...]
    drawing_rids: tuple[str, ...]
    text: str
    segments: tuple[str, ...] = ()
    ppr_sig: str = ""
    rpr_sigs: tuple[str, ...] = ()


@dataclass(frozen=True)
class DocxInspectReport:
    target: str
    size_bytes: int
    stats: DocxStats
    media: tuple[str, ...]
    comments: tuple[CommentInfo, ...]
    tables: tuple[TableInfo, ...]
    paragraphs: tuple[ParagraphInfo, ...]
    doc_defaults_rpr: str = ""
    doc_defaults_ppr: str = ""
    normal_style_sig: str = ""
    ppr_summary: dict[str, int] = field(default_factory=dict)
    rpr_summary: dict[str, int] = field(default_factory=dict)
    superscript_citations: tuple[str, ...] = ()
    inline_citations_count: int = 0


@dataclass(frozen=True)
class OoxmlPatchOutcome:
    parts: OoxmlParts
    before_stats: DocxStats
    after_stats: DocxStats
    inserted: int
    deleted: int
    comments_before: int
    comments_added: int
    applied: tuple[str, ...]
    comments_removed: int = 0
    tables_inserted: int = 0
    drawings_added: int = 0
    drawings_removed: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0
    media_replaced: int = 0
    media_writes: tuple[MediaWrite, ...] = ()


@dataclass(frozen=True)
class PatchReport:
    target: str
    dry_run: bool
    size_bytes: int
    before_stats: DocxStats
    after_stats: DocxStats
    inserted: int
    deleted: int
    comments_added: int
    applied: tuple[str, ...]
    comments_removed: int = 0
    tables_inserted: int = 0
    drawings_added: int = 0
    drawings_removed: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0
    media_replaced: int = 0


def _norm(text: str) -> str:
    cleaned = (
        text.replace("\u00a0", " ")
        .replace("\u202f", " ")
        .replace("\u200b", "")
        .replace("\ufeff", "")
    )
    return re.sub(r"\s+", " ", cleaned).strip()


def _decode_sym_char(char_hex: str) -> str:
    if not char_hex:
        return ""
    try:
        code = int(char_hex, 16)
    except ValueError:
        return ""
    if (
        SYMBOL_PUA_OFFSET + ASCII_PRINTABLE_MIN
        <= code
        <= SYMBOL_PUA_OFFSET + ASCII_PRINTABLE_MAX
    ):
        return chr(code - SYMBOL_PUA_OFFSET)
    if ASCII_PRINTABLE_MIN <= code <= ASCII_PRINTABLE_MAX:
        return chr(code)
    return ""


def _para_text(p: etree._Element) -> str:
    chunks: list[str] = []
    for el in p.iter():
        if el.tag == f"{W}t":
            chunks.append(el.text or "")
        elif el.tag == f"{W}sym":
            chunks.append(_decode_sym_char(el.get(f"{W}char", "")))
    return "".join(chunks)


def _has_drawing_nodes(p: etree._Element) -> bool:
    return any(p.find(f".//{tag}") is not None for tag in DRAWING_TAGS)


def _has_non_drawing_protected_nodes(p: etree._Element) -> bool:
    return any(p.find(f".//{tag}") is not None for tag in NON_DRAWING_PROTECTED_TAGS)


def _has_protected_nodes(p: etree._Element) -> bool:
    return any(p.find(f".//{tag}") is not None for tag in PROTECTED_TAGS)


def parse_markup(markup: str) -> tuple[RunSegment, ...]:
    """Parse inline markup (<b>, <i>, <hl:color>, ^{...}, _{...}) into flat run segments."""
    segments: list[RunSegment] = []
    bold_depth = 0
    italic_depth = 0
    va_stack: list[str] = []
    hl_stack: list[str] = []
    pos = 0

    def _emit(chunk: str) -> None:
        if not chunk:
            return
        cur_va = next(reversed(va_stack), None)
        cur_hl = next(reversed(hl_stack), None)
        segments.append(
            RunSegment(
                text=chunk,
                bold=bold_depth > 0,
                italic=italic_depth > 0,
                vert_align=cur_va,
                highlight=cur_hl,
            )
        )

    for tok_match in MARKUP_TOKEN_RE.finditer(markup):
        _emit(markup[pos : tok_match.start()])
        tok = tok_match.group(0)
        if tok == "<b>":
            bold_depth += 1
        elif tok == "</b>":
            if bold_depth == 0:
                raise ValueError(f"Unmatched </b> in markup: {markup!r}")
            bold_depth -= 1
        elif tok == "<i>":
            italic_depth += 1
        elif tok == "</i>":
            if italic_depth == 0:
                raise ValueError(f"Unmatched </i> in markup: {markup!r}")
            italic_depth -= 1
        elif tok.startswith("<hl:"):
            hl_color = tok_match.group(1)
            if hl_color is None or hl_color not in VALID_HIGHLIGHT_COLORS:
                raise ValueError(
                    f"Unsupported highlight color {hl_color!r} in markup: {markup!r}"
                )
            hl_stack.append(hl_color)
        elif tok == "</hl>":
            if not hl_stack:
                raise ValueError(f"Unmatched </hl> in markup: {markup!r}")
            hl_stack.pop()
        elif tok == "^{":
            va_stack.append("superscript")
        elif tok == "_{":
            va_stack.append("subscript")
        elif tok == "}":
            if va_stack:
                va_stack.pop()
            else:
                _emit("}")
        pos = tok_match.end()

    _emit(markup[pos:])
    if bold_depth != 0 or italic_depth != 0 or va_stack or hl_stack:
        raise ValueError(
            f"Unclosed markup tags (bold={bold_depth}, italic={italic_depth}, "
            f"va={va_stack}, hl={hl_stack}) in: {markup!r}"
        )
    return tuple(segments)


def _base_rpr(
    p: etree._Element,
    *,
    strip_bold: bool = False,
    strip_italic: bool = False,
) -> etree._Element:
    del strip_bold, strip_italic
    chosen: etree._Element | None = None
    for run in p.findall(f"{W}r"):
        rpr = run.find(f"{W}rPr")
        if rpr is not None and rpr.find(f"{W}vertAlign") is None:
            chosen = rpr
            break

    out = copy.deepcopy(chosen) if chosen is not None else etree.Element(f"{W}rPr")
    for tag in (
        "vertAlign",
        "highlight",
        "shd",
        "color",
        "rFonts",
        "rStyle",
        "u",
        "b",
        "bCs",
        "i",
        "iCs",
        "caps",
        "smallCaps",
    ):
        for el in list(out.findall(f"{W}{tag}")):
            out.remove(el)
    return out


def _make_run(seg: RunSegment, base_rpr: etree._Element) -> etree._Element:
    run = etree.Element(f"{W}r")
    rpr = copy.deepcopy(base_rpr)
    if seg.vert_align is not None:
        va_el = etree.SubElement(rpr, f"{W}vertAlign")
        va_el.set(f"{W}val", seg.vert_align)
    if seg.bold:
        if rpr.find(f"{W}b") is None:
            etree.SubElement(rpr, f"{W}b")
        if rpr.find(f"{W}bCs") is None:
            etree.SubElement(rpr, f"{W}bCs")
    if seg.italic:
        if rpr.find(f"{W}i") is None:
            etree.SubElement(rpr, f"{W}i")
        if rpr.find(f"{W}iCs") is None:
            etree.SubElement(rpr, f"{W}iCs")
    if seg.highlight is not None:
        hl_el = etree.SubElement(rpr, f"{W}highlight")
        hl_el.set(f"{W}val", seg.highlight)
    if len(rpr) > 0:
        run.append(rpr)
    parts = seg.text.split("\t")
    for idx, chunk in enumerate(parts):
        if idx > 0:
            etree.SubElement(run, f"{W}tab")
        if chunk:
            t_el = etree.SubElement(run, f"{W}t")
            t_el.set(XML_SPACE, "preserve")
            t_el.text = chunk
    return run


def _replace_paragraph(
    p: etree._Element,
    markup: str,
    *,
    strip_bold_base: bool = False,
    strip_italic_base: bool = False,
) -> list[str]:
    if _has_protected_nodes(p):
        raise ProtectedNodeError(
            "Refusing to replace paragraph containing oMath, OLE object, or drawing."
        )
    removed_rids: list[str] = []
    for hl in p.findall(f"{W}hyperlink"):
        rid = hl.get(f"{R}id")
        if rid:
            removed_rids.append(rid)

    segments = parse_markup(markup)
    base_rpr = _base_rpr(p, strip_bold=strip_bold_base, strip_italic=strip_italic_base)
    ppr = p.find(f"{W}pPr")
    preserved = [
        child
        for child in list(p)
        if child.tag
        in (
            f"{W}bookmarkStart",
            f"{W}bookmarkEnd",
            f"{W}commentRangeStart",
            f"{W}commentRangeEnd",
        )
        or (child.tag == f"{W}r" and child.find(f"{W}commentReference") is not None)
    ]
    for child in list(p):
        p.remove(child)
    if ppr is not None:
        p.append(ppr)

    end_tags = {f"{W}commentRangeEnd"}
    for el in preserved:
        if el.tag not in end_tags and el.find(f"{W}commentReference") is None:
            p.append(el)
    for seg in segments:
        p.append(_make_run(seg, base_rpr))
    for el in preserved:
        if el.tag in end_tags or el.find(f"{W}commentReference") is not None:
            p.append(el)
    return removed_rids


def _is_plain_text_run(el: etree._Element) -> bool:
    if el.tag != f"{W}r":
        return False
    if el.find(f"{W}t") is None:
        return False
    if el.find(f"{W}commentReference") is not None or el.find(f"{W}sym") is not None:
        return False
    return not _has_protected_nodes(el)


def _collect_text_segments(p: etree._Element) -> list[list[etree._Element]]:
    segments: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    for child in p:
        if child.tag == f"{W}proofErr":
            continue
        if _is_plain_text_run(child):
            current.extend(child.findall(f"{W}t"))
        elif current:
            segments.append(current)
            current = []
    if current:
        segments.append(current)
    return segments


def _mutate_run_rpr(
    run_el: etree._Element,
    *,
    clear_vert_align: bool,
    set_bold: bool | None,
    set_italic: bool | None,
) -> None:
    if not clear_vert_align and set_bold is None and set_italic is None:
        return
    rpr = run_el.find(f"{W}rPr")
    if rpr is None:
        rpr = etree.Element(f"{W}rPr")
        run_el.insert(0, rpr)
    if clear_vert_align:
        for el in list(rpr.findall(f"{W}vertAlign")):
            rpr.remove(el)
    if set_bold is not None:
        for tag in ("b", "bCs"):
            for el in list(rpr.findall(f"{W}{tag}")):
                rpr.remove(el)
            if set_bold:
                etree.SubElement(rpr, f"{W}{tag}")
    if set_italic is not None:
        for tag in ("i", "iCs"):
            for el in list(rpr.findall(f"{W}{tag}")):
                rpr.remove(el)
            if set_italic:
                etree.SubElement(rpr, f"{W}{tag}")


def _replace_in_segment(
    t_nodes: list[etree._Element],
    rep: SubstringReplacement,
) -> int:
    spans: list[TextSpan] = []
    cursor = 0
    parts: list[str] = []
    for t_el in t_nodes:
        txt = t_el.text or ""
        spans.append(TextSpan(element=t_el, start=cursor, end=cursor + len(txt)))
        parts.append(txt)
        cursor += len(txt)

    seg_text = "".join(parts)
    matches = list(re.finditer(re.escape(rep.old), seg_text))
    if not matches:
        return 0

    has_rpr_mod = (
        rep.clear_vert_align
        or rep.set_bold is not None
        or rep.set_italic is not None
    )

    for m in reversed(matches):
        m_start = m.start()
        m_end = m.end()
        overlapping = [sp for sp in spans if sp.end > m_start and sp.start < m_end]
        if not overlapping:
            continue
        first_sp = next(iter(overlapping))
        last_sp = next(reversed(overlapping))
        if first_sp is last_sp:
            cur = first_sp.element.text or ""
            rel_s = m_start - first_sp.start
            rel_e = m_end - first_sp.start
            prefix_txt = cur[:rel_s]
            suffix_txt = cur[rel_e:]
            run_el = first_sp.element.getparent()
            if (
                has_rpr_mod
                and run_el is not None
                and run_el.tag == f"{W}r"
                and (prefix_txt or suffix_txt)
            ):
                p_parent = run_el.getparent()
                if p_parent is not None:
                    run_idx = list(p_parent).index(run_el)
                    if suffix_txt:
                        after_run = copy.deepcopy(run_el)
                        after_t = after_run.find(f"{W}t")
                        if after_t is not None:
                            after_t.text = suffix_txt
                            after_t.set(XML_SPACE, "preserve")
                        p_parent.insert(run_idx + 1, after_run)
                    if prefix_txt:
                        mid_run = copy.deepcopy(run_el)
                        mid_t = mid_run.find(f"{W}t")
                        if mid_t is not None:
                            mid_t.text = rep.new
                            mid_t.set(XML_SPACE, "preserve")
                        _mutate_run_rpr(
                            mid_run,
                            clear_vert_align=rep.clear_vert_align,
                            set_bold=rep.set_bold,
                            set_italic=rep.set_italic,
                        )
                        first_sp.element.text = prefix_txt
                        first_sp.element.set(XML_SPACE, "preserve")
                        p_parent.insert(run_idx + 1, mid_run)
                    else:
                        first_sp.element.text = rep.new
                        first_sp.element.set(XML_SPACE, "preserve")
                        _mutate_run_rpr(
                            run_el,
                            clear_vert_align=rep.clear_vert_align,
                            set_bold=rep.set_bold,
                            set_italic=rep.set_italic,
                        )
                    continue
            first_sp.element.text = prefix_txt + rep.new + suffix_txt
            first_sp.element.set(XML_SPACE, "preserve")
            if has_rpr_mod and run_el is not None and run_el.tag == f"{W}r":
                _mutate_run_rpr(
                    run_el,
                    clear_vert_align=rep.clear_vert_align,
                    set_bold=rep.set_bold,
                    set_italic=rep.set_italic,
                )
        else:
            first_cur = first_sp.element.text or ""
            first_sp.element.text = first_cur[: m_start - first_sp.start] + rep.new
            first_sp.element.set(XML_SPACE, "preserve")
            last_cur = last_sp.element.text or ""
            last_sp.element.text = last_cur[m_end - last_sp.start :]
            last_sp.element.set(XML_SPACE, "preserve")
            for mid in overlapping:
                if mid is not first_sp and mid is not last_sp:
                    mid.element.text = ""
            if has_rpr_mod:
                for sp in overlapping:
                    r_el = sp.element.getparent()
                    if r_el is not None and r_el.tag == f"{W}r":
                        _mutate_run_rpr(
                            r_el,
                            clear_vert_align=rep.clear_vert_align,
                            set_bold=rep.set_bold,
                            set_italic=rep.set_italic,
                        )
    return len(matches)


def _apply_substring_replacements(
    p: etree._Element,
    replacements: tuple[SubstringReplacement, ...],
    *,
    edit_id: str,
    p_idx: int,
) -> int:
    total_all = 0
    for rep in replacements:
        segments = _collect_text_segments(p)
        replaced = 0
        for seg_nodes in segments:
            replaced += _replace_in_segment(seg_nodes, rep)
        if replaced == 0:
            raise AnchorMatchError(
                f"Edit {edit_id} @ p#{p_idx}: substring {rep.old!r} not found."
            )
        if rep.expected_count is not None and replaced != rep.expected_count:
            raise AnchorMatchError(
                f"Edit {edit_id} @ p#{p_idx}: substring {rep.old!r} expected "
                f"{rep.expected_count} replacements, got {replaced}."
            )
        total_all += replaced
    return total_all


def _insert_paragraph_after(
    anchor_p: etree._Element,
    markup: str,
    *,
    strip_bold_base: bool = False,
    strip_italic_base: bool = False,
) -> etree._Element:
    parent = anchor_p.getparent()
    if parent is None:
        raise DocxPatchError("Anchor paragraph has no parent element.")
    segments = parse_markup(markup)
    base_rpr = _base_rpr(
        anchor_p, strip_bold=strip_bold_base, strip_italic=strip_italic_base
    )
    new_p = etree.Element(f"{W}p")
    anchor_ppr = anchor_p.find(f"{W}pPr")
    if anchor_ppr is not None:
        new_p.append(copy.deepcopy(anchor_ppr))
    for seg in segments:
        new_p.append(_make_run(seg, base_rpr))
    insert_idx = list(parent).index(anchor_p) + 1
    parent.insert(insert_idx, new_p)
    return new_p


def _detect_printable_width_dxa(doc_root: etree._Element) -> int:
    sect = doc_root.find(f".//{W}sectPr")
    if sect is None:
        return DEFAULT_TABLE_WIDTH_DXA
    pg_sz = sect.find(f"{W}pgSz")
    pg_mar = sect.find(f"{W}pgMar")
    if pg_sz is None or pg_mar is None:
        return DEFAULT_TABLE_WIDTH_DXA
    w_str = pg_sz.get(f"{W}w", "")
    l_str = pg_mar.get(f"{W}left", "")
    r_str = pg_mar.get(f"{W}right", "")
    if w_str.isdigit() and l_str.isdigit() and r_str.isdigit():
        width = int(w_str) - int(l_str) - int(r_str)
        if width > 0:
            return width
    return DEFAULT_TABLE_WIDTH_DXA


def _resolve_col_widths(
    ncols: int,
    requested: tuple[int, ...],
    printable_width: int,
) -> tuple[int, ...]:
    if requested:
        return requested
    base = printable_width // ncols
    rem = printable_width % ncols
    return tuple(base + (1 if idx < rem else 0) for idx in range(ncols))


def _make_table_run(
    seg: RunSegment,
    *,
    font_name: str,
    sz_hp: str,
    cell_bold: bool,
) -> etree._Element:
    run = etree.Element(f"{W}r")
    rpr = etree.SubElement(run, f"{W}rPr")
    rf = etree.SubElement(rpr, f"{W}rFonts")
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(f"{W}{attr}", font_name)
    if cell_bold or seg.bold:
        etree.SubElement(rpr, f"{W}b")
        etree.SubElement(rpr, f"{W}bCs")
    if seg.italic:
        etree.SubElement(rpr, f"{W}i")
        etree.SubElement(rpr, f"{W}iCs")
    sz = etree.SubElement(rpr, f"{W}sz")
    sz.set(f"{W}val", sz_hp)
    sz_cs = etree.SubElement(rpr, f"{W}szCs")
    sz_cs.set(f"{W}val", sz_hp)
    if seg.vert_align is not None:
        va = etree.SubElement(rpr, f"{W}vertAlign")
        va.set(f"{W}val", seg.vert_align)
    t_el = etree.SubElement(run, f"{W}t")
    t_el.set(XML_SPACE, "preserve")
    t_el.text = seg.text
    return run


def _make_table_cell(
    cell: TableCellSpec,
    *,
    width_dxa: int,
    font_name: str,
    sz_hp: str,
) -> etree._Element:
    tc = etree.Element(f"{W}tc")
    tc_pr = etree.SubElement(tc, f"{W}tcPr")
    tc_w = etree.SubElement(tc_pr, f"{W}tcW")
    tc_w.set(f"{W}w", str(width_dxa))
    tc_w.set(f"{W}type", "dxa")
    if cell.col_span > 1:
        gs = etree.SubElement(tc_pr, f"{W}gridSpan")
        gs.set(f"{W}val", str(cell.col_span))
    if cell.v_merge is not None:
        vm = etree.SubElement(tc_pr, f"{W}vMerge")
        if cell.v_merge is TableVMerge.RESTART:
            vm.set(f"{W}val", "restart")
    va = etree.SubElement(tc_pr, f"{W}vAlign")
    va.set(f"{W}val", "center")

    p = etree.SubElement(tc, f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    sp = etree.SubElement(ppr, f"{W}spacing")
    sp.set(f"{W}before", "0")
    sp.set(f"{W}after", "0")
    sp.set(f"{W}line", "240")
    sp.set(f"{W}lineRule", "auto")
    jc = etree.SubElement(ppr, f"{W}jc")
    jc.set(f"{W}val", cell.align.value)

    for seg in parse_markup(cell.markup):
        p.append(
            _make_table_run(
                seg,
                font_name=font_name,
                sz_hp=sz_hp,
                cell_bold=cell.bold,
            )
        )
    return tc


def _build_table_element(
    table: TableSpec,
    *,
    printable_width: int,
) -> TableBuildOutcome:
    first_row = next(iter(table.headers), None)
    if first_row is None:
        first_row = next(iter(table.rows), None)
    if first_row is None:
        raise ValueError("Table must contain at least one header or data row.")
    ncols = sum(c.col_span for c in first_row)
    col_widths = _resolve_col_widths(ncols, table.col_widths_dxa, printable_width)
    sz_hp = str(round(table.font_size_pt * 2))

    tbl = etree.Element(f"{W}tbl")
    tbl_pr = etree.SubElement(tbl, f"{W}tblPr")
    tbl_w = etree.SubElement(tbl_pr, f"{W}tblW")
    tbl_w.set(f"{W}w", str(sum(col_widths)))
    tbl_w.set(f"{W}type", "dxa")

    jc = etree.SubElement(tbl_pr, f"{W}jc")
    jc.set(f"{W}val", "center")

    borders = etree.SubElement(tbl_pr, f"{W}tblBorders")
    if table.borders is TableBorderStyle.GRID:
        border_cfg = {
            "top": ("single", "4"),
            "left": ("single", "4"),
            "bottom": ("single", "4"),
            "right": ("single", "4"),
            "insideH": ("single", "4"),
            "insideV": ("single", "4"),
        }
    else:
        border_cfg = {
            "top": ("single", "6"),
            "left": ("none", "0"),
            "bottom": ("single", "6"),
            "right": ("none", "0"),
            "insideH": ("single", "4"),
            "insideV": ("none", "0"),
        }
    for b_name, (b_val, b_sz) in border_cfg.items():
        b_el = etree.SubElement(borders, f"{W}{b_name}")
        b_el.set(f"{W}val", b_val)
        b_el.set(f"{W}sz", b_sz)
        b_el.set(f"{W}space", "0")
        b_el.set(f"{W}color", "auto")

    layout = etree.SubElement(tbl_pr, f"{W}tblLayout")
    layout.set(f"{W}type", "fixed")

    cell_mar = etree.SubElement(tbl_pr, f"{W}tblCellMar")
    for side, val in (
        ("top", "60"),
        ("left", "100"),
        ("bottom", "60"),
        ("right", "100"),
    ):
        m_el = etree.SubElement(cell_mar, f"{W}{side}")
        m_el.set(f"{W}w", val)
        m_el.set(f"{W}type", "dxa")

    grid = etree.SubElement(tbl, f"{W}tblGrid")
    for w_dxa in col_widths:
        gc = etree.SubElement(grid, f"{W}gridCol")
        gc.set(f"{W}w", str(w_dxa))

    created_paras = 0
    for is_header, row_group in ((True, table.headers), (False, table.rows)):
        for row_cells in row_group:
            tr = etree.SubElement(tbl, f"{W}tr")
            tr_pr = etree.SubElement(tr, f"{W}trPr")
            etree.SubElement(tr_pr, f"{W}cantSplit")
            if is_header:
                etree.SubElement(tr_pr, f"{W}tblHeader")
            col_cursor = 0
            for cell in row_cells:
                span_w = sum(col_widths[col_cursor : col_cursor + cell.col_span])
                col_cursor += cell.col_span
                tr.append(
                    _make_table_cell(
                        cell,
                        width_dxa=span_w,
                        font_name=table.font_name,
                        sz_hp=sz_hp,
                    )
                )
                created_paras += 1

    return TableBuildOutcome(table=tbl, created_paragraphs=created_paras)


def _build_table_note_paragraph(table: TableSpec) -> etree._Element:
    if table.note is None:
        raise ValueError("Table note cannot be None when building note paragraph.")
    sz_hp = str(round(table.font_size_pt * 2))
    p = etree.Element(f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    sp = etree.SubElement(ppr, f"{W}spacing")
    sp.set(f"{W}before", "80")
    sp.set(f"{W}after", "120")
    sp.set(f"{W}line", "240")
    sp.set(f"{W}lineRule", "auto")
    for seg in parse_markup(table.note):
        p.append(
            _make_table_run(
                seg,
                font_name=table.font_name,
                sz_hp=sz_hp,
                cell_bold=False,
            )
        )
    return p


def _insert_table_after(
    anchor_p: etree._Element,
    table: TableSpec,
    *,
    printable_width: int,
) -> TableBuildOutcome:
    parent = anchor_p.getparent()
    if parent is None:
        raise DocxPatchError("Anchor paragraph has no parent element.")
    built = _build_table_element(table, printable_width=printable_width)
    created_paras = built.created_paragraphs
    insert_idx = list(parent).index(anchor_p) + 1
    parent.insert(insert_idx, built.table)
    if table.note is not None:
        parent.insert(insert_idx + 1, _build_table_note_paragraph(table))
        created_paras += 1
    return TableBuildOutcome(table=built.table, created_paragraphs=created_paras)


def _replace_paragraph_with_table(
    target_p: etree._Element,
    table: TableSpec,
    *,
    printable_width: int,
    allow_drawing_replacement: bool,
) -> TableBuildOutcome:
    if _has_non_drawing_protected_nodes(target_p):
        raise ProtectedNodeError(
            "Refusing to replace paragraph containing oMath or OLE object."
        )
    if _has_drawing_nodes(target_p) and not allow_drawing_replacement:
        raise ProtectedNodeError(
            "Refusing to replace paragraph containing drawing/pict without "
            "allow_drawing_replacement=True."
        )
    parent = target_p.getparent()
    if parent is None:
        raise DocxPatchError("Target paragraph has no parent element.")

    removed_rids: list[str] = []
    for hl in target_p.findall(f"{W}hyperlink"):
        rid = hl.get(f"{R}id")
        if rid:
            removed_rids.append(rid)

    drawings_cnt = len(target_p.findall(f".//{W}drawing"))
    built = _build_table_element(table, printable_width=printable_width)
    created_paras = built.created_paragraphs
    insert_idx = list(parent).index(target_p)
    parent.remove(target_p)
    parent.insert(insert_idx, built.table)
    if table.note is not None:
        parent.insert(insert_idx + 1, _build_table_note_paragraph(table))
        created_paras += 1
    return TableBuildOutcome(
        table=built.table,
        created_paragraphs=created_paras,
        removed_rids=tuple(removed_rids),
        drawings_removed=drawings_cnt,
    )


def _remove_paragraph_comments(
    p: etree._Element,
    comments_root: etree._Element,
) -> int:
    comment_ids: set[str] = set()
    for child in list(p):
        if child.tag in (f"{W}commentRangeStart", f"{W}commentRangeEnd"):
            cid = child.get(f"{W}id")
            if cid is not None:
                comment_ids.add(cid)
            p.remove(child)
        elif child.tag == f"{W}r":
            cref = child.find(f"{W}commentReference")
            if cref is not None:
                cid = cref.get(f"{W}id")
                if cid is not None:
                    comment_ids.add(cid)
                p.remove(child)

    removed = 0
    for c_el in list(comments_root.findall(f"{W}comment")):
        if c_el.get(f"{W}id") in comment_ids:
            comments_root.remove(c_el)
            removed += 1
    return removed


def _attach_table_comment(
    tbl_el: etree._Element,
    comments_root: etree._Element,
    *,
    comment_id: int,
    comment_text: str,
    author: str,
    initials: str,
    timestamp_iso: str,
) -> bool:
    first_cell_p = tbl_el.find(f".//{W}tc/{W}p")
    if first_cell_p is None:
        return False
    _attach_comment(
        first_cell_p,
        comments_root,
        comment_id=comment_id,
        comment_text=comment_text,
        author=author,
        initials=initials,
        timestamp_iso=timestamp_iso,
    )
    return True


def _attach_comment(
    p: etree._Element,
    comments_root: etree._Element,
    *,
    comment_id: int,
    comment_text: str,
    author: str,
    initials: str,
    timestamp_iso: str,
) -> None:
    ppr = p.find(f"{W}pPr")
    insert_idx = list(p).index(ppr) + 1 if ppr is not None else 0
    c_start = etree.Element(f"{W}commentRangeStart")
    c_start.set(f"{W}id", str(comment_id))
    p.insert(insert_idx, c_start)

    c_end = etree.SubElement(p, f"{W}commentRangeEnd")
    c_end.set(f"{W}id", str(comment_id))

    ref_run = etree.SubElement(p, f"{W}r")
    ref_rpr = etree.SubElement(ref_run, f"{W}rPr")
    ref_style = etree.SubElement(ref_rpr, f"{W}rStyle")
    ref_style.set(f"{W}val", "CommentReference")
    c_ref = etree.SubElement(ref_run, f"{W}commentReference")
    c_ref.set(f"{W}id", str(comment_id))

    c_el = etree.SubElement(comments_root, f"{W}comment")
    c_el.set(f"{W}id", str(comment_id))
    c_el.set(f"{W}author", author)
    c_el.set(f"{W}date", timestamp_iso)
    c_el.set(f"{W}initials", initials)
    cp = etree.SubElement(c_el, f"{W}p")
    cr = etree.SubElement(cp, f"{W}r")
    ct = etree.SubElement(cr, f"{W}t")
    ct.set(XML_SPACE, "preserve")
    ct.text = comment_text


def _read_png_dimensions(data: bytes) -> ImageDimensions | None:
    if len(data) < PNG_MIN_IHDR_BYTES or not data.startswith(PNG_SIGNATURE):
        return None
    width = int.from_bytes(data[PNG_WIDTH_START:PNG_WIDTH_END], "big")
    height = int.from_bytes(data[PNG_WIDTH_END:PNG_HEIGHT_END], "big")
    if width <= 0 or height <= 0:
        return None
    return ImageDimensions(width=width, height=height)


def _read_tiff_dimensions(data: bytes) -> ImageDimensions | None:
    if len(data) < 8:
        return None
    byte_order_tag = data[:2]
    endian: Literal["little", "big"]
    if byte_order_tag == b"II":
        endian = "little"
    elif byte_order_tag == b"MM":
        endian = "big"
    else:
        return None
    if int.from_bytes(data[2:4], endian) != TIFF_MAGIC:
        return None
    ifd_offset = int.from_bytes(data[4:8], endian)
    if ifd_offset < 8 or ifd_offset + 2 > len(data):
        return None
    num_entries = int.from_bytes(data[ifd_offset : ifd_offset + 2], endian)
    width: int | None = None
    height: int | None = None
    for idx in range(num_entries):
        entry_off = ifd_offset + 2 + idx * 12
        if entry_off + 12 > len(data):
            break
        tag = int.from_bytes(data[entry_off : entry_off + 2], endian)
        field_type = int.from_bytes(data[entry_off + 2 : entry_off + 4], endian)
        val_slice = data[entry_off + 8 : entry_off + 12]
        if field_type == TIFF_TYPE_SHORT:
            val = int.from_bytes(val_slice[:2], endian)
        elif field_type == TIFF_TYPE_LONG:
            val = int.from_bytes(val_slice, endian)
        else:
            continue
        if tag == TIFF_TAG_WIDTH:
            width = val
        elif tag == TIFF_TAG_HEIGHT:
            height = val
    if width is not None and height is not None and width > 0 and height > 0:
        return ImageDimensions(width=width, height=height)
    return None


def _read_jpeg_dimensions(data: bytes) -> ImageDimensions | None:
    if len(data) < 4 or not data.startswith(b"\xff\xd8"):
        return None
    pos = 2
    while pos + 4 <= len(data):
        if data[pos : pos + 1] != b"\xff":
            break
        while pos < len(data) and data[pos : pos + 1] == b"\xff":
            pos += 1
        if pos >= len(data):
            break
        marker = int.from_bytes(data[pos : pos + 1], "big")
        pos += 1
        if marker in (0xD9, 0xDA):
            break
        if marker == 0x01 or (0xD0 <= marker <= 0xD7):
            continue
        if pos + 2 > len(data):
            break
        seg_len = int.from_bytes(data[pos : pos + 2], "big")
        if seg_len < 2 or pos + seg_len > len(data):
            break
        if marker in JPEG_SOF_MARKERS and seg_len >= 7:
            height = int.from_bytes(data[pos + 3 : pos + 5], "big")
            width = int.from_bytes(data[pos + 5 : pos + 7], "big")
            if width > 0 and height > 0:
                return ImageDimensions(width=width, height=height)
            return None
        pos += seg_len
    return None


def _read_image_dimensions(data: bytes) -> ImageDimensions | None:
    return (
        _read_png_dimensions(data)
        or _read_tiff_dimensions(data)
        or _read_jpeg_dimensions(data)
    )


def _extract_drawing_rids(p: etree._Element) -> tuple[str, ...]:
    rids: list[str] = []
    for blip in p.iter(f"{A}blip"):
        rid = blip.get(f"{R}embed")
        if rid and rid not in rids:
            rids.append(rid)
    for svg_blip in p.iter(f"{ASVG}svgBlip"):
        rid = svg_blip.get(f"{R}embed")
        label = f"{rid}(svg)" if rid else ""
        if label and label not in rids:
            rids.append(label)
    return tuple(rids)


def _next_relationship_id(rels_root: etree._Element) -> str:
    rid_nums: list[int] = []
    for el in rels_root.findall(f"{REL}Relationship"):
        m = re.match(r"^rId(\d+)$", el.get("Id", ""))
        if m:
            rid_nums.append(int(m.group(1)))
    return f"rId{(max(rid_nums) + 1) if rid_nums else 1}"


def _ensure_content_type_default(ct_root: etree._Element, ext: str) -> None:
    ext_clean = ext.lstrip(".").lower()
    content_type = IMAGE_CONTENT_TYPES.get(ext_clean)
    if content_type is None:
        return
    if any(
        el.get("Extension", "").lower() == ext_clean
        for el in ct_root.findall(f"{CT}Default")
    ):
        return
    default_el = etree.SubElement(ct_root, f"{CT}Default")
    default_el.set("Extension", ext_clean)
    default_el.set("ContentType", content_type)


def _update_drawing_aspect_ratio(
    p: etree._Element,
    dims: ImageDimensions | None,
    *,
    target_width_cm: float | None = None,
) -> None:
    target_cx_emu = (
        round(target_width_cm * EMU_PER_CM)
        if target_width_cm is not None
        else None
    )
    for drawing in p.iter(f"{W}drawing"):
        for ext_el in drawing.iter(f"{WP}extent"):
            cx_raw = ext_el.get("cx", "")
            cx_val = (
                target_cx_emu
                if target_cx_emu is not None
                else (int(cx_raw) if cx_raw.isdigit() and int(cx_raw) > 0 else None)
            )
            if cx_val is not None:
                ext_el.set("cx", str(cx_val))
                if dims is not None:
                    new_cy = round(cx_val * dims.height / dims.width)
                    ext_el.set("cy", str(max(1, new_cy)))
        for sp_pr in drawing.iter(f"{PIC}spPr"):
            for ext_el in sp_pr.iter(f"{A}ext"):
                cx_raw = ext_el.get("cx", "")
                cx_val = (
                    target_cx_emu
                    if target_cx_emu is not None
                    else (int(cx_raw) if cx_raw.isdigit() and int(cx_raw) > 0 else None)
                )
                if cx_val is not None:
                    ext_el.set("cx", str(cx_val))
                    if dims is not None:
                        new_cy = round(cx_val * dims.height / dims.width)
                        ext_el.set("cy", str(max(1, new_cy)))


def _replace_blip_target(
    blip_el: etree._Element,
    *,
    tag_for_count: str,
    doc_root: etree._Element,
    rels_root: etree._Element,
    ct_root: etree._Element,
    data: bytes,
    norm_ext: str,
    edit_id: str,
    p_idx: int,
) -> MediaWrite:
    old_rid = blip_el.get(f"{R}embed")
    if not old_rid:
        raise AnchorMatchError(
            f"Edit {edit_id} @ p#{p_idx}: drawing blip has empty r:embed."
        )
    rel_el = next(
        (
            el
            for el in rels_root.findall(f"{REL}Relationship")
            if el.get("Id") == old_rid
        ),
        None,
    )
    if rel_el is None:
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{p_idx}: relationship {old_rid!r} not found."
        )
    old_target = rel_el.get("Target", "")
    if not old_target:
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{p_idx}: relationship {old_rid!r} has empty Target."
        )
    old_ext = Path(old_target).suffix.lower()
    total_uses = sum(
        1 for el in doc_root.iter(tag_for_count) if el.get(f"{R}embed") == old_rid
    )
    if total_uses == 1 and old_ext == norm_ext:
        archive_path = (
            old_target.lstrip("/")
            if old_target.startswith("/")
            else f"word/{old_target}"
        )
    else:
        new_rid = _next_relationship_id(rels_root)
        new_rel_target = f"media/replaced_{new_rid}{norm_ext}"
        archive_path = f"word/{new_rel_target}"
        new_rel = etree.SubElement(rels_root, f"{REL}Relationship")
        new_rel.set("Id", new_rid)
        new_rel.set("Type", IMAGE_REL_TYPE)
        new_rel.set("Target", new_rel_target)
        blip_el.set(f"{R}embed", new_rid)
        _ensure_content_type_default(ct_root, norm_ext)
    return MediaWrite(archive_path=archive_path, data=data)


def _strip_svg_blips(blip: etree._Element) -> None:
    ext_lst = blip.find(f"{A}extLst")
    if ext_lst is None:
        return
    for ext_el in list(ext_lst.findall(f"{A}ext")):
        if ext_el.find(f"{ASVG}svgBlip") is not None:
            ext_lst.remove(ext_el)
    if len(ext_lst) == 0:
        blip.remove(ext_lst)


@dataclass(frozen=True)
class MediaReplaceOutcome:
    writes: tuple[MediaWrite, ...]
    removed_rids: tuple[str, ...] = ()
    drawings_added: int = 0
    ole_objects_removed: int = 0


def _next_docpr_id(doc_root: etree._Element) -> str:
    max_id = 0
    for el in doc_root.iter(f"{WP}docPr"):
        raw = el.get("id", "")
        if raw.isdigit():
            max_id = max(max_id, int(raw))
    return str(max_id + 1)


def _extract_object_extent_emu(
    obj_el: etree._Element,
    dims: ImageDimensions | None,
    *,
    target_width_cm: float | None,
) -> tuple[int, int]:
    cx_emu: int | None = (
        round(target_width_cm * EMU_PER_CM)
        if target_width_cm is not None
        else None
    )
    cy_emu: int | None = None
    for el in obj_el.iter():
        if etree.QName(el).localname == "shape":
            style = el.get("style", "")
            w_m = re.search(r"width:\s*([0-9.]+)pt", style)
            h_m = re.search(r"height:\s*([0-9.]+)pt", style)
            if cx_emu is None and w_m is not None:
                cx_emu = round(float(w_m.group(1)) * EMU_PER_PT)
            if h_m is not None:
                cy_emu = round(float(h_m.group(1)) * EMU_PER_PT)
            break
    if cx_emu is None:
        cx_emu = DEFAULT_OBJECT_WIDTH_EMU
    if dims is not None:
        cy_emu = max(1, round(cx_emu * dims.height / dims.width))
    elif cy_emu is None:
        cy_emu = cx_emu
    return cx_emu, cy_emu


def _build_inline_drawing(
    *,
    embed_rid: str,
    cx_emu: int,
    cy_emu: int,
    docpr_id: str,
) -> etree._Element:
    nsmap = {"wp": WP_NS, "a": A_NS, "pic": PIC_NS, "r": R_NS}
    drawing = etree.Element(f"{W}drawing", nsmap=nsmap)
    inline = etree.SubElement(drawing, f"{WP}inline")
    for attr in ("distT", "distB", "distL", "distR"):
        inline.set(attr, "0")
    ext = etree.SubElement(inline, f"{WP}extent")
    ext.set("cx", str(cx_emu))
    ext.set("cy", str(cy_emu))
    eff = etree.SubElement(inline, f"{WP}effectExtent")
    for attr in ("l", "t", "r", "b"):
        eff.set(attr, "0")
    doc_pr = etree.SubElement(inline, f"{WP}docPr")
    doc_pr.set("id", docpr_id)
    doc_pr.set("name", f"Picture {docpr_id}")
    c_nv_gf = etree.SubElement(inline, f"{WP}cNvGraphicFramePr")
    gf_locks = etree.SubElement(c_nv_gf, f"{A}graphicFrameLocks")
    gf_locks.set("noChangeAspect", "1")
    graphic = etree.SubElement(inline, f"{A}graphic")
    g_data = etree.SubElement(graphic, f"{A}graphicData")
    g_data.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture")
    pic = etree.SubElement(g_data, f"{PIC}pic")
    nv_pic = etree.SubElement(pic, f"{PIC}nvPicPr")
    c_nv_pr = etree.SubElement(nv_pic, f"{PIC}cNvPr")
    c_nv_pr.set("id", "0")
    c_nv_pr.set("name", f"Picture {docpr_id}")
    c_nv_pic_pr = etree.SubElement(nv_pic, f"{PIC}cNvPicPr")
    pic_locks = etree.SubElement(c_nv_pic_pr, f"{A}picLocks")
    pic_locks.set("noChangeAspect", "1")
    blip_fill = etree.SubElement(pic, f"{PIC}blipFill")
    blip = etree.SubElement(blip_fill, f"{A}blip")
    blip.set(f"{R}embed", embed_rid)
    stretch = etree.SubElement(blip_fill, f"{A}stretch")
    etree.SubElement(stretch, f"{A}fillRect")
    sp_pr = etree.SubElement(pic, f"{PIC}spPr")
    xfrm = etree.SubElement(sp_pr, f"{A}xfrm")
    off = etree.SubElement(xfrm, f"{A}off")
    off.set("x", "0")
    off.set("y", "0")
    a_ext = etree.SubElement(xfrm, f"{A}ext")
    a_ext.set("cx", str(cx_emu))
    a_ext.set("cy", str(cy_emu))
    prst_geom = etree.SubElement(sp_pr, f"{A}prstGeom")
    prst_geom.set("prst", "rect")
    etree.SubElement(prst_geom, f"{A}avLst")
    return drawing


def _replace_object_with_drawing(
    p: etree._Element,
    *,
    doc_root: etree._Element,
    rels_root: etree._Element,
    ct_root: etree._Element,
    media_in: MediaInput,
    target_width_cm: float | None,
    edit_id: str,
    p_idx: int,
) -> MediaReplaceOutcome:
    objs = list(p.iter(f"{W}object"))
    if len(objs) != 1:
        raise AnchorMatchError(
            f"Edit {edit_id} @ p#{p_idx}: allow_object_to_drawing requires "
            f"exactly 1 <w:object>, found {len(objs)}."
        )
    obj = next(iter(objs))
    parent_run = obj.getparent()
    if parent_run is None or parent_run.tag != f"{W}r":
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{p_idx}: <w:object> parent must be <w:r>."
        )

    removed_rids: list[str] = []
    for el in obj.iter():
        if etree.QName(el).localname in ("imagedata", "OLEObject"):
            rid = el.get(f"{R}id")
            if rid and rid not in removed_rids:
                removed_rids.append(rid)

    norm_ext = f".{media_in.extension.lstrip('.').lower()}"
    new_rid = _next_relationship_id(rels_root)
    new_rel_target = f"media/replaced_{new_rid}{norm_ext}"
    new_rel = etree.SubElement(rels_root, f"{REL}Relationship")
    new_rel.set("Id", new_rid)
    new_rel.set("Type", IMAGE_REL_TYPE)
    new_rel.set("Target", new_rel_target)
    _ensure_content_type_default(ct_root, norm_ext)

    dims = _read_image_dimensions(media_in.data)
    cx_emu, cy_emu = _extract_object_extent_emu(  # noqa: PU001
        obj, dims, target_width_cm=target_width_cm
    )
    drawing = _build_inline_drawing(
        embed_rid=new_rid,
        cx_emu=cx_emu,
        cy_emu=cy_emu,
        docpr_id=_next_docpr_id(doc_root),
    )
    obj_idx = list(parent_run).index(obj)
    parent_run.remove(obj)
    parent_run.insert(obj_idx, drawing)

    return MediaReplaceOutcome(
        writes=(MediaWrite(archive_path=f"word/{new_rel_target}", data=media_in.data),),
        removed_rids=tuple(removed_rids),
        drawings_added=1,
        ole_objects_removed=1,
    )


def _replace_paragraph_media(
    p: etree._Element,
    *,
    doc_root: etree._Element,
    rels_root: etree._Element,
    ct_root: etree._Element,
    media_in: MediaInput,
    preserve_aspect_ratio: bool,
    target_width_cm: float | None,
    clear_src_rect: bool,
    clear_pic_descr: bool,
    allow_object_to_drawing: bool,
    edit_id: str,
    p_idx: int,
) -> MediaReplaceOutcome:
    blips = [
        el for el in p.iter(f"{A}blip") if el.get(f"{R}embed") is not None
    ]
    if len(blips) == 0 and allow_object_to_drawing and p.find(f".//{W}object") is not None:
        return _replace_object_with_drawing(
            p,
            doc_root=doc_root,
            rels_root=rels_root,
            ct_root=ct_root,
            media_in=media_in,
            target_width_cm=target_width_cm,
            edit_id=edit_id,
            p_idx=p_idx,
        )
    if len(blips) != 1:
        raise AnchorMatchError(
            f"Edit {edit_id} @ p#{p_idx}: replace_media requires exactly 1 "
            f"embedded drawing blip, found {len(blips)}."
        )
    blip = next(iter(blips))
    norm_ext = f".{media_in.extension.lstrip('.').lower()}"
    writes: list[MediaWrite] = [
        _replace_blip_target(
            blip,
            tag_for_count=f"{A}blip",
            doc_root=doc_root,
            rels_root=rels_root,
            ct_root=ct_root,
            data=media_in.data,
            norm_ext=norm_ext,
            edit_id=edit_id,
            p_idx=p_idx,
        )
    ]

    if media_in.svg_data is not None:
        existing_svg = blip.find(f".//{ASVG}svgBlip")
        if existing_svg is not None:
            writes.append(
                _replace_blip_target(
                    existing_svg,
                    tag_for_count=f"{ASVG}svgBlip",
                    doc_root=doc_root,
                    rels_root=rels_root,
                    ct_root=ct_root,
                    data=media_in.svg_data,
                    norm_ext=".svg",
                    edit_id=edit_id,
                    p_idx=p_idx,
                )
            )
        else:
            new_rid = _next_relationship_id(rels_root)
            new_rel_target = f"media/replaced_{new_rid}.svg"
            new_rel = etree.SubElement(rels_root, f"{REL}Relationship")
            new_rel.set("Id", new_rid)
            new_rel.set("Type", IMAGE_REL_TYPE)
            new_rel.set("Target", new_rel_target)
            _ensure_content_type_default(ct_root, ".svg")
            ext_lst = blip.find(f"{A}extLst")
            if ext_lst is None:
                ext_lst = etree.SubElement(blip, f"{A}extLst")
            ext_el = etree.SubElement(ext_lst, f"{A}ext")
            ext_el.set("uri", SVG_BLIP_EXT_URI)
            svg_blip = etree.SubElement(
                ext_el, f"{ASVG}svgBlip", nsmap={"asvg": ASVG_NS}
            )
            svg_blip.set(f"{R}embed", new_rid)
            writes.append(
                MediaWrite(archive_path=f"word/{new_rel_target}", data=media_in.svg_data)
            )
    else:
        _strip_svg_blips(blip)

    if clear_src_rect:
        for bf in list(p.iter(f"{PIC}blipFill")):
            for sr in list(bf.findall(f"{A}srcRect")):
                bf.remove(sr)

    if clear_pic_descr:
        for el in p.iter(f"{WP}docPr"):
            if "descr" in el.attrib:
                del el.attrib["descr"]
        for el in p.iter(f"{PIC}cNvPr"):
            if "descr" in el.attrib:
                del el.attrib["descr"]

    if preserve_aspect_ratio or target_width_cm is not None:
        dims = _read_image_dimensions(media_in.data) if preserve_aspect_ratio else None
        if dims is not None or target_width_cm is not None:
            _update_drawing_aspect_ratio(p, dims, target_width_cm=target_width_cm)

    return MediaReplaceOutcome(writes=tuple(writes))


def _format_ppr_signature(ppr: etree._Element | None) -> str:
    if ppr is None:
        return "pPr=NONE"
    st = ppr.find(f"{W}pStyle")
    jc = ppr.find(f"{W}jc")
    sp = ppr.find(f"{W}spacing")
    ind = ppr.find(f"{W}ind")
    parts = [
        f"style={st.get(f'{W}val') if st is not None else 'none'}",
        f"jc={jc.get(f'{W}val') if jc is not None else 'inh'}",
    ]
    if sp is not None:
        parts.append(
            f"sp(bef={sp.get(f'{W}before')},aft={sp.get(f'{W}after')},"
            f"line={sp.get(f'{W}line')})"
        )
    else:
        parts.append("sp=inh")
    if ind is not None:
        parts.append(
            f"ind(L={ind.get(f'{W}left')},first={ind.get(f'{W}firstLine')},"
            f"hang={ind.get(f'{W}hanging')})"
        )
    else:
        parts.append("ind=inh")
    return " ".join(parts)


def _is_flag_enabled(rpr: etree._Element, tag_name: str) -> bool:
    el = rpr.find(f"{W}{tag_name}")
    if el is None:
        return False
    val = el.get(f"{W}val")
    return val not in ("0", "false", "none")


def _format_rpr_signature(rpr: etree._Element | None) -> str:
    if rpr is None:
        return "rPr=NONE"
    rf = rpr.find(f"{W}rFonts")
    sz = rpr.find(f"{W}sz")
    va = rpr.find(f"{W}vertAlign")
    col = rpr.find(f"{W}color")
    font_str = (
        rf.get(f"{W}ascii")
        or rf.get(f"{W}hAnsi")
        or rf.get(f"{W}asciiTheme")
        or "noFontAttr"
        if rf is not None
        else "inhFont"
    )
    sz_str = sz.get(f"{W}val") if sz is not None else "inhSz"
    va_str = va.get(f"{W}val") if va is not None else "-"
    col_str = col.get(f"{W}val") if col is not None else "-"
    flags = (
        ("B" if _is_flag_enabled(rpr, "b") else "")
        + ("I" if _is_flag_enabled(rpr, "i") else "")
        + ("U" if _is_flag_enabled(rpr, "u") else "")
    ) or "-"
    return f"font={font_str} sz={sz_str} flags={flags} va={va_str} col={col_str}"


def _ensure_ppr(p: etree._Element) -> etree._Element:
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        ppr = etree.Element(f"{W}pPr")
        p.insert(0, ppr)
    return ppr


def _set_rfonts(rpr: etree._Element, font_name: str) -> None:
    rf = rpr.find(f"{W}rFonts")
    if rf is not None:
        cur_ascii = rf.get(f"{W}ascii")
        if cur_ascii in PRESERVED_MATH_FONTS:
            return
    else:
        rf = etree.SubElement(rpr, f"{W}rFonts")
    for attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
        if rf.get(f"{W}{attr}") is not None:
            del rf.attrib[f"{W}{attr}"]
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(f"{W}{attr}", font_name)


def _set_run_size_hp(rpr: etree._Element, sz_hp: str) -> None:
    for tag in ("sz", "szCs"):
        el = rpr.find(f"{W}{tag}")
        if el is None:
            el = etree.SubElement(rpr, f"{W}{tag}")
        el.set(f"{W}val", sz_hp)


def _set_bool_rpr_flag(
    rpr: etree._Element,
    tags: tuple[str, ...],
    *,
    enabled: bool,
) -> None:
    for tag in tags:
        for el in list(rpr.findall(f"{W}{tag}")):
            rpr.remove(el)
        if enabled:
            etree.SubElement(rpr, f"{W}{tag}")


def _apply_ppr_box_format(ppr: etree._Element, fmt: ParagraphFormatSpec) -> None:
    if fmt.align is not None:
        jc_el = ppr.find(f"{W}jc")
        if jc_el is None:
            jc_el = etree.SubElement(ppr, f"{W}jc")
        jc_el.set(f"{W}val", fmt.align)
    if (
        fmt.first_line_dxa is not None
        or fmt.left_dxa is not None
        or fmt.hanging_dxa is not None
    ):
        ind_el = ppr.find(f"{W}ind")
        if ind_el is None:
            ind_el = etree.SubElement(ppr, f"{W}ind")
        if fmt.left_dxa is not None:
            ind_el.set(f"{W}left", str(fmt.left_dxa))
        if fmt.first_line_dxa is not None:
            ind_el.set(f"{W}firstLine", str(fmt.first_line_dxa))
            if fmt.hanging_dxa is None and ind_el.get(f"{W}hanging") is not None:
                del ind_el.attrib[f"{W}hanging"]
        if fmt.hanging_dxa is not None:
            ind_el.set(f"{W}hanging", str(fmt.hanging_dxa))
            if fmt.first_line_dxa is None and ind_el.get(f"{W}firstLine") is not None:
                del ind_el.attrib[f"{W}firstLine"]
    if (
        fmt.space_before_dxa is not None
        or fmt.space_after_dxa is not None
        or fmt.line_dxa is not None
    ):
        sp_el = ppr.find(f"{W}spacing")
        if sp_el is None:
            sp_el = etree.SubElement(ppr, f"{W}spacing")
        if fmt.space_before_dxa is not None:
            sp_el.set(f"{W}before", str(fmt.space_before_dxa))
        if fmt.space_after_dxa is not None:
            sp_el.set(f"{W}after", str(fmt.space_after_dxa))
        if fmt.line_dxa is not None:
            sp_el.set(f"{W}line", str(fmt.line_dxa))
            sp_el.set(f"{W}lineRule", "auto")
    if fmt.keep_next and ppr.find(f"{W}keepNext") is None:
        etree.SubElement(ppr, f"{W}keepNext")
    if fmt.keep_lines and ppr.find(f"{W}keepLines") is None:
        etree.SubElement(ppr, f"{W}keepLines")
    if fmt.tab_stops:
        for el in list(ppr.findall(f"{W}tabs")):
            ppr.remove(el)
        tabs_el = etree.SubElement(ppr, f"{W}tabs")
        for ts in fmt.tab_stops:
            tab_el = etree.SubElement(tabs_el, f"{W}tab")
            tab_el.set(f"{W}val", ts.val)
            tab_el.set(f"{W}pos", str(ts.pos_dxa))


def _apply_paragraph_format(
    p: etree._Element,
    fmt: ParagraphFormatSpec,
) -> None:
    ppr = _ensure_ppr(p)
    if fmt.clear_direct_ppr:
        for tag in ("jc", "spacing", "ind", "keepNext", "keepLines", "tabs"):
            for el in list(ppr.findall(f"{W}{tag}")):
                ppr.remove(el)
    if fmt.clear_num_pr:
        for el in list(ppr.findall(f"{W}numPr")):
            ppr.remove(el)
    if fmt.clear_tabs:
        for el in list(ppr.findall(f"{W}tabs")):
            ppr.remove(el)
        for run in p.findall(f"{W}r"):
            for tab_el in list(run.findall(f"{W}tab")):
                run.remove(tab_el)
    if fmt.style is not None:
        st_el = ppr.find(f"{W}pStyle")
        if fmt.style in ("", "none"):
            if st_el is not None:
                ppr.remove(st_el)
        else:
            if st_el is None:
                st_el = etree.SubElement(ppr, f"{W}pStyle")
            st_el.set(f"{W}val", fmt.style)
    _apply_ppr_box_format(ppr, fmt)

    needs_run_pass = (
        fmt.clear_run_bold
        or fmt.clear_run_italic
        or fmt.set_bold is not None
        or fmt.set_italic is not None
        or fmt.font_size_pt is not None
    )
    if needs_run_pass:
        sz_hp = (
            str(round(fmt.font_size_pt * 2))
            if fmt.font_size_pt is not None
            else None
        )
        for run in p.iter(f"{W}r"):
            if any(anc.tag == f"{M}oMath" for anc in run.iterancestors()):
                continue
            rpr = run.find(f"{W}rPr")
            if rpr is None:
                if sz_hp is None and fmt.set_bold is None and fmt.set_italic is None:
                    continue
                rpr = etree.Element(f"{W}rPr")
                run.insert(0, rpr)
            if fmt.clear_run_bold:
                _set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=False)
            elif fmt.set_bold is not None:
                _set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=fmt.set_bold)
            if fmt.clear_run_italic:
                _set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=False)
            elif fmt.set_italic is not None:
                _set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=fmt.set_italic)
            if sz_hp is not None:
                _set_run_size_hp(rpr, sz_hp)


def _apply_style_definition_override(
    st: etree._Element,
    fmt: ParagraphFormatSpec,
    *,
    font_name: str,
    clear_color: bool = False,
) -> None:
    if st.get(f"{W}type") != "character":
        ppr = st.find(f"{W}pPr")
        if ppr is None:
            ppr = etree.SubElement(st, f"{W}pPr")
        if fmt.clear_direct_ppr:
            for tag in ("jc", "spacing", "ind", "keepNext", "keepLines", "tabs"):
                for el in list(ppr.findall(f"{W}{tag}")):
                    ppr.remove(el)
        _apply_ppr_box_format(ppr, fmt)

    rpr = st.find(f"{W}rPr")
    if rpr is None:
        rpr = etree.SubElement(st, f"{W}rPr")
    _set_rfonts(rpr, font_name)
    if clear_color:
        for el in list(rpr.findall(f"{W}color")):
            rpr.remove(el)
    if fmt.clear_caps:
        for tag in ("caps", "smallCaps"):
            for el in list(rpr.findall(f"{W}{tag}")):
                rpr.remove(el)
    if fmt.display_name is not None:
        name_el = st.find(f"{W}name")
        if name_el is None:
            name_el = etree.Element(f"{W}name")
            st.insert(0, name_el)
        name_el.set(f"{W}val", fmt.display_name)
    if fmt.clear_run_bold:
        _set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=False)
    elif fmt.set_bold is not None:
        _set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=fmt.set_bold)
    if fmt.clear_run_italic:
        _set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=False)
    elif fmt.set_italic is not None:
        _set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=fmt.set_italic)
    if fmt.font_size_pt is not None:
        _set_run_size_hp(rpr, str(round(fmt.font_size_pt * 2)))


def _create_paragraph_style(
    styles_root: etree._Element,
    *,
    style_id: str,
    fmt: ParagraphFormatSpec,
    font_name: str,
    clear_color: bool,
) -> None:
    new_st = etree.SubElement(styles_root, f"{W}style")
    new_st.set(f"{W}type", "paragraph")
    new_st.set(f"{W}customStyle", "1")
    new_st.set(f"{W}styleId", style_id)
    name_el = etree.SubElement(new_st, f"{W}name")
    name_el.set(f"{W}val", fmt.display_name or style_id)
    if fmt.based_on:
        based_el = etree.SubElement(new_st, f"{W}basedOn")
        based_el.set(f"{W}val", fmt.based_on)
    etree.SubElement(new_st, f"{W}qFormat")
    _apply_style_definition_override(
        new_st, fmt, font_name=font_name, clear_color=clear_color
    )


def _normalize_styles_xml(
    styles_root: etree._Element,
    norm: StyleNormalizationSpec,
) -> None:
    body_sz_hp = str(round(norm.body_font_size_pt * 2))
    doc_def = styles_root.find(f"{W}docDefaults")
    if doc_def is not None:
        rpr_d = doc_def.find(f"{W}rPrDefault/{W}rPr")
        if rpr_d is not None:
            _set_rfonts(rpr_d, norm.font_name)
            _set_run_size_hp(rpr_d, body_sz_hp)
        ppr_d = doc_def.find(f"{W}pPrDefault/{W}pPr")
        if ppr_d is not None:
            sp_d = ppr_d.find(f"{W}spacing")
            if sp_d is None:
                sp_d = etree.SubElement(ppr_d, f"{W}spacing")
            sp_d.set(f"{W}before", str(norm.body_space_before_dxa))
            sp_d.set(f"{W}after", str(norm.body_space_after_dxa))
            sp_d.set(f"{W}line", str(norm.body_line_dxa))
            sp_d.set(f"{W}lineRule", "auto")

    default_normal_fmt = ParagraphFormatSpec(
        align=norm.body_align,
        first_line_dxa=norm.body_first_line_dxa,
        space_before_dxa=norm.body_space_before_dxa,
        space_after_dxa=norm.body_space_after_dxa,
        line_dxa=norm.body_line_dxa,
        font_size_pt=norm.body_font_size_pt,
    )

    seen_sids: set[str] = set()
    for st in styles_root.findall(f"{W}style"):
        sid = st.get(f"{W}styleId", "")
        seen_sids.add(sid)
        rpr = st.find(f"{W}rPr")
        if rpr is not None:
            _set_rfonts(rpr, norm.font_name)
        if sid in norm.style_overrides:
            _apply_style_definition_override(
                st,
                norm.style_overrides[sid],
                font_name=norm.font_name,
                clear_color=norm.clear_direct_color,
            )
        elif sid in ("a", "Normal"):
            _apply_style_definition_override(
                st,
                default_normal_fmt,
                font_name=norm.font_name,
                clear_color=norm.clear_direct_color,
            )

    for sid, fmt in norm.style_overrides.items():
        if sid not in seen_sids:
            _create_paragraph_style(
                styles_root,
                style_id=sid,
                fmt=fmt,
                font_name=norm.font_name,
                clear_color=norm.clear_direct_color,
            )


def _run_needs_symbol_font(parent: etree._Element) -> bool:
    if parent.tag != f"{W}r":
        return False
    if parent.find(f"{W}sym") is not None:
        return True
    for t_el in parent.findall(f"{W}t"):
        txt = t_el.text or ""
        if any(SYMBOL_PUA_OFFSET <= ord(ch) <= SYMBOL_PUA_MAX for ch in txt):
            return True
    return False


def _clear_run_direct_overrides(
    parent: etree._Element,
    rpr: etree._Element,
    *,
    clear_color: bool,
    clear_highlight: bool,
    clear_shading: bool = False,
    strip_font_and_size: bool,
    strip_non_math_rfonts: bool = False,
) -> None:
    if clear_color:
        for el in list(rpr.findall(f"{W}color")):
            rpr.remove(el)
    if clear_highlight:
        for el in list(rpr.findall(f"{W}highlight")):
            rpr.remove(el)
    if clear_shading:
        for el in list(rpr.findall(f"{W}shd")):
            rpr.remove(el)
    if strip_font_and_size:
        needs_sym = _run_needs_symbol_font(parent)
        for rf in list(rpr.findall(f"{W}rFonts")):
            is_math_font = rf.get(f"{W}ascii") in PRESERVED_MATH_FONTS
            if not is_math_font or (strip_non_math_rfonts and not needs_sym):
                rpr.remove(rf)
        for tag in ("sz", "szCs"):
            for el in list(rpr.findall(f"{W}{tag}")):
                rpr.remove(el)
    if len(rpr) == 0:
        parent.remove(rpr)


def _apply_keep_tables_together(doc_root: etree._Element) -> None:
    for tbl in doc_root.iter(f"{W}tbl"):
        rows = tbl.findall(f"{W}tr")
        for tr in rows:
            tr_pr = tr.find(f"{W}trPr")
            if tr_pr is None:
                tr_pr = etree.Element(f"{W}trPr")
                tr.insert(0, tr_pr)
            if tr_pr.find(f"{W}cantSplit") is None:
                etree.SubElement(tr_pr, f"{W}cantSplit")
        for tr in rows[:-1]:
            for cell_p in tr.iter(f"{W}p"):
                ppr = _ensure_ppr(cell_p)
                if ppr.find(f"{W}keepNext") is None:
                    etree.SubElement(ppr, f"{W}keepNext")


def _remove_empty_body_paragraphs(doc_root: etree._Element) -> int:
    body = doc_root.find(f"{W}body")
    if body is None:
        return 0
    removed = 0
    for child in list(body):
        if child.tag != f"{W}p":
            continue
        if _norm(_para_text(child)):
            continue
        if _has_protected_nodes(child):
            continue
        if (
            child.find(f".//{W}commentRangeStart") is not None
            or child.find(f".//{W}commentRangeEnd") is not None
            or child.find(f".//{W}commentReference") is not None
        ):
            continue
        ppr = child.find(f"{W}pPr")
        if ppr is not None and ppr.find(f"{W}sectPr") is not None:
            continue
        body.remove(child)
        removed += 1
    return removed


def _rename_styles_in_ooxml(
    doc_root: etree._Element,
    styles_root: etree._Element | None,
    rename_styles: dict[str, str],
) -> None:
    if not rename_styles:
        return
    if styles_root is not None:
        existing_sids = {
            st.get(f"{W}styleId", "") for st in styles_root.findall(f"{W}style")
        }
        for old_sid, new_sid in rename_styles.items():
            if not new_sid:
                raise DocxPatchError(
                    f"Target styleId for renaming {old_sid!r} cannot be empty."
                )
            if (
                new_sid != old_sid
                and new_sid in existing_sids
                and new_sid not in rename_styles
            ):
                raise DocxPatchError(
                    f"Cannot rename style {old_sid!r} to {new_sid!r}: "
                    "target styleId already exists."
                )
        for st in styles_root.findall(f"{W}style"):
            sid = st.get(f"{W}styleId", "")
            if sid in rename_styles:
                st.set(f"{W}styleId", rename_styles[sid])
        for tag in ("basedOn", "next", "link"):
            for el in styles_root.iter(f"{W}{tag}"):
                val = el.get(f"{W}val")
                if val in rename_styles:
                    el.set(f"{W}val", rename_styles[val])
    for tag in ("pStyle", "rStyle", "tblStyle"):
        for el in doc_root.iter(f"{W}{tag}"):
            val = el.get(f"{W}val")
            if val in rename_styles:
                el.set(f"{W}val", rename_styles[val])


def _apply_style_normalization(
    doc_root: etree._Element,
    styles_root: etree._Element | None,
    norm: StyleNormalizationSpec,
) -> None:
    if norm.rename_styles:
        _rename_styles_in_ooxml(doc_root, styles_root, norm.rename_styles)
    if styles_root is not None:
        _normalize_styles_xml(styles_root, norm)

    body_sz_hp = str(round(norm.body_font_size_pt * 2))
    table_sz_hp = str(round(norm.table_font_size_pt * 2))

    for p in doc_root.iter(f"{W}p"):
        in_table = any(anc.tag == f"{W}tbl" for anc in p.iterancestors())
        target_sz_hp = table_sz_hp if in_table else body_sz_hp
        strip_ppr_font = norm.use_style_inheritance and not in_table
        ppr_existing = p.find(f"{W}pPr")
        if ppr_existing is not None:
            if norm.clear_direct_shading and not in_table:
                for el in list(ppr_existing.findall(f"{W}shd")):
                    ppr_existing.remove(el)
            ppr_rpr = ppr_existing.find(f"{W}rPr")
            if ppr_rpr is not None and (
                norm.clear_direct_color
                or norm.clear_direct_highlight
                or norm.clear_direct_shading
                or strip_ppr_font
            ):
                _clear_run_direct_overrides(
                    ppr_existing,
                    ppr_rpr,
                    clear_color=norm.clear_direct_color,
                    clear_highlight=norm.clear_direct_highlight,
                    clear_shading=norm.clear_direct_shading,
                    strip_font_and_size=strip_ppr_font,
                    strip_non_math_rfonts=norm.strip_non_math_rfonts,
                )

        for run in p.iter(f"{W}r"):
            if any(anc.tag == f"{M}oMath" for anc in run.iterancestors()):
                continue
            r_txt = "".join(t.text or "" for t in run.findall(f"{W}t"))
            rpr = run.find(f"{W}rPr")
            if norm.use_style_inheritance and not in_table:
                if rpr is not None:
                    _clear_run_direct_overrides(
                        run,
                        rpr,
                        clear_color=norm.clear_direct_color,
                        clear_highlight=norm.clear_direct_highlight,
                        clear_shading=norm.clear_direct_shading,
                        strip_font_and_size=True,
                        strip_non_math_rfonts=norm.strip_non_math_rfonts,
                    )
            else:
                if rpr is None and r_txt:
                    rpr = etree.Element(f"{W}rPr")
                    run.insert(0, rpr)
                if rpr is not None:
                    _set_rfonts(rpr, norm.font_name)
                    if r_txt or rpr.find(f"{W}sz") is not None:
                        _set_run_size_hp(rpr, target_sz_hp)
                    if (
                        norm.clear_direct_color
                        or norm.clear_direct_highlight
                        or norm.clear_direct_shading
                    ):
                        _clear_run_direct_overrides(
                            run,
                            rpr,
                            clear_color=norm.clear_direct_color,
                            clear_highlight=norm.clear_direct_highlight,
                            clear_shading=norm.clear_direct_shading,
                            strip_font_and_size=False,
                        )

        if in_table:
            ppr = _ensure_ppr(p)
            jc_el = ppr.find(f"{W}jc")
            cur_jc = jc_el.get(f"{W}val") if jc_el is not None else None
            _apply_paragraph_format(
                p,
                ParagraphFormatSpec(
                    style="none",
                    align="left" if cur_jc == "left" else "center",
                    first_line_dxa=0,
                    space_before_dxa=0,
                    space_after_dxa=0,
                    line_dxa=norm.table_line_dxa,
                ),
            )

    if norm.keep_tables_together:
        _apply_keep_tables_together(doc_root)


def inspect_ooxml(
    parts: OoxmlParts,
    *,
    target: str,
    size_bytes: int,
    media_files: tuple[str, ...] = (),
) -> DocxInspectReport:
    """Inspect OOXML parts and return structured paragraph, table, comment, style, and segment map."""
    parser = etree.XMLParser(remove_blank_text=False)
    doc_root = etree.fromstring(parts.document_xml, parser)
    stats = count_stats(doc_root)

    doc_def_rpr = ""
    doc_def_ppr = ""
    normal_sig = ""
    if parts.styles_xml is not None:
        st_root = etree.fromstring(parts.styles_xml, parser)
        doc_def = st_root.find(f"{W}docDefaults")
        if doc_def is not None:
            doc_def_rpr = _format_rpr_signature(
                doc_def.find(f"{W}rPrDefault/{W}rPr")
            )
            doc_def_ppr = _format_ppr_signature(
                doc_def.find(f"{W}pPrDefault/{W}pPr")
            )
        for st in st_root.findall(f"{W}style"):
            if st.get(f"{W}styleId") in ("a", "Normal"):
                normal_sig = (
                    f"{_format_ppr_signature(st.find(f'{W}pPr'))} | "
                    f"{_format_rpr_signature(st.find(f'{W}rPr'))}"
                )
                break

    ppr_counts: Counter[str] = Counter()
    rpr_counts: Counter[str] = Counter()
    sup_citations: list[str] = []
    inline_cit_cnt = 0

    comment_to_paras: dict[str, list[int]] = {}
    paragraphs_out: list[ParagraphInfo] = []
    for idx, p in enumerate(doc_root.iter(f"{W}p")):
        in_table = any(anc.tag == f"{W}tbl" for anc in p.iterancestors())
        ppr = p.find(f"{W}pPr")
        p_style_el = ppr.find(f"{W}pStyle") if ppr is not None else None
        style_name = p_style_el.get(f"{W}val") if p_style_el is not None else None
        psig = _format_ppr_signature(ppr)
        ppr_counts[f"[TBL={'Y' if in_table else 'N'}] {psig}"] += 1

        run_sigs: list[str] = []
        for r in p.iter(f"{W}r"):
            if any(anc.tag == f"{M}oMath" for anc in r.iterancestors()):
                continue
            t_txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
            if not t_txt:
                continue
            rpr = r.find(f"{W}rPr")
            rsig = _format_rpr_signature(rpr)
            rpr_counts[f"[TBL={'Y' if in_table else 'N'}] {rsig}"] += 1
            if rsig not in run_sigs:
                run_sigs.append(rsig)
            va_el = rpr.find(f"{W}vertAlign") if rpr is not None else None
            va_val = va_el.get(f"{W}val") if va_el is not None else None
            if re.search(r"\[\d+", t_txt):
                if va_val == "superscript":
                    sup_citations.append(f"p#{idx:03d}:{t_txt.strip()}")
                else:
                    inline_cit_cnt += 1

        prot_found = tuple(
            etree.QName(tag).localname
            for tag in PROTECTED_TAGS
            if p.find(f".//{tag}") is not None
        )
        hl_cnt = len(p.findall(f".//{W}hyperlink"))
        c_ids: list[str] = []
        for cs in p.findall(f"{W}commentRangeStart"):
            cid = cs.get(f"{W}id")
            if cid is not None and cid not in c_ids:
                c_ids.append(cid)
                comment_to_paras.setdefault(cid, []).append(idx)
        drawing_rids = _extract_drawing_rids(p)
        segs_raw = _collect_text_segments(p)
        seg_texts = tuple(
            "".join(t.text or "" for t in seg) for seg in segs_raw
        )
        include_segs = bool(prot_found) or len(seg_texts) > 1
        paragraphs_out.append(
            ParagraphInfo(
                index=idx,
                in_table=in_table,
                style=style_name,
                protected_tags=prot_found,
                hyperlinks=hl_cnt,
                comment_ids=tuple(c_ids),
                drawing_rids=drawing_rids,
                text=_norm(_para_text(p)),
                segments=seg_texts if include_segs else (),
                ppr_sig=psig,
                rpr_sigs=tuple(run_sigs),
            )
        )

    comments_out: list[CommentInfo] = []
    if parts.comments_xml is not None:
        comm_root = etree.fromstring(parts.comments_xml, parser)
        for c_el in comm_root.findall(f"{W}comment"):
            cid = c_el.get(f"{W}id", "")
            author = c_el.get(f"{W}author", "")
            c_text = _norm("".join(t.text or "" for t in c_el.iter(f"{W}t")))
            comments_out.append(
                CommentInfo(
                    comment_id=cid,
                    author=author,
                    text=c_text,
                    paragraph_indices=tuple(comment_to_paras.get(cid, [])),
                )
            )

    tables_out: list[TableInfo] = []
    for t_idx, tbl in enumerate(doc_root.iter(f"{W}tbl")):
        rows = tbl.findall(f"{W}tr")
        first_row = next(iter(rows), None)
        cols = len(first_row.findall(f"{W}tc")) if first_row is not None else 0
        tables_out.append(TableInfo(index=t_idx, rows=len(rows), cols_first_row=cols))

    return DocxInspectReport(
        target=target,
        size_bytes=size_bytes,
        stats=stats,
        media=media_files,
        comments=tuple(comments_out),
        tables=tuple(tables_out),
        paragraphs=tuple(paragraphs_out),
        doc_defaults_rpr=doc_def_rpr,
        doc_defaults_ppr=doc_def_ppr,
        normal_style_sig=normal_sig,
        ppr_summary=dict(ppr_counts.most_common()),
        rpr_summary=dict(rpr_counts.most_common()),
        superscript_citations=tuple(sup_citations),
        inline_citations_count=inline_cit_cnt,
    )


def inspect_docx_file(target_docx: Path) -> DocxInspectReport:
    """Read a .docx archive on disk in read-only mode and build a DocxInspectReport."""
    if not target_docx.is_file():
        raise FileNotFoundError(f"Target .docx not found: {target_docx}")
    with zipfile.ZipFile(target_docx, "r") as zf:
        names = set(zf.namelist())
        parts = OoxmlParts(
            document_xml=zf.read("word/document.xml"),
            content_types_xml=zf.read("[Content_Types].xml"),
            rels_xml=zf.read("word/_rels/document.xml.rels"),
            comments_xml=(
                zf.read("word/comments.xml")
                if "word/comments.xml" in names
                else None
            ),
            styles_xml=(
                zf.read("word/styles.xml")
                if "word/styles.xml" in names
                else None
            ),
        )
        media = tuple(sorted(n for n in names if n.startswith("word/media/")))
    return inspect_ooxml(
        parts,
        target=str(target_docx),
        size_bytes=target_docx.stat().st_size,
        media_files=media,
    )


def render_inspect_markdown(report: DocxInspectReport) -> str:
    """Format a DocxInspectReport as human-readable Markdown."""
    lines = [
        "# DOCX INSPECT REPORT",
        "",
        f"Target: {report.target}",
        f"Size (bytes): {report.size_bytes}",
        f"Stats: {asdict(report.stats)}",
        f"Media ({len(report.media)}): {', '.join(report.media) if report.media else 'none'}",
        f"docDefaults: rPr=[{report.doc_defaults_rpr}] | pPr=[{report.doc_defaults_ppr}]",
        f"Normal style: {report.normal_style_sig or 'none'}",
        (
            f"Citations: superscript={len(report.superscript_citations)} "
            f"({', '.join(report.superscript_citations[:20]) or 'none'}), "
            f"inline={report.inline_citations_count}"
        ),
        "",
        "## Style Summary (pPr)",
    ]
    for sig, cnt in report.ppr_summary.items():
        lines.append(f"- {cnt:4d}x {sig}")
    lines.extend(["", "## Style Summary (rPr)"])
    for sig, cnt in report.rpr_summary.items():
        lines.append(f"- {cnt:4d}x {sig}")
    lines.extend(["", f"## Comments ({len(report.comments)})"])
    for c in report.comments:
        p_str = ", ".join(f"p#{i}" for i in c.paragraph_indices) or "unattached"
        lines.append(f"- id={c.comment_id} author={c.author!r} [{p_str}]: {c.text}")
    lines.extend(["", f"## Tables ({len(report.tables)})"])
    for t in report.tables:
        lines.append(
            f"- tbl#{t.index}: rows={t.rows}, cols_first_row={t.cols_first_row}"
        )
    lines.extend(["", f"## Paragraphs ({len(report.paragraphs)})"])
    for p in report.paragraphs:
        tbl_flag = "yes" if p.in_table else "no"
        prot_str = ",".join(p.protected_tags) if p.protected_tags else "none"
        style_str = p.style or "none"
        cmt_str = f" [CMT={','.join(p.comment_ids)}]" if p.comment_ids else ""
        rid_str = f" [RID={','.join(p.drawing_rids)}]" if p.drawing_rids else ""
        lines.append(
            f"p#{p.index:03d} [TBL={tbl_flag}] [PROT={prot_str}] "
            f"[HL={p.hyperlinks}] [STYLE={style_str}]{cmt_str}{rid_str} "
            f"[{p.ppr_sig}] | {p.text}"
        )
        if p.segments:
            lines.append(f"  segments({len(p.segments)}): {list(p.segments)!r}")
    return "\n".join(lines)


def count_stats(doc_root: etree._Element) -> DocxStats:
    """Collect structural OOXML counters from word/document.xml root."""
    return DocxStats(
        paragraphs=len(list(doc_root.iter(f"{W}p"))),
        tables=len(list(doc_root.iter(f"{W}tbl"))),
        omath=len(list(doc_root.iter(f"{M}oMath"))),
        ole_objects=len(list(doc_root.iter(f"{W}object"))),
        drawings=len(list(doc_root.iter(f"{W}drawing"))),
        hyperlinks=len(list(doc_root.iter(f"{W}hyperlink"))),
        comment_starts=len(list(doc_root.iter(f"{W}commentRangeStart"))),
        comment_ends=len(list(doc_root.iter(f"{W}commentRangeEnd"))),
        comment_refs=len(list(doc_root.iter(f"{W}commentReference"))),
        vert_aligns=len(list(doc_root.iter(f"{W}vertAlign"))),
    )


def _parse_table_cell(
    raw_cell: object,
    *,
    edit_id: str,
    row_kind: str,
    r_idx: int,
    c_idx: int,
    default_bold: bool,
) -> TableCellSpec:
    if isinstance(raw_cell, str):
        parse_markup(raw_cell)
        return TableCellSpec(markup=raw_cell, bold=default_bold)
    if not isinstance(raw_cell, dict):
        raise TypeError(
            f"Edit {edit_id}: table {row_kind}[{r_idx}][{c_idx}] must be string or object."
        )
    markup = raw_cell.get("markup")
    if not isinstance(markup, str):
        raise TypeError(
            f"Edit {edit_id}: table {row_kind}[{r_idx}][{c_idx}] requires string 'markup'."
        )
    parse_markup(markup)
    align_raw = str(raw_cell.get("align", TableCellAlign.CENTER))
    try:
        align = TableCellAlign(align_raw)
    except ValueError as exc:
        valid = ", ".join(m.value for m in TableCellAlign)
        raise ValueError(
            f"Edit {edit_id}: invalid cell align {align_raw!r}; expected one of [{valid}]."
        ) from exc
    vm_raw = raw_cell.get("v_merge")
    v_merge = TableVMerge(str(vm_raw)) if vm_raw is not None else None
    cs_raw = raw_cell.get("col_span", 1)
    if not isinstance(cs_raw, int) or isinstance(cs_raw, bool) or cs_raw < 1:
        raise ValueError(f"Edit {edit_id}: 'col_span' must be a positive integer.")
    return TableCellSpec(
        markup=markup,
        bold=bool(raw_cell.get("bold", default_bold)),
        align=align,
        v_merge=v_merge,
        col_span=cs_raw,
    )


def _parse_table_spec(raw_tbl: object, *, edit_id: str) -> TableSpec:
    if not isinstance(raw_tbl, dict):
        raise TypeError(f"Edit {edit_id}: 'table' must be a JSON object.")

    raw_headers = raw_tbl.get("headers", [])
    if not isinstance(raw_headers, list):
        raise TypeError(f"Edit {edit_id}: 'table.headers' must be a list.")
    first_hdr = next(iter(raw_headers), None)
    if first_hdr is not None and not isinstance(first_hdr, list):
        header_inputs: list[object] = [raw_headers]
    else:
        header_inputs = raw_headers

    header_rows: list[tuple[TableCellSpec, ...]] = []
    for r_idx, row in enumerate(header_inputs):
        if not isinstance(row, list) or not row:
            raise ValueError(
                f"Edit {edit_id}: table headers[{r_idx}] must be a non-empty list."
            )
        header_rows.append(
            tuple(
                _parse_table_cell(
                    c,
                    edit_id=edit_id,
                    row_kind="headers",
                    r_idx=r_idx,
                    c_idx=c_idx,
                    default_bold=True,
                )
                for c_idx, c in enumerate(row)
            )
        )

    raw_rows = raw_tbl.get("rows", [])
    if not isinstance(raw_rows, list):
        raise TypeError(f"Edit {edit_id}: 'table.rows' must be a list.")
    data_rows: list[tuple[TableCellSpec, ...]] = []
    for r_idx, row in enumerate(raw_rows):
        if not isinstance(row, list) or not row:
            raise ValueError(
                f"Edit {edit_id}: table rows[{r_idx}] must be a non-empty list."
            )
        data_rows.append(
            tuple(
                _parse_table_cell(
                    c,
                    edit_id=edit_id,
                    row_kind="rows",
                    r_idx=r_idx,
                    c_idx=c_idx,
                    default_bold=False,
                )
                for c_idx, c in enumerate(row)
            )
        )

    if not header_rows and not data_rows:
        raise ValueError(
            f"Edit {edit_id}: table must contain at least one header or data row."
        )

    all_rows = header_rows + data_rows
    first_all_row = next(iter(all_rows))
    expected_ncols = sum(c.col_span for c in first_all_row)
    for r_idx, row_tuple in enumerate(all_rows):
        row_cols = sum(c.col_span for c in row_tuple)
        if row_cols != expected_ncols:
            raise ValueError(
                f"Edit {edit_id}: inconsistent column count in table row #{r_idx}: "
                f"expected {expected_ncols}, got {row_cols}."
            )

    widths_raw = raw_tbl.get("col_widths_dxa", [])
    if not isinstance(widths_raw, list):
        raise TypeError(f"Edit {edit_id}: 'col_widths_dxa' must be a list.")
    col_widths: list[int] = []
    for w_item in widths_raw:
        if not isinstance(w_item, int) or isinstance(w_item, bool) or w_item <= 0:
            raise ValueError(
                f"Edit {edit_id}: 'col_widths_dxa' entries must be positive integers."
            )
        col_widths.append(w_item)
    if col_widths and len(col_widths) != expected_ncols:
        raise ValueError(
            f"Edit {edit_id}: 'col_widths_dxa' length ({len(col_widths)}) "
            f"must match column count ({expected_ncols})."
        )

    borders = TableBorderStyle(str(raw_tbl.get("borders", TableBorderStyle.GRID)))
    font_name = str(raw_tbl.get("font_name", "Times New Roman")).strip()
    if not font_name:
        raise ValueError(f"Edit {edit_id}: 'font_name' cannot be empty.")
    font_size_raw = raw_tbl.get("font_size_pt", 12.0)
    if (
        not isinstance(font_size_raw, (int, float))
        or isinstance(font_size_raw, bool)
        or font_size_raw <= 0
    ):
        raise ValueError(f"Edit {edit_id}: 'font_size_pt' must be positive.")

    note_raw = raw_tbl.get("note")
    note: str | None = None
    if note_raw is not None:
        if not isinstance(note_raw, str):
            raise TypeError(f"Edit {edit_id}: 'table.note' must be a string.")
        parse_markup(note_raw)
        note = note_raw

    return TableSpec(
        headers=tuple(header_rows),
        rows=tuple(data_rows),
        col_widths_dxa=tuple(col_widths),
        borders=borders,
        font_name=font_name,
        font_size_pt=float(font_size_raw),
        note=note,
    )


def _parse_p_format(raw_fmt: object, *, edit_id: str) -> ParagraphFormatSpec:
    if not isinstance(raw_fmt, dict):
        raise TypeError(f"Edit {edit_id}: 'p_format' must be a JSON object.")
    align_val = raw_fmt.get("align")
    if align_val is not None and str(align_val) not in (
        "left",
        "center",
        "right",
        "both",
    ):
        raise ValueError(
            f"Edit {edit_id}: invalid p_format.align {align_val!r}; "
            "expected left, center, right, or both."
        )
    sz_raw = raw_fmt.get("font_size_pt")
    sz_pt: float | None = None
    if sz_raw is not None:
        if (
            not isinstance(sz_raw, (int, float))
            or isinstance(sz_raw, bool)
            or sz_raw <= 0
        ):
            raise ValueError(
                f"Edit {edit_id}: 'font_size_pt' must be a positive number."
            )
        sz_pt = float(sz_raw)

    def _opt_int(key: str) -> int | None:
        v = raw_fmt.get(key)
        if v is None:
            return None
        if not isinstance(v, int) or isinstance(v, bool):
            raise TypeError(f"Edit {edit_id}: p_format.{key} must be an integer.")
        return v

    def _opt_bool(key: str) -> bool | None:
        v = raw_fmt.get(key)
        if v is None:
            return None
        if not isinstance(v, bool):
            raise TypeError(f"Edit {edit_id}: p_format.{key} must be a boolean.")
        return v

    def _opt_str(key: str) -> str | None:
        v = raw_fmt.get(key)
        if v is None:
            return None
        if not isinstance(v, str):
            raise TypeError(f"Edit {edit_id}: p_format.{key} must be a string.")
        return v

    tab_stops_list: list[TabStopSpec] = []
    raw_tabs = raw_fmt.get("tab_stops")
    if raw_tabs is not None:
        if not isinstance(raw_tabs, list):
            raise TypeError(f"Edit {edit_id}: p_format.tab_stops must be a list.")
        for ts_idx, ts_item in enumerate(raw_tabs):
            if not isinstance(ts_item, dict):
                raise TypeError(
                    f"Edit {edit_id}: p_format.tab_stops[{ts_idx}] must be an object."
                )
            ts_val = str(ts_item.get("val", "")).strip()
            if ts_val not in VALID_TAB_STOP_VALS:
                raise ValueError(
                    f"Edit {edit_id}: unsupported tab_stop val {ts_val!r}."
                )
            ts_pos = ts_item.get("pos_dxa")
            if not isinstance(ts_pos, int) or isinstance(ts_pos, bool) or ts_pos < 0:
                raise ValueError(
                    f"Edit {edit_id}: tab_stop pos_dxa must be a non-negative integer."
                )
            tab_stops_list.append(TabStopSpec(val=ts_val, pos_dxa=ts_pos))

    return ParagraphFormatSpec(
        style=str(raw_fmt["style"]) if "style" in raw_fmt and raw_fmt["style"] is not None else None,
        align=str(align_val) if align_val is not None else None,
        first_line_dxa=_opt_int("first_line_dxa"),
        left_dxa=_opt_int("left_dxa"),
        hanging_dxa=_opt_int("hanging_dxa"),
        space_before_dxa=_opt_int("space_before_dxa"),
        space_after_dxa=_opt_int("space_after_dxa"),
        line_dxa=_opt_int("line_dxa"),
        clear_run_bold=bool(raw_fmt.get("clear_run_bold", False)),
        clear_run_italic=bool(raw_fmt.get("clear_run_italic", False)),
        font_size_pt=sz_pt,
        clear_num_pr=bool(raw_fmt.get("clear_num_pr", False)),
        clear_direct_ppr=bool(raw_fmt.get("clear_direct_ppr", False)),
        set_bold=_opt_bool("set_bold"),
        set_italic=_opt_bool("set_italic"),
        keep_next=bool(raw_fmt.get("keep_next", False)),
        keep_lines=bool(raw_fmt.get("keep_lines", False)),
        clear_caps=bool(raw_fmt.get("clear_caps", False)),
        clear_tabs=bool(raw_fmt.get("clear_tabs", False)),
        tab_stops=tuple(tab_stops_list),
        display_name=_opt_str("display_name"),
        based_on=_opt_str("based_on"),
    )


def _parse_style_normalization(raw_norm: object) -> StyleNormalizationSpec:
    if not isinstance(raw_norm, dict):
        raise TypeError("'style_normalization' must be a JSON object.")
    overrides_raw = raw_norm.get("style_overrides", {})
    if not isinstance(overrides_raw, dict):
        raise TypeError("'style_normalization.style_overrides' must be a JSON object.")
    overrides: dict[str, ParagraphFormatSpec] = {}
    for sid_key, fmt_obj in overrides_raw.items():
        overrides[str(sid_key)] = _parse_p_format(
            fmt_obj, edit_id=f"style_overrides[{sid_key}]"
        )
    rename_raw = raw_norm.get("rename_styles", {})
    if not isinstance(rename_raw, dict):
        raise TypeError("'style_normalization.rename_styles' must be a JSON object.")
    rename_styles = {str(k): str(v) for k, v in rename_raw.items()}
    return StyleNormalizationSpec(
        font_name=str(raw_norm.get("font_name", "Times New Roman")).strip()
        or "Times New Roman",
        body_font_size_pt=float(raw_norm.get("body_font_size_pt", 12.0)),
        body_line_dxa=int(raw_norm.get("body_line_dxa", 360)),
        body_space_before_dxa=int(raw_norm.get("body_space_before_dxa", 0)),
        body_space_after_dxa=int(raw_norm.get("body_space_after_dxa", 0)),
        body_first_line_dxa=int(raw_norm.get("body_first_line_dxa", 709)),
        body_align=str(raw_norm.get("body_align", "both")),
        table_font_size_pt=float(raw_norm.get("table_font_size_pt", 10.0)),
        table_line_dxa=int(raw_norm.get("table_line_dxa", 240)),
        style_overrides=overrides,
        rename_styles=rename_styles,
        clear_direct_color=bool(raw_norm.get("clear_direct_color", False)),
        clear_direct_highlight=bool(raw_norm.get("clear_direct_highlight", False)),
        clear_direct_shading=bool(raw_norm.get("clear_direct_shading", False)),
        use_style_inheritance=bool(raw_norm.get("use_style_inheritance", False)),
        strip_non_math_rfonts=bool(raw_norm.get("strip_non_math_rfonts", False)),
        remove_empty_paragraphs=bool(raw_norm.get("remove_empty_paragraphs", False)),
        keep_tables_together=bool(raw_norm.get("keep_tables_together", False)),
    )


def parse_manifest_data(raw: object) -> PatchManifest:
    """Validate and deserialize raw JSON object into a typed PatchManifest."""
    if not isinstance(raw, dict):
        raise TypeError("Manifest root must be a JSON object.")

    author = str(raw.get("comment_author", "Reviewer")).strip() or "Reviewer"
    initials = str(raw.get("comment_initials", "R")).strip() or "R"

    norm_raw = raw.get("style_normalization")
    style_norm = (
        _parse_style_normalization(norm_raw) if norm_raw is not None else None
    )

    raw_edits = raw.get("edits", [])
    if not isinstance(raw_edits, list) or (not raw_edits and style_norm is None):
        raise ValueError(
            "Manifest must contain a non-empty 'edits' list or 'style_normalization'."
        )

    edits: list[EditSpec] = []
    for idx, item in enumerate(raw_edits):
        if not isinstance(item, dict):
            raise TypeError(f"Edit entry #{idx} must be a JSON object.")
        edit_id = str(item.get("id", f"E-{idx + 1:02d}"))
        op = PatchOp(str(item["op"]))
        m_raw = item.get("match")
        if not isinstance(m_raw, dict):
            raise TypeError(f"Edit {edit_id}: 'match' must be a JSON object.")
        contains_raw = m_raw.get("contains", [])
        contains: tuple[str, ...]
        if isinstance(contains_raw, str):
            contains = (contains_raw,)
        elif isinstance(contains_raw, list):
            contains = tuple(str(x) for x in contains_raw)
        else:
            raise TypeError(f"Edit {edit_id}: 'contains' must be string or list.")
        occ_raw = m_raw.get("occurrence")
        if occ_raw is not None and (
            not isinstance(occ_raw, int) or isinstance(occ_raw, bool) or occ_raw <= 0
        ):
            raise ValueError(
                f"Edit {edit_id}: 'occurrence' must be a positive integer."
            )
        has_drawing_raw = m_raw.get("has_drawing")
        if has_drawing_raw is not None and not isinstance(has_drawing_raw, bool):
            raise TypeError(f"Edit {edit_id}: 'has_drawing' must be a boolean.")
        rule = MatchRule(
            equals=str(m_raw["equals"]) if "equals" in m_raw else None,
            startswith=str(m_raw["startswith"]) if "startswith" in m_raw else None,
            contains=contains,
            occurrence=occ_raw,
            has_drawing=has_drawing_raw,
        )
        if rule.equals is None and rule.startswith is None and not rule.contains:
            raise ValueError(f"Edit {edit_id}: 'match' cannot be empty.")

        markup = str(item["markup"]) if "markup" in item else None
        comment = str(item["comment"]) if "comment" in item else None
        replacements_list: list[SubstringReplacement] = []
        if "replacements" in item:
            raw_reps = item["replacements"]
            if not isinstance(raw_reps, list):
                raise TypeError(f"Edit {edit_id}: 'replacements' must be a list.")
            for r_idx, r_item in enumerate(raw_reps):
                if not isinstance(r_item, dict):
                    raise TypeError(
                        f"Edit {edit_id}: replacement #{r_idx} must be a JSON object."
                    )
                old_val = r_item.get("old")
                new_val = r_item.get("new")
                if not isinstance(old_val, str) or not old_val:
                    raise ValueError(
                        f"Edit {edit_id}: replacement #{r_idx} requires non-empty string 'old'."
                    )
                if not isinstance(new_val, str):
                    raise TypeError(
                        f"Edit {edit_id}: replacement #{r_idx} requires string 'new'."
                    )
                exp_cnt = r_item.get("expected_count")
                if exp_cnt is not None and (
                    not isinstance(exp_cnt, int)
                    or isinstance(exp_cnt, bool)
                    or exp_cnt <= 0
                ):
                    raise ValueError(
                        f"Edit {edit_id}: 'expected_count' must be a positive integer."
                    )
                sb_raw = r_item.get("set_bold")
                if sb_raw is not None and not isinstance(sb_raw, bool):
                    raise TypeError(
                        f"Edit {edit_id}: replacement #{r_idx} 'set_bold' must be boolean."
                    )
                si_raw = r_item.get("set_italic")
                if si_raw is not None and not isinstance(si_raw, bool):
                    raise TypeError(
                        f"Edit {edit_id}: replacement #{r_idx} 'set_italic' must be boolean."
                    )
                replacements_list.append(
                    SubstringReplacement(
                        old=old_val,
                        new=new_val,
                        expected_count=exp_cnt,
                        clear_vert_align=bool(r_item.get("clear_vert_align", False)),
                        set_bold=sb_raw,
                        set_italic=si_raw,
                    )
                )

        table_spec: TableSpec | None = None
        if "table" in item and item["table"] is not None:
            table_spec = _parse_table_spec(item["table"], edit_id=edit_id)

        replace_existing = bool(item.get("replace_existing_comments", False))
        media_path_raw = item.get("media_path")
        media_path: str | None = None
        if media_path_raw is not None:
            if not isinstance(media_path_raw, str) or not media_path_raw.strip():
                raise ValueError(
                    f"Edit {edit_id}: 'media_path' must be a non-empty string."
                )
            media_path = media_path_raw.strip()
        svg_path_raw = item.get("svg_path")
        svg_path: str | None = None
        if svg_path_raw is not None:
            if not isinstance(svg_path_raw, str) or not svg_path_raw.strip():
                raise ValueError(
                    f"Edit {edit_id}: 'svg_path' must be a non-empty string."
                )
            svg_path = svg_path_raw.strip()

        if op in (PatchOp.REPLACE, PatchOp.INSERT_AFTER) and markup is None:
            raise ValueError(f"Edit {edit_id}: op={op} requires 'markup'.")
        if op is PatchOp.COMMENT_ONLY and comment is None and not replace_existing:
            raise ValueError(
                f"Edit {edit_id}: op=comment_only requires 'comment' or "
                "replace_existing_comments=True."
            )
        if op is PatchOp.REPLACE_SUBSTRING and not replacements_list:
            raise ValueError(
                f"Edit {edit_id}: op=replace_substring requires non-empty 'replacements'."
            )
        if (
            op in (PatchOp.INSERT_TABLE_AFTER, PatchOp.REPLACE_WITH_TABLE)
            and table_spec is None
        ):
            raise ValueError(f"Edit {edit_id}: op={op} requires 'table'.")
        p_fmt_raw = item.get("p_format")
        p_fmt = (
            _parse_p_format(p_fmt_raw, edit_id=edit_id)
            if p_fmt_raw is not None
            else None
        )
        if op is PatchOp.FORMAT_ONLY and p_fmt is None:
            raise ValueError(f"Edit {edit_id}: op=format_only requires 'p_format'.")
        if op is PatchOp.REPLACE_MEDIA and media_path is None:
            raise ValueError(f"Edit {edit_id}: op=replace_media requires 'media_path'.")
        tw_raw = item.get("target_width_cm")
        target_width_cm: float | None = None
        if tw_raw is not None:
            if (
                not isinstance(tw_raw, (int, float))
                or isinstance(tw_raw, bool)
                or tw_raw <= 0
            ):
                raise ValueError(
                    f"Edit {edit_id}: 'target_width_cm' must be a positive number."
                )
            target_width_cm = float(tw_raw)
        if markup is not None:
            parse_markup(markup)

        edits.append(
            EditSpec(
                edit_id=edit_id,
                op=op,
                match=rule,
                markup=markup,
                strip_bold_base=bool(item.get("strip_bold_base", False)),
                strip_italic_base=bool(item.get("strip_italic_base", False)),
                comment=comment,
                replace_existing_comments=replace_existing,
                replacements=tuple(replacements_list),
                table=table_spec,
                allow_drawing_replacement=bool(
                    item.get("allow_drawing_replacement", False)
                ),
                allow_protected_delete=bool(
                    item.get("allow_protected_delete", False)
                ),
                media_path=media_path,
                svg_path=svg_path,
                preserve_aspect_ratio=bool(item.get("preserve_aspect_ratio", True)),
                target_width_cm=target_width_cm,
                clear_src_rect=bool(item.get("clear_src_rect", False)),
                clear_pic_descr=bool(item.get("clear_pic_descr", False)),
                allow_object_to_drawing=bool(
                    item.get("allow_object_to_drawing", False)
                ),
                center_tab_equation=bool(item.get("center_tab_equation", False)),
                p_format=p_fmt,
            )
        )

    a_raw = raw.get("assertions")
    if a_raw is None:
        a_dict: dict[object, object] = {}
    elif isinstance(a_raw, dict):
        a_dict = a_raw
    else:
        raise TypeError("Manifest 'assertions' must be a JSON object.")

    forb_raw = a_dict.get("forbidden_substrings", [])
    req_raw = a_dict.get("required_substrings", [])
    if not isinstance(forb_raw, list) or not isinstance(req_raw, list):
        raise TypeError("Assertion substring fields must be lists.")
    max_hl_raw = a_dict.get("max_removed_hyperlinks")
    if max_hl_raw is not None and not isinstance(max_hl_raw, int):
        raise TypeError("'max_removed_hyperlinks' must be an integer or null.")

    assertions = AssertionsSpec(
        forbidden_substrings=tuple(str(x) for x in forb_raw),
        required_substrings=tuple(str(x) for x in req_raw),
        max_removed_hyperlinks=max_hl_raw,
    )
    _validate_manifest_assertions(tuple(edits), assertions)
    return PatchManifest(
        comment_author=author,
        comment_initials=initials,
        edits=tuple(edits),
        assertions=assertions,
        style_normalization=style_norm,
    )


def _validate_manifest_assertions(
    edits: tuple[EditSpec, ...],
    assertions: AssertionsSpec,
) -> None:
    for forb in assertions.forbidden_substrings:
        for req in assertions.required_substrings:
            if forb in req:
                raise ValueError(
                    f"Self-contradictory manifest: forbidden substring {forb!r} "
                    f"appears inside required substring {req!r}."
                )
        for edit in edits:
            if edit.markup is not None:
                plain_new = "".join(seg.text for seg in parse_markup(edit.markup))
                if forb in plain_new:
                    raise ValueError(
                        f"Self-contradictory manifest: forbidden substring {forb!r} "
                        f"appears inside new markup of edit {edit.edit_id}."
                    )
            for rep in edit.replacements:
                if forb in rep.new:
                    raise ValueError(
                        f"Self-contradictory manifest: forbidden substring {forb!r} "
                        f"appears inside replacement text of edit {edit.edit_id}."
                    )
            if edit.table is not None:
                tbl_chunks = [
                    "".join(seg.text for seg in parse_markup(cell.markup))
                    for row in (edit.table.headers + edit.table.rows)
                    for cell in row
                ]
                if edit.table.note is not None:
                    tbl_chunks.append(
                        "".join(seg.text for seg in parse_markup(edit.table.note))
                    )
                for chunk in tbl_chunks:
                    if forb in chunk:
                        raise ValueError(
                            f"Self-contradictory manifest: forbidden substring {forb!r} "
                            f"appears inside table content of edit {edit.edit_id}."
                        )


def load_manifest(path: Path) -> PatchManifest:
    """Load and validate a PatchManifest from a JSON file on disk."""
    raw: object = json.loads(path.read_text(encoding="utf-8"))
    return parse_manifest_data(raw)


def _validate_ooxml_outcome(
    *,
    v_doc: etree._Element,
    v_ct: etree._Element,
    v_rels: etree._Element,
    v_comm: etree._Element | None,
    before_stats: DocxStats,
    inserted: int,
    deleted: int,
    comments_before: int,
    comments_added: int,
    comments_removed: int,
    assertions: AssertionsSpec,
    tables_inserted: int = 0,
    drawings_added: int = 0,
    drawings_removed: int = 0,
    omath_removed: int = 0,
    ole_objects_removed: int = 0,
) -> DocxStats:
    after_stats = count_stats(v_doc)
    expected_paras = before_stats.paragraphs + inserted - deleted
    if after_stats.paragraphs != expected_paras:
        raise InvariantViolationError(
            f"Paragraph count mismatch: expected {expected_paras}, "
            f"got {after_stats.paragraphs}"
        )
    if after_stats.tables != before_stats.tables + tables_inserted:
        raise InvariantViolationError(
            f"Table count mismatch: expected {before_stats.tables + tables_inserted}, "
            f"got {after_stats.tables}"
        )
    expected_drawings = before_stats.drawings + drawings_added - drawings_removed
    if after_stats.drawings != expected_drawings:
        raise InvariantViolationError(
            f"Drawing count mismatch: expected {expected_drawings}, "
            f"got {after_stats.drawings}"
        )
    if after_stats.omath != before_stats.omath - omath_removed:
        raise InvariantViolationError(
            f"Protected counter 'omath' mismatch: expected "
            f"{before_stats.omath - omath_removed}, got {after_stats.omath}"
        )
    if after_stats.ole_objects != before_stats.ole_objects - ole_objects_removed:
        raise InvariantViolationError(
            f"Protected counter 'ole_objects' mismatch: expected "
            f"{before_stats.ole_objects - ole_objects_removed}, "
            f"got {after_stats.ole_objects}"
        )

    removed_hl = before_stats.hyperlinks - after_stats.hyperlinks
    if (
        assertions.max_removed_hyperlinks is not None
        and removed_hl > assertions.max_removed_hyperlinks
    ):
        raise InvariantViolationError(
            f"Removed {removed_hl} hyperlinks, max allowed is "
            f"{assertions.max_removed_hyperlinks}"
        )

    expected_comments = comments_before - comments_removed + comments_added
    for field_name in ("comment_starts", "comment_ends", "comment_refs"):
        a_val = getattr(after_stats, field_name)
        if a_val != expected_comments:
            raise InvariantViolationError(
                f"Comment marker '{field_name}' mismatch: "
                f"expected {expected_comments}, got {a_val}"
            )
    if v_comm is not None:
        actual_comm = len(v_comm.findall(f"{W}comment"))
        if actual_comm != expected_comments:
            raise InvariantViolationError(
                f"comments.xml count mismatch: expected {expected_comments}, "
                f"got {actual_comm}"
            )
        if not any(
            el.get("PartName") == "/word/comments.xml"
            for el in v_ct.findall(f"{CT}Override")
        ):
            raise InvariantViolationError(
                "Missing /word/comments.xml in [Content_Types].xml"
            )
        if not any(
            el.get("Type") == COMMENTS_REL_TYPE
            for el in v_rels.findall(f"{REL}Relationship")
        ):
            raise InvariantViolationError(
                "Missing comments relationship in word/_rels/document.xml.rels"
            )

    v_full_text = "\n".join(_para_text(p) for p in v_doc.iter(f"{W}p"))
    for forbidden in assertions.forbidden_substrings:
        if forbidden in v_full_text:
            raise InvariantViolationError(
                f"Forbidden substring still present: {forbidden!r}"
            )
    for required in assertions.required_substrings:
        if required not in v_full_text:
            raise InvariantViolationError(f"Required substring missing: {required!r}")
    return after_stats


def _format_equation_paragraph_tabs(
    p: etree._Element,
    *,
    edit_id: str,
    p_idx: int,
) -> None:
    omaths = [
        ch for ch in list(p) if ch.tag in (f"{M}oMath", f"{M}oMathPara")
    ]
    if not omaths:
        raise AnchorMatchError(
            f"Edit {edit_id} @ p#{p_idx}: center_tab_equation requires at least 1 "
            "direct <m:oMath> or <m:oMathPara> child."
        )
    children = list(p)
    first_omath = next(iter(omaths))
    last_omath = next(reversed(omaths))
    first_idx = children.index(first_omath)
    last_idx = children.index(last_omath)

    leading_runs = [ch for ch in children[:first_idx] if ch.tag == f"{W}r"]
    for lr in leading_runs:
        txt = "".join(t.text or "" for t in lr.findall(f"{W}t")).strip()
        if txt:
            raise DocxPatchError(
                f"Edit {edit_id} @ p#{p_idx}: unexpected non-empty leading run {txt!r} "
                "before equation."
            )
        p.remove(lr)

    trailing_runs = [ch for ch in children[last_idx + 1 :] if ch.tag == f"{W}r"]
    tail_text = "".join(
        t.text or "" for tr in trailing_runs for t in tr.findall(f"{W}t")
    )
    num_match = re.match(r"^\s*(\(\d+\)\s*[.,;:]?)\s*$", tail_text)
    if num_match is None:
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{p_idx}: trailing equation number not matched in "
            f"{tail_text!r}."
        )
    eq_num = num_match.group(1)
    for tr in trailing_runs:
        p.remove(tr)

    lead_tab_run = etree.Element(f"{W}r")
    etree.SubElement(lead_tab_run, f"{W}tab")
    insert_pos = 1 if p.find(f"{W}pPr") is not None else 0
    p.insert(insert_pos, lead_tab_run)

    tail_tab_run = etree.SubElement(p, f"{W}r")
    etree.SubElement(tail_tab_run, f"{W}tab")
    t_el = etree.SubElement(tail_tab_run, f"{W}t")
    t_el.text = eq_num


def patch_ooxml_parts(
    parts: OoxmlParts,
    manifest: PatchManifest,
    *,
    timestamp_iso: str,
    media_inputs: dict[str, MediaInput] | None = None,
) -> OoxmlPatchOutcome:
    """Apply manifest edits to in-memory OOXML XML parts (pure Functional Core)."""
    parser = etree.XMLParser(remove_blank_text=False)
    doc_root = etree.fromstring(parts.document_xml, parser)
    ct_root = etree.fromstring(parts.content_types_xml, parser)
    rels_root = etree.fromstring(parts.rels_xml, parser)
    styles_root = (
        etree.fromstring(parts.styles_xml, parser)
        if parts.styles_xml is not None
        else None
    )

    before_stats = count_stats(doc_root)

    if parts.comments_xml is not None:
        comments_root = etree.fromstring(parts.comments_xml, parser)
        existing_ids = [
            int(c.get(f"{W}id", "-1")) for c in comments_root.findall(f"{W}comment")
        ]
        comments_before = len(existing_ids)
        next_comment_id = (max(existing_ids) + 1) if existing_ids else 0
    else:
        comments_root = etree.Element(f"{W}comments", nsmap={"w": W_NS})
        comments_before = 0
        next_comment_id = 0

    printable_width = _detect_printable_width_dxa(doc_root)
    paragraphs = list(doc_root.iter(f"{W}p"))
    resolved: list[ResolvedEdit] = []
    mutated_ids: dict[int, PatchOp] = {}

    for spec in manifest.edits:
        hits = [
            ResolvedEdit(spec=spec, paragraph_index=idx, element=p)
            for idx, p in enumerate(paragraphs)
            if spec.match.matches_element(p)
        ]
        if spec.match.occurrence is None:
            if len(hits) != 1:
                raise AnchorMatchError(
                    f"Anchor mismatch for {spec.edit_id} ({spec.op}): "
                    f"expected 1 match, got {len(hits)}"
                )
            target_edit = next(iter(hits))
        else:
            if spec.match.occurrence > len(hits):
                raise AnchorMatchError(
                    f"Anchor mismatch for {spec.edit_id} ({spec.op}): "
                    f"requested occurrence #{spec.match.occurrence}, "
                    f"got {len(hits)} match(es)"
                )
            target_edit = next(
                item
                for pos, item in enumerate(hits, start=1)
                if pos == spec.match.occurrence
            )
        if spec.op in (
            PatchOp.REPLACE,
            PatchOp.DELETE,
            PatchOp.REPLACE_WITH_TABLE,
        ):
            if target_edit.paragraph_index in mutated_ids:
                prev_op = mutated_ids[target_edit.paragraph_index]
                raise AnchorMatchError(
                    f"Conflicting operations on paragraph p#{target_edit.paragraph_index}: "
                    f"{prev_op} and {spec.op} ({spec.edit_id})"
                )
            mutated_ids[target_edit.paragraph_index] = spec.op
            if spec.op is PatchOp.REPLACE_WITH_TABLE:
                if _has_non_drawing_protected_nodes(target_edit.element):
                    raise ProtectedNodeError(
                        f"Edit {spec.edit_id} targets protected paragraph "
                        f"p#{target_edit.paragraph_index} (oMath or OLE object)."
                    )
                if (
                    _has_drawing_nodes(target_edit.element)
                    and not spec.allow_drawing_replacement
                ):
                    raise ProtectedNodeError(
                        f"Edit {spec.edit_id} targets drawing/pict paragraph "
                        f"p#{target_edit.paragraph_index} without allow_drawing_replacement."
                    )
            elif spec.op is PatchOp.DELETE:
                if (
                    _has_protected_nodes(target_edit.element)
                    and not spec.allow_protected_delete
                ):
                    raise ProtectedNodeError(
                        f"Edit {spec.edit_id} targets protected paragraph "
                        f"p#{target_edit.paragraph_index} (oMath, OLE object, or drawing) "
                        "without allow_protected_delete."
                    )
            elif _has_protected_nodes(target_edit.element):
                raise ProtectedNodeError(
                    f"Edit {spec.edit_id} targets protected paragraph "
                    f"p#{target_edit.paragraph_index} (oMath, OLE object, or drawing)."
                )
        resolved.append(target_edit)

    removed_rids: list[str] = []
    comments_added = 0
    comments_removed = 0
    inserted_count = 0
    deleted_count = 0
    tables_inserted = 0
    drawings_added = 0
    drawings_removed = 0
    omath_removed = 0
    ole_objects_removed = 0
    media_replaced = 0
    media_writes: list[MediaWrite] = []
    applied_log: list[str] = []

    if manifest.style_normalization is not None:
        _apply_style_normalization(
            doc_root, styles_root, manifest.style_normalization
        )
        applied_log.append(
            f"[STYLE_NORMALIZATION] font={manifest.style_normalization.font_name!r}, "
            f"body={manifest.style_normalization.body_font_size_pt}pt, "
            f"table={manifest.style_normalization.table_font_size_pt}pt"
        )

    for item in resolved:
        spec = item.spec
        p_idx = item.paragraph_index
        p_el = item.element
        new_p: etree._Element | None = None

        if spec.op is PatchOp.REPLACE:
            if spec.markup is None:
                raise ValueError(f"Edit {spec.edit_id}: replace requires markup.")
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            rids = _replace_paragraph(
                p_el,
                spec.markup,
                strip_bold_base=spec.strip_bold_base,
                strip_italic_base=spec.strip_italic_base,
            )
            removed_rids.extend(rids)
            if spec.comment is not None:
                _attach_comment(
                    p_el,
                    comments_root,
                    comment_id=next_comment_id,
                    comment_text=spec.comment,
                    author=manifest.comment_author,
                    initials=manifest.comment_initials,
                    timestamp_iso=timestamp_iso,
                )
                next_comment_id += 1
                comments_added += 1
            applied_log.append(
                f"[{spec.edit_id} replace @ p#{p_idx}] {_norm(_para_text(p_el))}"
            )
        elif spec.op is PatchOp.REPLACE_SUBSTRING:
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            if spec.p_format is not None:
                _apply_paragraph_format(p_el, spec.p_format)
            sub_cnt = _apply_substring_replacements(
                p_el, spec.replacements, edit_id=spec.edit_id, p_idx=p_idx
            )
            if spec.comment is not None:
                _attach_comment(
                    p_el,
                    comments_root,
                    comment_id=next_comment_id,
                    comment_text=spec.comment,
                    author=manifest.comment_author,
                    initials=manifest.comment_initials,
                    timestamp_iso=timestamp_iso,
                )
                next_comment_id += 1
                comments_added += 1
            applied_log.append(
                f"[{spec.edit_id} replace_substring({sub_cnt}) @ p#{p_idx}] "
                f"{_norm(_para_text(p_el))}"
            )
        elif spec.op is PatchOp.COMMENT_ONLY:
            if spec.comment is None and not spec.replace_existing_comments:
                raise ValueError(
                    f"Edit {spec.edit_id}: comment_only requires comment or "
                    "replace_existing_comments."
                )
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            if spec.comment is not None:
                _attach_comment(
                    p_el,
                    comments_root,
                    comment_id=next_comment_id,
                    comment_text=spec.comment,
                    author=manifest.comment_author,
                    initials=manifest.comment_initials,
                    timestamp_iso=timestamp_iso,
                )
                next_comment_id += 1
                comments_added += 1
            preview = _norm(_para_text(p_el))[:90]
            applied_log.append(
                f"[{spec.edit_id} comment_only @ p#{p_idx}] {preview}..."
            )
        elif spec.op is PatchOp.DELETE:
            parent = p_el.getparent()
            if parent is None:
                raise DocxPatchError(
                    f"Edit {spec.edit_id}: paragraph p#{p_idx} has no parent."
                )
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            for hl in p_el.findall(f"{W}hyperlink"):
                rid = hl.get(f"{R}id")
                if rid:
                    removed_rids.append(rid)
            omath_removed += len(p_el.findall(f".//{M}oMath"))
            ole_objects_removed += len(p_el.findall(f".//{W}object"))
            drawings_removed += len(p_el.findall(f".//{W}drawing"))
            parent.remove(p_el)
            deleted_count += 1
            applied_log.append(f"[{spec.edit_id} delete @ p#{p_idx}] <deleted>")
        elif spec.op is PatchOp.REPLACE_MEDIA:
            if media_inputs is None or spec.edit_id not in media_inputs:
                raise FileNotFoundError(
                    f"Edit {spec.edit_id}: missing media payload for {spec.media_path!r}."
                )
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            media_out = _replace_paragraph_media(
                p_el,
                doc_root=doc_root,
                rels_root=rels_root,
                ct_root=ct_root,
                media_in=media_inputs[spec.edit_id],
                preserve_aspect_ratio=spec.preserve_aspect_ratio,
                target_width_cm=spec.target_width_cm,
                clear_src_rect=spec.clear_src_rect,
                clear_pic_descr=spec.clear_pic_descr,
                allow_object_to_drawing=spec.allow_object_to_drawing,
                edit_id=spec.edit_id,
                p_idx=p_idx,
            )
            media_writes.extend(media_out.writes)
            removed_rids.extend(media_out.removed_rids)
            drawings_added += media_out.drawings_added
            ole_objects_removed += media_out.ole_objects_removed
            media_replaced += 1
            if spec.comment is not None:
                _attach_comment(
                    p_el,
                    comments_root,
                    comment_id=next_comment_id,
                    comment_text=spec.comment,
                    author=manifest.comment_author,
                    initials=manifest.comment_initials,
                    timestamp_iso=timestamp_iso,
                )
                next_comment_id += 1
                comments_added += 1
            targets_str = ", ".join(mw.archive_path for mw in media_out.writes)
            applied_log.append(
                f"[{spec.edit_id} replace_media @ p#{p_idx}] -> {targets_str}"
            )
        elif spec.op is PatchOp.INSERT_AFTER:
            if spec.markup is None:
                raise ValueError(f"Edit {spec.edit_id}: insert_after requires markup.")
            new_p = _insert_paragraph_after(
                p_el,
                spec.markup,
                strip_bold_base=spec.strip_bold_base,
                strip_italic_base=spec.strip_italic_base,
            )
            inserted_count += 1
            if spec.comment is not None:
                _attach_comment(
                    new_p,
                    comments_root,
                    comment_id=next_comment_id,
                    comment_text=spec.comment,
                    author=manifest.comment_author,
                    initials=manifest.comment_initials,
                    timestamp_iso=timestamp_iso,
                )
                next_comment_id += 1
                comments_added += 1
            applied_log.append(
                f"[{spec.edit_id} insert_after @ p#{p_idx}] {_norm(_para_text(new_p))}"
            )
        elif spec.op is PatchOp.INSERT_TABLE_AFTER:
            if spec.table is None:
                raise ValueError(
                    f"Edit {spec.edit_id}: insert_table_after requires table."
                )
            table_out = _insert_table_after(
                p_el, spec.table, printable_width=printable_width
            )
            inserted_count += table_out.created_paragraphs
            tables_inserted += 1
            if spec.comment is not None and _attach_table_comment(
                table_out.table,
                comments_root,
                comment_id=next_comment_id,
                comment_text=spec.comment,
                author=manifest.comment_author,
                initials=manifest.comment_initials,
                timestamp_iso=timestamp_iso,
            ):
                next_comment_id += 1
                comments_added += 1
            applied_log.append(
                f"[{spec.edit_id} insert_table_after @ p#{p_idx}] "
                f"rows={len(spec.table.headers) + len(spec.table.rows)}"
            )
        elif spec.op is PatchOp.REPLACE_WITH_TABLE:
            if spec.table is None:
                raise ValueError(
                    f"Edit {spec.edit_id}: replace_with_table requires table."
                )
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            table_out = _replace_paragraph_with_table(
                p_el,
                spec.table,
                printable_width=printable_width,
                allow_drawing_replacement=spec.allow_drawing_replacement,
            )
            removed_rids.extend(table_out.removed_rids)
            inserted_count += table_out.created_paragraphs
            deleted_count += 1
            tables_inserted += 1
            drawings_removed += table_out.drawings_removed
            if spec.comment is not None and _attach_table_comment(
                table_out.table,
                comments_root,
                comment_id=next_comment_id,
                comment_text=spec.comment,
                author=manifest.comment_author,
                initials=manifest.comment_initials,
                timestamp_iso=timestamp_iso,
            ):
                next_comment_id += 1
                comments_added += 1
            applied_log.append(
                f"[{spec.edit_id} replace_with_table @ p#{p_idx}] "
                f"rows={len(spec.table.headers) + len(spec.table.rows)}"
            )
        elif spec.op is PatchOp.FORMAT_ONLY:
            if spec.p_format is None:
                raise ValueError(
                    f"Edit {spec.edit_id}: format_only requires p_format."
                )
            if spec.replace_existing_comments:
                comments_removed += _remove_paragraph_comments(p_el, comments_root)
            _apply_paragraph_format(p_el, spec.p_format)
            if spec.center_tab_equation:
                _format_equation_paragraph_tabs(
                    p_el, edit_id=spec.edit_id, p_idx=p_idx
                )
            if spec.comment is not None:
                _attach_comment(
                    p_el,
                    comments_root,
                    comment_id=next_comment_id,
                    comment_text=spec.comment,
                    author=manifest.comment_author,
                    initials=manifest.comment_initials,
                    timestamp_iso=timestamp_iso,
                )
                next_comment_id += 1
                comments_added += 1
            applied_log.append(
                f"[{spec.edit_id} format_only @ p#{p_idx}] "
                f"{_format_ppr_signature(p_el.find(f'{W}pPr'))}"
            )

        if (
            spec.p_format is not None
            and spec.op in (
                PatchOp.REPLACE,
                PatchOp.COMMENT_ONLY,
            )
        ):
            _apply_paragraph_format(p_el, spec.p_format)
        if spec.center_tab_equation and spec.op is PatchOp.REPLACE:
            _format_equation_paragraph_tabs(
                p_el, edit_id=spec.edit_id, p_idx=p_idx
            )
        elif (
            spec.p_format is not None
            and spec.op is PatchOp.INSERT_AFTER
            and new_p is not None
        ):
            _apply_paragraph_format(new_p, spec.p_format)

    if (
        manifest.style_normalization is not None
        and manifest.style_normalization.remove_empty_paragraphs
    ):
        empty_removed = _remove_empty_body_paragraphs(doc_root)
        deleted_count += empty_removed
        applied_log.append(f"[REMOVE_EMPTY_PARAGRAPHS] removed={empty_removed}")

    doc_xml_text = etree.tostring(doc_root, encoding="unicode")
    for rid in removed_rids:
        if f'"{rid}"' not in doc_xml_text:
            for rel_el in list(rels_root):
                if rel_el.get("Id") == rid:
                    rels_root.remove(rel_el)

    write_comments = comments_added > 0 or parts.comments_xml is not None
    if write_comments:
        has_ct = any(
            el.get("PartName") == "/word/comments.xml"
            for el in ct_root.findall(f"{CT}Override")
        )
        if not has_ct:
            ov = etree.SubElement(ct_root, f"{CT}Override")
            ov.set("PartName", "/word/comments.xml")
            ov.set("ContentType", COMMENTS_CONTENT_TYPE)

        has_rel = any(
            el.get("Type") == COMMENTS_REL_TYPE
            for el in rels_root.findall(f"{REL}Relationship")
        )
        if not has_rel:
            rid_nums: list[int] = []
            for el in rels_root.findall(f"{REL}Relationship"):
                m = re.match(r"^rId(\d+)$", el.get("Id", ""))
                if m:
                    rid_nums.append(int(m.group(1)))
            new_rid = f"rId{(max(rid_nums) + 1) if rid_nums else 1}"
            rel_el = etree.SubElement(rels_root, f"{REL}Relationship")
            rel_el.set("Id", new_rid)
            rel_el.set("Type", COMMENTS_REL_TYPE)
            rel_el.set("Target", "comments.xml")

    out_doc_xml = etree.tostring(
        doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    out_ct_xml = etree.tostring(
        ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    out_rels_xml = etree.tostring(
        rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    out_comm_xml = (
        etree.tostring(
            comments_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        if write_comments
        else None
    )
    out_styles_xml = (
        etree.tostring(
            styles_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        if styles_root is not None
        else None
    )

    v_doc = etree.fromstring(out_doc_xml)
    v_ct = etree.fromstring(out_ct_xml)
    v_rels = etree.fromstring(out_rels_xml)
    v_comm = etree.fromstring(out_comm_xml) if out_comm_xml is not None else None
    after_stats = _validate_ooxml_outcome(
        v_doc=v_doc,
        v_ct=v_ct,
        v_rels=v_rels,
        v_comm=v_comm,
        before_stats=before_stats,
        inserted=inserted_count,
        deleted=deleted_count,
        comments_before=comments_before,
        comments_added=comments_added,
        comments_removed=comments_removed,
        assertions=manifest.assertions,
        tables_inserted=tables_inserted,
        drawings_added=drawings_added,
        drawings_removed=drawings_removed,
        omath_removed=omath_removed,
        ole_objects_removed=ole_objects_removed,
    )

    return OoxmlPatchOutcome(
        parts=OoxmlParts(
            document_xml=out_doc_xml,
            content_types_xml=out_ct_xml,
            rels_xml=out_rels_xml,
            comments_xml=out_comm_xml,
            styles_xml=out_styles_xml,
        ),
        before_stats=before_stats,
        after_stats=after_stats,
        inserted=inserted_count,
        deleted=deleted_count,
        comments_before=comments_before,
        comments_added=comments_added,
        applied=tuple(applied_log),
        comments_removed=comments_removed,
        tables_inserted=tables_inserted,
        drawings_added=drawings_added,
        drawings_removed=drawings_removed,
        omath_removed=omath_removed,
        ole_objects_removed=ole_objects_removed,
        media_replaced=media_replaced,
        media_writes=tuple(media_writes),
    )


def _resolve_media_file(raw_path: str, *, manifest_dir: Path | None) -> Path:
    raw_p = Path(raw_path)
    if raw_p.is_absolute():
        return raw_p
    if manifest_dir is not None and (manifest_dir / raw_p).is_file():
        return manifest_dir / raw_p
    return raw_p


def _load_media_inputs(
    manifest: PatchManifest,
    *,
    manifest_dir: Path | None,
) -> dict[str, MediaInput]:
    loaded: dict[str, MediaInput] = {}
    for spec in manifest.edits:
        if spec.op is not PatchOp.REPLACE_MEDIA or spec.media_path is None:
            continue
        resolved_p = _resolve_media_file(spec.media_path, manifest_dir=manifest_dir)
        if not resolved_p.is_file():
            raise FileNotFoundError(
                f"Edit {spec.edit_id}: replacement media file not found: {resolved_p}"
            )
        ext = resolved_p.suffix.lower()
        if not ext:
            raise ValueError(
                f"Edit {spec.edit_id}: replacement media file has no extension: {resolved_p}"
            )
        svg_bytes: bytes | None = None
        if spec.svg_path is not None:
            resolved_svg = _resolve_media_file(spec.svg_path, manifest_dir=manifest_dir)
            if not resolved_svg.is_file():
                raise FileNotFoundError(
                    f"Edit {spec.edit_id}: replacement SVG file not found: {resolved_svg}"
                )
            if resolved_svg.suffix.lower() != ".svg":
                raise ValueError(
                    f"Edit {spec.edit_id}: 'svg_path' must point to a .svg file: {resolved_svg}"
                )
            svg_bytes = resolved_svg.read_bytes()
        loaded[spec.edit_id] = MediaInput(
            extension=ext,
            data=resolved_p.read_bytes(),
            svg_data=svg_bytes,
        )
    return loaded


def apply_patch(
    target_docx: Path,
    manifest: PatchManifest,
    *,
    candidate_path: Path | None = None,
    dry_run: bool = False,
    timestamp_iso: str | None = None,
    manifest_dir: Path | None = None,
) -> PatchReport:
    """Apply a PatchManifest to a .docx archive on disk with candidate validation."""
    if not target_docx.is_file():
        raise FileNotFoundError(f"Target .docx not found: {target_docx}")
    lock_short = target_docx.parent / f"~${target_docx.name[2:]}"
    lock_full = target_docx.parent / f"~${target_docx.name}"
    if lock_short.exists() or lock_full.exists():
        raise DocxLockError(
            f"Word lock file (~$...) detected next to {target_docx.name}. "
            "Close the document in Microsoft Word before patching."
        )

    media_inputs = _load_media_inputs(manifest, manifest_dir=manifest_dir)

    with zipfile.ZipFile(target_docx, "r") as zf:
        entries = {
            info.filename: ZipEntry(info=info, data=zf.read(info.filename))
            for info in zf.infolist()
        }

    before_media = sorted(k for k in entries if k.startswith("word/media/"))
    comm_entry = entries.get("word/comments.xml")
    styles_entry = entries.get("word/styles.xml")
    in_parts = OoxmlParts(
        document_xml=entries["word/document.xml"].data,
        content_types_xml=entries["[Content_Types].xml"].data,
        rels_xml=entries["word/_rels/document.xml.rels"].data,
        comments_xml=comm_entry.data if comm_entry is not None else None,
        styles_xml=styles_entry.data if styles_entry is not None else None,
    )

    effective_ts = (
        timestamp_iso
        if timestamp_iso is not None
        else datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    )
    outcome = patch_ooxml_parts(
        in_parts,
        manifest,
        timestamp_iso=effective_ts,
        media_inputs=media_inputs,
    )

    updated_bytes: dict[str, bytes] = {
        "word/document.xml": outcome.parts.document_xml,
        "[Content_Types].xml": outcome.parts.content_types_xml,
        "word/_rels/document.xml.rels": outcome.parts.rels_xml,
    }
    if outcome.parts.comments_xml is not None:
        updated_bytes["word/comments.xml"] = outcome.parts.comments_xml
    if outcome.parts.styles_xml is not None:
        updated_bytes["word/styles.xml"] = outcome.parts.styles_xml
    for mw in outcome.media_writes:
        updated_bytes[mw.archive_path] = mw.data

    expected_media = sorted(
        set(before_media) | {mw.archive_path for mw in outcome.media_writes}
    )

    own_tmp_dir: tempfile.TemporaryDirectory[str] | None = None
    if candidate_path is None:
        own_tmp_dir = tempfile.TemporaryDirectory(prefix="docx_patch_")
        cand_out = Path(own_tmp_dir.name) / "candidate.docx"
    else:
        cand_out = candidate_path
        cand_out.parent.mkdir(parents=True, exist_ok=True)

    try:
        with zipfile.ZipFile(cand_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for fname, entry in entries.items():
                data = updated_bytes.get(fname, entry.data)
                new_info = zipfile.ZipInfo(
                    filename=fname, date_time=entry.info.date_time
                )
                new_info.compress_type = entry.info.compress_type
                new_info.external_attr = entry.info.external_attr
                zout.writestr(new_info, data)
            if (
                outcome.parts.comments_xml is not None
                and "word/comments.xml" not in entries
            ):
                zout.writestr("word/comments.xml", outcome.parts.comments_xml)
            for mw in outcome.media_writes:
                if mw.archive_path not in entries:
                    zout.writestr(mw.archive_path, mw.data)

        with zipfile.ZipFile(cand_out, "r") as zchk:
            bad = zchk.testzip()
            if bad is not None:
                raise InvariantViolationError(
                    f"Corrupted ZIP entry in candidate archive: {bad}"
                )
            chk_media = sorted(
                k for k in zchk.namelist() if k.startswith("word/media/")
            )
            if chk_media != expected_media:
                raise InvariantViolationError(
                    "Media file list changed unexpectedly during archive repackaging."
                )

        if not dry_run:
            shutil.copyfile(cand_out, target_docx)

        return PatchReport(
            target=str(target_docx),
            dry_run=dry_run,
            size_bytes=target_docx.stat().st_size,
            before_stats=outcome.before_stats,
            after_stats=outcome.after_stats,
            inserted=outcome.inserted,
            deleted=outcome.deleted,
            comments_added=outcome.comments_added,
            applied=outcome.applied,
            comments_removed=outcome.comments_removed,
            tables_inserted=outcome.tables_inserted,
            drawings_added=outcome.drawings_added,
            drawings_removed=outcome.drawings_removed,
            omath_removed=outcome.omath_removed,
            ole_objects_removed=outcome.ole_objects_removed,
            media_replaced=outcome.media_replaced,
        )
    finally:
        if own_tmp_dir is not None:
            own_tmp_dir.cleanup()


def render_report_markdown(report: PatchReport) -> str:
    """Format a PatchReport as human-readable Markdown."""
    mode = "DRY-RUN" if report.dry_run else "COMMITTED"
    lines = [
        f"# DOCX PATCH REPORT ({mode})",
        "",
        f"Target: {report.target}",
        f"Target size (bytes): {report.size_bytes}",
        f"Before: {asdict(report.before_stats)}",
        f"After:  {asdict(report.after_stats)}",
        (
            f"Inserted: {report.inserted}, Deleted: {report.deleted}, "
            f"Tables inserted: {report.tables_inserted}, "
            f"Drawings removed: {report.drawings_removed}, "
            f"oMath removed: {report.omath_removed}, "
            f"Media replaced: {report.media_replaced}, "
            f"Comments added: {report.comments_added}, "
            f"Comments removed: {report.comments_removed}"
        ),
        "",
        "## Applied edits",
        *report.applied,
    ]
    return "\n".join(lines)


def _build_parser() -> argparse.ArgumentParser:
    return argparse.ArgumentParser(
        prog="docx_patch.py",
        description=(
            "Apply exact-anchor OOXML edits and native Word comments to a .docx file."
        ),
        epilog=(
            "Exit codes: 0=ok, 2=invalid manifest/markup, "
            "3=file missing or Word lock present, "
            "4=anchor mismatch or protected node, 5=invariant violation."
        ),
    )


def _configure_args(parser: argparse.ArgumentParser) -> argparse.ArgumentParser:
    parser.add_argument("target_docx", type=Path, help="Path to target .docx file.")
    parser.add_argument(
        "manifest_json",
        type=Path,
        nargs="?",
        default=None,
        help="Path to JSON patch manifest (omitted when using --inspect).",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help=(
            "Read-only inspection of target .docx (stats, comments, tables, "
            "media, paragraphs, and text segments)."
        ),
    )
    parser.add_argument(
        "--candidate",
        type=Path,
        default=None,
        help="Optional path to keep the validated intermediate candidate .docx.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate anchors, XML, and assertions without overwriting target .docx.",
    )
    parser.add_argument(
        "--format",
        dest="output_format",
        type=OutputFormat,
        choices=list(OutputFormat),
        default=OutputFormat.JSON,
        help="Output report format: json or markdown (default: json).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Optional path to write report instead of stdout.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(encoding="utf-8", errors="replace")

    parser = _configure_args(_build_parser())
    args = parser.parse_args(argv)

    if args.inspect:
        try:
            inspect_report = inspect_docx_file(args.target_docx)
        except FileNotFoundError as exc:
            sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
            return 3
        except (zipfile.BadZipFile, etree.XMLSyntaxError, KeyError) as exc:
            sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
            return 5
        rendered = (
            json.dumps(asdict(inspect_report), ensure_ascii=False, indent=2)
            if args.output_format is OutputFormat.JSON
            else render_inspect_markdown(inspect_report)
        )
        if args.output is not None:
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(rendered + "\n", encoding="utf-8")
        else:
            sys.stdout.write(rendered + "\n")
        return 0

    if args.manifest_json is None:
        sys.stderr.write(
            "Error (ValueError): manifest_json is required unless --inspect is set.\n"
        )
        return 2

    try:
        manifest = load_manifest(args.manifest_json)
        report = apply_patch(
            args.target_docx,
            manifest,
            candidate_path=args.candidate,
            dry_run=args.dry_run,
            manifest_dir=args.manifest_json.parent,
        )
    except (ValueError, TypeError, json.JSONDecodeError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 2
    except (FileNotFoundError, DocxLockError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 3
    except (AnchorMatchError, ProtectedNodeError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 4
    except (InvariantViolationError, DocxPatchError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 5

    if args.output_format is OutputFormat.JSON:
        rendered = json.dumps(asdict(report), ensure_ascii=False, indent=2)
    else:
        rendered = render_report_markdown(report)

    if args.output is not None:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(rendered + "\n", encoding="utf-8")
    else:
        sys.stdout.write(rendered + "\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
