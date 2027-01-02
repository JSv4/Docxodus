"""Document content described as data, for :func:`docx_scalpel.create_docx`,
:meth:`DocxSession.insert_content` and :meth:`DocxSession.append_content`.

Content is a markdown string, one block, or a sequence of either::

    create_docx([
        "# Services Agreement",
        Paragraph("Effective January 2, 2027", alignment="center", italic=True),
        Table([["Service", "Fee"], ["Review", "$5,000"]], header_rows=1),
    ], author="Smith & Jones LLP", footer="Page {page} of {pages}")

A paragraph's text works the same way one level down: a string is inline markdown, and a list mixes
strings with :class:`Text`, :class:`Footnote`, :class:`PageNumber`, :class:`CrossReference` and
:class:`Image`. Measurements are twips unless a name says otherwise (1440 = 1 inch, 20 = 1 point).

Every class here is a plain value. A mapping in the JSON form of the shared content model
(``{"type": "paragraph", "text": "...", "alignment": "center"}``) is accepted wherever one of them is.
"""

from __future__ import annotations

import base64
from dataclasses import dataclass, field, fields
from enum import Enum
from typing import Any, ClassVar, Mapping, Sequence, Union

from .enums import LineSpacingRule, ListFormat, PageNumberField, ParagraphAlignment
from .types import FloatingImageLayout, ListLevelSpec, NumberFormat, PageSetupOp, ParagraphBorderEdge

__all__ = [
    "Cell", "Content", "CrossReference", "Footnote", "Heading", "HorizontalRule", "Image", "ListBlock",
    "ListItem", "Markdown", "PageBreak", "PageNumber", "Paragraph", "Section", "Style", "Table",
    "TableOfContents", "Text",
]


def _camel(name: str) -> str:
    head, *rest = name.split("_")
    return head + "".join(part.capitalize() for part in rest)


def to_wire(value: Any) -> Any:
    """``value`` in the JSON form of the content model."""
    if isinstance(value, _Wire):
        wire: dict[str, Any] = {"type": value._type} if value._type else {}
        for f in fields(value):  # type: ignore[arg-type]
            item = getattr(value, f.name)
            if item is not None:
                wire[_camel(f.name)] = to_wire(item)
        return wire
    if isinstance(value, (bytes, bytearray, memoryview)):
        return base64.b64encode(value).decode("ascii")
    if isinstance(value, Enum):
        return value.value
    if isinstance(value, Mapping):
        return {key: to_wire(item) for key, item in value.items()}
    if isinstance(value, Sequence) and not isinstance(value, str):
        return [to_wire(item) for item in value]
    converted = getattr(value, "to_wire", None)
    return converted() if converted is not None else value


class _Wire:
    """A value whose wire form is its fields, in camelCase, beside its ``type``."""

    __slots__ = ()
    _type: ClassVar[str] = ""


@dataclass(frozen=True, kw_only=True)
class _Font(_Wire):
    """Character formatting, as :class:`FormatOp` describes it."""

    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    strike: bool | None = None
    code: bool | None = None
    color: str | None = None
    run_style: str | None = None
    vert_align: str | None = None
    font_size_pts: float | None = None
    font_family: str | None = None
    highlight: str | None = None
    caps: bool | None = None
    small_caps: bool | None = None


@dataclass(frozen=True, kw_only=True)
class _TextFormat(_Font):
    """Paragraph formatting, as :class:`ParagraphFormatOp` describes it, and character formatting."""

    alignment: ParagraphAlignment | str | None = None
    indent_delta: int | None = None
    first_line_indent: int | None = None
    hanging_indent: int | None = None
    left_indent: int | None = None
    right_indent: int | None = None
    spacing_before: int | None = None
    spacing_after: int | None = None
    line_spacing: int | None = None
    line_spacing_rule: LineSpacingRule | str | None = None
    page_break_before: bool | None = None
    keep_next: bool | None = None
    keep_lines: bool | None = None
    widow_control: bool | None = None
    contextual_spacing: bool | None = None
    top_border: ParagraphBorderEdge | None = None
    bottom_border: ParagraphBorderEdge | None = None
    clear_borders: bool | None = None


# ─── Text ─────────────────────────────────────────────────────────────────────


@dataclass(frozen=True)
class Text(_Font):
    """Literal text (no markdown is read in it) with character formatting. ``link`` makes it a link: an
    address, or ``#name`` for a bookmark."""

    text: str
    link: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class PageNumber(_Font):
    """A page number, recomputed by Word on every page."""

    _type: ClassVar[str] = "pageNumber"
    field: PageNumberField | str | None = None
    format: NumberFormat | str | None = None


@dataclass(frozen=True)
class Footnote(_Wire):
    """A footnote (or ``endnote``) cited at this point, with its markdown text. Body content only."""

    _type: ClassVar[str] = "footnote"
    text: str
    endnote: bool | None = None


@dataclass(frozen=True)
class CrossReference(_Wire):
    """A reference to a bookmark that Word keeps current: its text, or its paragraph's number
    (``number_full_context`` gives ``2.1(a)``) or page. The switches are those of
    :class:`CrossReferenceOptions`."""

    _type: ClassVar[str] = "crossReference"
    bookmark: str
    hyperlink: bool | None = field(default=None, kw_only=True)
    reference_number: bool | None = field(default=None, kw_only=True)
    number_full_context: bool | None = field(default=None, kw_only=True)
    number_no_context: bool | None = field(default=None, kw_only=True)
    page_number: bool | None = field(default=None, kw_only=True)
    include_position: bool | None = field(default=None, kw_only=True)
    cached_page: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class Image(_Wire):
    """A picture, from its bytes: a block of its own, or an item in a paragraph's text. Without a size
    it has its natural one, but no wider than the text. ``alignment`` is for a block."""

    _type: ClassVar[str] = "image"
    image: bytes
    width_points: float | None = field(default=None, kw_only=True)
    height_points: float | None = field(default=None, kw_only=True)
    preserve_aspect: bool | None = field(default=None, kw_only=True)
    alt_text: str | None = field(default=None, kw_only=True)
    title: str | None = field(default=None, kw_only=True)
    placement: str | None = field(default=None, kw_only=True)
    floating_layout: FloatingImageLayout | None = field(default=None, kw_only=True)
    alignment: ParagraphAlignment | str | None = field(default=None, kw_only=True)


InlineItem = Union[str, Text, PageNumber, Footnote, CrossReference, Image, Mapping[str, Any]]
TextContent = Union[InlineItem, Sequence[InlineItem]]


# ─── Blocks ───────────────────────────────────────────────────────────────────


@dataclass(frozen=True)
class Markdown(_Wire):
    """Markdown, as a plain string is."""

    _type: ClassVar[str] = "markdown"
    text: str


@dataclass(frozen=True)
class Heading(_TextFormat):
    """A heading in the document's ``Heading1``-``Heading9`` style."""

    _type: ClassVar[str] = "heading"
    text: TextContent
    level: int = 1
    bookmark: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class Paragraph(_TextFormat):
    """A paragraph. ``style_id`` is a style the document defines or a Word built-in such as ``Title``,
    ``Subtitle`` or ``Quote``; ``bookmark`` names a target for links and cross-references."""

    _type: ClassVar[str] = "paragraph"
    text: TextContent = ""
    style_id: str | None = field(default=None, kw_only=True)
    bookmark: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class ListItem(_Wire):
    """A list item with ``items`` nested under it, in ``items_format`` when that is not the parent's."""

    text: TextContent
    items: Sequence["str | ListItem | Mapping[str, Any]"] | None = None
    items_format: ListFormat | str | None = field(default=None, kw_only=True)
    bookmark: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class ListBlock(_Wire):
    """A bulleted or numbered list. ``levels`` gives multilevel numbering (``1.`` / ``1.1`` / ``(a)``);
    ``continue_previous`` goes on from the list before this one."""

    _type: ClassVar[str] = "list"
    items: Sequence[str | ListItem | Mapping[str, Any]]
    format: ListFormat | str | None = None
    start: int | None = field(default=None, kw_only=True)
    continue_previous: bool | None = field(default=None, kw_only=True)
    levels: Sequence[ListLevelSpec | Mapping[str, Any]] | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class Cell(_Wire):
    """A table cell that needs more than a string: spans, a background, alignment, or block content."""

    content: "Content | None" = None
    col_span: int | None = field(default=None, kw_only=True)
    row_span: int | None = field(default=None, kw_only=True)
    fill: str | None = field(default=None, kw_only=True)
    alignment: ParagraphAlignment | str | None = field(default=None, kw_only=True)
    vertical_alignment: str | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class Table(_Wire):
    """A table, row by row; a cell is markdown, a number, ``None`` or a :class:`Cell`. Every row must fill
    the same number of columns. ``header_rows`` leading rows are bold, shaded and repeated on each page."""

    _type: ClassVar[str] = "table"
    rows: Sequence[Sequence[str | int | float | None | Cell | Mapping[str, Any]]]
    header_rows: int | None = field(default=None, kw_only=True)
    column_widths: Sequence[int] | None = field(default=None, kw_only=True)
    column_alignments: Sequence[ParagraphAlignment | str | None] | None = field(default=None, kw_only=True)
    style_id: str | None = field(default=None, kw_only=True)
    borderless: bool | None = field(default=None, kw_only=True)


@dataclass(frozen=True)
class PageBreak(_Wire):
    """What follows starts a new page."""

    _type: ClassVar[str] = "pageBreak"


@dataclass(frozen=True, kw_only=True)
class HorizontalRule(_Wire):
    """A line across the page; the fields are those of :class:`ParagraphBorderEdge`."""

    _type: ClassVar[str] = "horizontalRule"
    style: str | None = None
    size: int | None = None
    color: str | None = None
    space: int | None = None


@dataclass(frozen=True, kw_only=True)
class TableOfContents(_Wire):
    """A table of contents over the document's headings; the fields are those of
    :class:`TableOfContentsOptions`. ``title=""`` leaves the heading above it out."""

    _type: ClassVar[str] = "tableOfContents"
    levels: str | None = None
    title: str | None = None
    hyperlinks: bool | None = None
    hide_tab_and_page_numbers_in_web: bool | None = None
    use_outline_levels: bool | None = None
    right_tab_pos: int | None = None


@dataclass(frozen=True, kw_only=True)
class Section(_Wire):
    """Ends the section before it and starts a new one with its own page layout, headers and footers.
    What is left out carries over. Only content at the end of the document can hold one.

    ``start`` is ``nextPage`` (the default), ``continuous``, ``evenPage`` or ``oddPage``;
    ``page_numbering`` is ``{"start": 1, "format": "lowerRoman"}``."""

    _type: ClassVar[str] = "section"
    start: str | None = None
    page: PageSetupOp | Mapping[str, Any] | None = None
    page_numbering: Mapping[str, Any] | None = None
    header: "Content | None" = None
    footer: "Content | None" = None
    first_page_header: "Content | None" = None
    first_page_footer: "Content | None" = None
    even_page_header: "Content | None" = None
    even_page_footer: "Content | None" = None


@dataclass(frozen=True, kw_only=True)
class Style(_TextFormat):
    """A style to define, or a built-in one to change, for ``create_docx(styles={"Heading1": Style(...)})``.
    ``character=True`` makes a character style, for ``run_style``."""

    name: str | None = None
    based_on: str | None = None
    next: str | None = None
    character: bool | None = None


Block = Union[
    str, Markdown, Heading, Paragraph, ListBlock, Table, Image, PageBreak, HorizontalRule,
    TableOfContents, Section, Mapping[str, Any],
]
Content = Union[Block, Sequence[Block]]
