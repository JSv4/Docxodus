"""Creating documents from scratch (issue #2044): ``create_blank_docx``, ``create_docx``,
``append_content`` and ``insert_content``, each through the real host."""

from __future__ import annotations

import base64
import io
import re
import struct
import zipfile
import zlib
from dataclasses import fields

import pytest

from docx_scalpel import (
    Cell,
    CrossReference,
    DeliverableVerificationDecision,
    DocxodusTransportError,
    EditErrorCode,
    Footnote,
    FormatOp,
    Heading,
    HorizontalRule,
    Image,
    ListBlock,
    ListFormat,
    ListItem,
    ListLevelSpec,
    PageBreak,
    PageNumber,
    PageSetupOp,
    Paragraph,
    ParagraphAlignment,
    ParagraphBorderEdge,
    ParagraphFormatOp,
    Position,
    Section,
    Style,
    Table,
    TableOfContents,
    Text,
    create_blank_docx,
    create_docx,
    open_session,
    verify_deliverable,
)
from docx_scalpel.content import Content, to_wire


def png(width: int = 4, height: int = 2) -> bytes:
    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    rows = b"".join(b"\0" + b"\xff\x66\x44" * width for _ in range(height))
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b"")


def part(docx: bytes, name: str) -> str:
    with zipfile.ZipFile(io.BytesIO(docx)) as package:
        return package.read(name).decode("utf-8")


def markdown(docx: bytes) -> str:
    """The document as markdown without anchors, after checking that it is a valid one."""
    report = verify_deliverable(docx)
    assert report.decision is DeliverableVerificationDecision.PASSED, report.findings
    with open_session(docx) as session:
        return re.sub(r"\{#[^}]*\}\s?", "", session.project().markdown)


def test_draft_in_a_blank_document_save_and_reopen() -> None:
    with open_session(create_blank_docx()) as session:
        result = session.append_content("# Heading\n\nA paragraph.")
        assert result.success, result.error
        assert [anchor.kind for anchor in result.created] == ["h", "p"]
        above = session.insert_content(result.created[1].id, Position.BEFORE, [Paragraph("Between", bold=True)])
        assert above.success, above.error
        saved = session.save()

    assert markdown(saved) == "# Document\n\n# Heading\n\n**Between**\n\nA paragraph.\n\n"


def test_create_docx_from_markdown() -> None:
    docx = create_docx("# Hello\n\n- one\n- two\n\n| A | B |\n| - | - |\n| 1 | 2 |", footer="Page {page} of {pages}")

    text = markdown(docx)
    assert "# Hello" in text and "| 1 | 2 |" in text and "Page 1 of 1" in text
    assert "NUMPAGES" in part(docx, "word/footer1.xml")


def test_create_docx_with_every_block_and_option() -> None:
    docx = create_docx(
        [
            Image(png(), width_points=90, alt_text="Logo", alignment=ParagraphAlignment.CENTER),
            Paragraph("Engagement Letter", style_id="Title"),
            TableOfContents(levels="1-2"),
            PageBreak(),
            "# Terms",
            Heading("Fees", level=2, bookmark="fees"),
            Table([["Service", "Fee"], ["Review", 5000], [Cell("**Total**", fill="DDEBF7"), None]],
                  header_rows=1, column_alignments=[None, "right"]),
            ListBlock(["a", ListItem("b", items=["b1"], items_format="lowerLetterParenthesis")], ListFormat.DECIMAL),
            Paragraph(["See ", CrossReference("fees", number_full_context=True), Footnote("As *amended*."),
                       Text(" or sign", italic=True, color="#C00000"), "."],
                      alignment="justify", top_border=ParagraphBorderEdge(style="single")),
            HorizontalRule(style="double"),
            {"type": "paragraph", "text": "A mapping works too.", "keepNext": True},
            Section(page=PageSetupOp(landscape=True), header=Paragraph(["Exhibit ", PageNumber(format="upperLetter")])),
            "Exhibit text.",
        ],
        title="Engagement Letter", author="Smith LLP", font_family="Georgia", font_size_pts=10.5,
        page=PageSetupOp(size="a4"), styles={"Heading1": Style(color="000000", caps=True)},
        heading_numbering=[ListLevelSpec(0, text="%1."), {"text": "%1.%2"}],
        header="Confidential", first_page_header=[],
    )

    text = markdown(docx)
    assert "See 1.1" in text and "A mapping works too." in text and "Exhibit A" in text
    body = part(docx, "word/document.xml")
    assert 'w:w="11906"' in body and 'w:orient="landscape"' in body
    assert 'w:val="C00000"' in body
    assert "As " in part(docx, "word/footnotes.xml")
    assert "Georgia" in part(docx, "word/styles.xml")


def test_content_that_cannot_be_built_names_the_place() -> None:
    content: Content = ["ok", Table([["a", "b"], ["c"]])]

    with pytest.raises(DocxodusTransportError, match=r"^content\[1\]\.rows\[1\]: the row fills 1 columns") as raised:
        create_docx(content)
    assert raised.value.code == "invalid_argument"

    with open_session(create_blank_docx()) as session:
        version = session.get_version()
        result = session.append_content(content)
        assert not result.success and result.error is not None
        assert result.error.code is EditErrorCode.INVALID_CONTENT
        assert result.error.message.startswith("content[1].rows[1]: ")
        assert session.get_version() == version


def test_blocks_carry_the_fields_of_the_formatting_types() -> None:
    """``Paragraph(...)`` takes every ``FormatOp`` and ``ParagraphFormatOp`` field beside its own, so a
    field added to those types has to be added here."""
    formatting = {f.name for f in fields(FormatOp)} | {f.name for f in fields(ParagraphFormatOp)}
    assert formatting | {"text", "style_id", "bookmark"} == {f.name for f in fields(Paragraph)}
    assert formatting | {"name", "based_on", "next", "character"} == {f.name for f in fields(Style)}


def test_wire_form_is_camel_case_without_unset_fields() -> None:
    image = png()
    assert to_wire(Paragraph("x", font_size_pts=9, alignment=ParagraphAlignment.RIGHT, bold=False)) == {
        "type": "paragraph", "text": "x", "fontSizePts": 9, "alignment": "right", "bold": False,
    }
    assert to_wire([Table([["a", None]]), Image(image)]) == [
        {"type": "table", "rows": [["a", None]]},
        {"type": "image", "image": base64.b64encode(image).decode("ascii")},
    ]
