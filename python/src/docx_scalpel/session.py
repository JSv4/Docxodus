"""The public ``DocxSession`` class — Python wrapper over ``docxodus-pyhost``.

Every method mirrors a single ``DocxSessionOps`` C# entry point. The session
lives in the host's ``SessionRegistry`` until :meth:`DocxSession.close` is
called (or the host process exits). This is the load-bearing contract:
LLM-agent workflows issue dozens of small edits against one document and
must not pay the parse / Unid annotation / projection cost on every call.

Use the context-manager form whenever possible::

    with open_session(docx_bytes) as session:
        for placeholder in session.find_placeholders():
            session.replace_match(placeholder.match, "filled value")
        new_bytes = session.save()

A best-effort ``__del__`` finalizer closes a forgotten session, but the
context manager is the documented path — finalizers fire late and may
not run at all during interpreter shutdown.
"""

from __future__ import annotations

import base64
from contextlib import contextmanager
from typing import TYPE_CHECKING, Any, Callable, Iterable, Iterator, Mapping, Sequence

if TYPE_CHECKING:
    from types import TracebackType

from ._transport import call as _call
from .content import Content, Style, to_wire as _content_wire
from .enums import (
    ContextBoundary,
    DeletedTextSide,
    DiffFormat,
    HeaderFooterKind,
    HyperlinkKind,
    ListFormat,
    MutationBatchMode,
    MutationPreviewHtmlMode,
    DeliveryReceiptPrivacyProfile,
    PageNumberField,
    PlaceholderKinds,
    Position,
    ProjectionDepth,
    ProjectionScopes,
    RegexOptions,
    TrackedChangeMode,
    WhitespaceMode,
)
from .types import (
    AuthorityCategory,
    AnchorInfo,
    AnchorLocationsResult,
    AnchorTarget,
    AnnotationUpdate,
    BlockMetadata,
    BookmarkInfo,
    BulkEditResult,
    CharSpan,
    CommentListEntry,
    NoteListEntry,
    ContentControlFillOptions,
    ContentControlInfo,
    CrossBlockMatch,
    DocumentAnnotation,
    DocumentRange,
    DocxDiffConflict,
    DocxDiffConsolidatedRevision,
    DocxDiffConsolidateSettings,
    DocxDiffReviewer,
    DocxDiffBatchResult,
    DocxDiffProducts,
    DocxDiffRevision,
    DocxDiffSettings,
    DocxSessionSettings,
    RevisionIdentity,
    RevisionAuthorNameInfo,
    DeliverableVerificationResult,
    DeliverableVerificationRequest,
    DeliveryReceiptVerificationResult,
    RedlineReversibilityProof,
    EditError,
    EditResult,
    EditSummary,
    FillOptions,
    FindOptions,
    FormatOp,
    FormattingInspection,
    HtmlOptions,
    HyperlinkInfo,
    FloatingImageLayout,
    ImageCapabilities,
    ImageDimensions,
    ImageInsertOptions,
    ImageOccurrence,
    InlineSpan,
    ListLevelInfo,
    ListLevelSpec,
    ListMembership,
    MarkdownProjection,
    MutationBatchResult,
    DeliveryBundleResult,
    DeliveryEvidenceStatus,
    MutationBatchStep,
    MutationPreconditions,
    NumberFormat,
    PageSetupOp,
    ParagraphBorderEdge,
    ParagraphFormatOp,
    TabStop,
    TabStopsInfo,
    PageCitation,
    PageCitationRequest,
    PageMap,
    PageMapRegistrationResult,
    PageMapStatus,
    PackageManifest,
    PackageManifestInspectionLimits,
    CrossReferenceOptions,
    ReplaceOptions,
    RevisionListEntry,
    RevisionRepairProposal,
    RevisionRepairRequest,
    RevisionRepairResult,
    SectionInfo,
    SemanticChangeSet,
    StyleInfo,
    OutlineEntry,
    TemplatePlaceholder,
    TextMatch,
    TableBorderSpec,
    TableCellResolutionResult,
    TableInsertOptions,
    TableMetadataResult,
    TableRowOptions,
    TablePropertiesOp,
    CellPropertiesOp,
    TablePropertiesInfo,
)

__all__ = [
    "DocxSession",
    "open_session",
    "create_blank_docx",
    "create_docx",
    "ping",
    "convert_docx_to_html",
    "generate_package_manifest",
    "verify_deliverable",
    "prove_redline_reversibility",
    "docx_diff_compare",
    "docx_diff_compare_batch",
    "docx_diff_compare_products",
    "docx_diff_get_revisions",
    "docx_diff_get_edit_script",
    "docx_diff_get_semantic_changes",
    "docx_diff_accept_revisions",
    "docx_diff_reject_revisions",
    "docx_diff_consolidate",
    "docx_diff_get_conflicts",
    "docx_diff_get_consolidated_revisions",
    "docx_diff_get_consolidated_edit_script",
]


def ping() -> dict[str, Any]:
    """Round-trip the host. Returns ``{pong, version, dotnet, sessions}``."""
    return _call("ping")


def open_session(
    docx_bytes: bytes, settings: DocxSessionSettings | None = None
) -> "DocxSession":
    """Open a new ``DocxSession`` over the given DOCX bytes.

    The bytes are sent base64-encoded over the NDJSON channel. The host parses
    the OOXML, annotates Unids, builds the initial projection, and returns an
    integer handle. The session lives until you call :meth:`DocxSession.close`,
    exit the ``with`` block, or the host exits.
    """
    args: dict[str, Any] = {"docxB64": base64.b64encode(docx_bytes).decode("ascii")}
    if settings is not None:
        args["settings"] = settings.to_wire()
    handle = _call("open_session", args)
    if not isinstance(handle, int):
        raise TypeError(f"open_session: expected int handle, got {type(handle).__name__}: {handle!r}")
    return DocxSession(handle)


def create_blank_docx() -> bytes:
    """Create a blank Word document (one empty paragraph, US Letter) and return its bytes, ready for
    :func:`open_session`. The same document .NET's ``CreateBlankDocxBytes`` and npm's
    ``createBlankDocx`` make."""
    return _docx_bytes("create_blank_docx", {})


def create_docx(
    content: Content = (),
    *,
    title: str | None = None,
    subject: str | None = None,
    author: str | None = None,
    keywords: str | None = None,
    description: str | None = None,
    font_family: str | None = None,
    font_size_pts: float | None = None,
    styles: Mapping[str, Style | Mapping[str, Any]] | None = None,
    heading_numbering: Sequence[ListLevelSpec | Mapping[str, Any]] | None = None,
    page: PageSetupOp | Mapping[str, Any] | None = None,
    page_numbering: Mapping[str, Any] | None = None,
    header: Content | None = None,
    footer: Content | None = None,
    first_page_header: Content | None = None,
    first_page_footer: Content | None = None,
    even_page_header: Content | None = None,
    even_page_footer: Content | None = None,
) -> bytes:
    """Create a Word document from scratch and return its bytes::

        create_docx("# Hello\\n\\nA **first** paragraph.", footer="Page {page} of {pages}")

    ``content`` is markdown, or a list mixing markdown strings with the blocks of
    :mod:`docx_scalpel.content` (headings, paragraphs, lists, tables, images, page breaks, sections, a
    table of contents). Everything else is optional:

    * ``title``, ``subject``, ``author``, ``keywords``, ``description``: document properties. They are
      not printed in the document.
    * ``font_family``, ``font_size_pts``: the body font (Calibri 11 by default).
    * ``styles``: styles by id, e.g. ``{"Heading1": Style(color="000000")}``. A Word built-in's id
      changes its look; any other id defines a style for ``Paragraph(style_id=...)``.
    * ``heading_numbering``: automatic heading numbers, level by level, e.g.
      ``[{"text": "%1."}, {"text": "%1.%2"}]``.
    * ``page``, ``page_numbering``: e.g. ``PageSetupOp(size="a4", landscape=True)`` and
      ``{"start": 1, "format": "lowerRoman"}``.
    * ``header``, ``footer`` and the first-page and even-page pairs: content, in which ``{page}`` and
      ``{pages}`` are the page number and count, and a tab moves to the centre and right edge. An empty
      list makes a first page's header or footer blank.

    Content that cannot be built raises :class:`DocxodusTransportError` (code ``invalid_argument``)
    with its place in the message, e.g. ``content[2].rows[1]: ...``.
    """
    options = {
        "title": title, "subject": subject, "author": author, "keywords": keywords,
        "description": description, "fontFamily": font_family, "fontSizePts": font_size_pts,
        "styles": styles, "headingNumbering": heading_numbering, "page": page,
        "pageNumbering": page_numbering, "header": header, "footer": footer,
        "firstPageHeader": first_page_header, "firstPageFooter": first_page_footer,
        "evenPageHeader": even_page_header, "evenPageFooter": even_page_footer,
    }
    return _docx_bytes("create_docx", {
        "content": _content_wire(content),
        "options": {name: _content_wire(value) for name, value in options.items() if value is not None},
    })


def _docx_bytes(op: str, args: dict[str, Any]) -> bytes:
    result = _call(op, args)
    if not isinstance(result, Mapping) or not isinstance(result.get("docxB64"), str):
        raise TypeError(f"{op}: expected docxB64, got {result!r}")
    return base64.b64decode(result["docxB64"])


def convert_docx_to_html(
    data: bytes, options: HtmlOptions | None = None
) -> str:
    """Convert DOCX bytes to a self-contained HTML string (stateless).

    Mirrors the WASM/npm ``convertDocxToHtml``. Renders the bytes directly in
    the host without creating a persistent session — use
    :meth:`DocxSession.to_html` to render the current state of an already-open
    editing session instead.
    """
    args: dict[str, Any] = {"docxB64": base64.b64encode(data).decode("ascii")}
    if options is not None:
        args["options"] = options.to_wire()
    html = _call("convert_to_html", args)
    if not isinstance(html, str):
        raise TypeError(f"convert_to_html: expected str, got {type(html).__name__}")
    return html


def generate_package_manifest(
    data: bytes,
    limits: PackageManifestInspectionLimits | None = None,
) -> PackageManifest:
    """Generate a deterministic verification manifest directly from DOCX bytes.

    The operation is non-mutating. Invalid, malformed, and encrypted inputs return
    structured findings instead of raising an editable-package error. Supplying ``limits``
    lowers the inspection ceilings applied while reading an untrusted package.
    """
    args: dict[str, object] = {"docxB64": base64.b64encode(data).decode("ascii")}
    if limits is not None:
        args["limits"] = limits._to_wire()
    result = _call("generate_package_manifest", args)
    if not isinstance(result, Mapping):
        raise TypeError(f"generate_package_manifest: expected object, got {result!r}")
    return PackageManifest._from_wire(result)


def verify_deliverable(
    data: bytes,
    baseline: bytes | None = None,
    *,
    request: DeliverableVerificationRequest | None = None,
) -> DeliverableVerificationResult:
    """Run the bounded deliverable gate over exact supplied DOCX bytes.

    Malformed, encrypted, and safety-limited packages are represented by typed
    report findings rather than requiring the bytes to open as an editable session.
    When provided, ``baseline`` is compared as exact opening-package bytes. ``request``
    (issue #747) adds the full policy: options and inspection limits, the approved
    semantic and package changes, and companion renderer artifacts; omitted, the
    default policy applies. The host enforces every limit before decoding an artifact.
    """
    args: dict[str, Any] = {"docxB64": base64.b64encode(data).decode("ascii")}
    if baseline is not None:
        args["baselineB64"] = base64.b64encode(baseline).decode("ascii")
    if request is not None:
        args["request"] = request.to_wire()
    result = _call(
        "verify_deliverable",
        args,
    )
    if not isinstance(result, Mapping):
        raise TypeError(f"verify_deliverable: expected object, got {result!r}")
    return DeliverableVerificationResult._from_wire(result)


def verify_delivery_receipt(
    receipt_json: str,
    artifacts: Mapping[str, bytes] | None = None,
) -> DeliveryReceiptVerificationResult:
    """Verify a portable JSON delivery change receipt against supplied artifact bytes.

    The receipt travels as its JSON envelope string; ``artifacts`` maps each artifact id
    the receipt records to the exact bytes to re-hash against it. Omitted artifacts
    report ``MISSING``. Malformed input yields a structured invalid verdict with
    findings — never an exception from the host.
    """
    args: dict[str, object] = {"receiptJson": receipt_json}
    if artifacts is not None:
        args["artifactsB64"] = {
            artifact_id: base64.b64encode(content).decode("ascii")
            for artifact_id, content in artifacts.items()
        }
    result = _call("verify_delivery_receipt", args)
    if not isinstance(result, Mapping):
        raise TypeError(f"verify_delivery_receipt: expected object, got {result!r}")
    return DeliveryReceiptVerificationResult._from_wire(result)


def prove_redline_reversibility(
    baseline: bytes,
    intended_final: bytes,
    redline: bytes,
) -> RedlineReversibilityProof:
    """Prove a generated redline accepts to the intended final and rejects to the baseline.

    All three packages are required, and none of them is opened as an editable
    session: malformed, encrypted, and safety-limited inputs come back as typed proof
    findings. The two rebuilt packages stay in the host process — the proof carries
    their digests plus the divergences between them and each expected document.
    """
    result = _call(
        "prove_redline_reversibility",
        {
            "baselineB64": base64.b64encode(baseline).decode("ascii"),
            "intendedFinalB64": base64.b64encode(intended_final).decode("ascii"),
            "redlineB64": base64.b64encode(redline).decode("ascii"),
        },
    )
    if not isinstance(result, Mapping):
        raise TypeError(
            f"prove_redline_reversibility: expected object, got {result!r}"
        )
    return RedlineReversibilityProof._from_wire(result)


# ---------------------------------------------------------------------------
# DocxDiff — IR diff engine (stateless two-document compare)
# ---------------------------------------------------------------------------
#
# These mirror the .NET ``DocxDiff`` static facade and the WASM/npm
# ``docxDiffCompare`` / ``docxDiffGetRevisions`` / ``docxDiffGetEditScript``
# wrappers. ``DocxDiff`` is Docxodus' comparison engine (the only one since
# v11.0.0), whose differentiators
# are anchor-addressed revisions and the diff-as-data edit script. All three are
# stateless: pass two DOCX byte blobs, get the result — no session.


_UNSET: Any = object()
"""Sentinel distinguishing "title not given" from an explicit ``title=None``."""


def _diff_args(left: bytes, right: bytes, settings: DocxDiffSettings | None) -> dict[str, Any]:
    args: dict[str, Any] = {
        "leftB64": base64.b64encode(left).decode("ascii"),
        "rightB64": base64.b64encode(right).decode("ascii"),
    }
    if settings is not None:
        wire = settings.to_wire()
        if wire:
            args["settings"] = wire
    return args


def docx_diff_compare(
    left: bytes, right: bytes, settings: DocxDiffSettings | None = None
) -> bytes:
    """Compare two DOCX blobs; return a redlined DOCX (native tracked-changes markup).

    Mirrors .NET ``DocxDiff.Compare``. The result satisfies the redline
    contract: accepting its revisions yields ``right``, rejecting them yields
    ``left`` (at the per-block text level).

    This is the raw engine with its defaults, not the ``DocxCompare`` front door
    the ``redline`` CLI, the browser and the MCP compare tool use. Pending tracked
    changes in an input's headers, footers or unchanged notes are copied into the
    redline. To compare as Word's Compare does, pass
    ``DocxDiffSettings(pre_accept_input_revisions=True)``.
    """
    result = _call("docx_diff_compare", _diff_args(left, right, settings))
    if not isinstance(result, dict) or "docxB64" not in result:
        raise TypeError(f"docx_diff_compare: expected {{docxB64}}, got {result!r}")
    return base64.b64decode(result["docxB64"])


def docx_diff_compare_products(
    left: bytes,
    right: bytes,
    settings: DocxDiffSettings | None = None,
    products: Sequence[str] | None = None,
) -> DocxDiffProducts:
    """Compare two DOCX blobs ONCE and return every requested data product from
    that single memoized pass (issue #594).

    Mirrors .NET ``DocxDiff.CreateComparison``: where a review pipeline calling
    :func:`docx_diff_compare`, :func:`docx_diff_get_revisions`, and
    :func:`docx_diff_get_edit_script` separately pays for the alignment per call,
    this runs it once and serves each product from the same pass — with each
    product identical to its standalone counterpart.

    ``products`` selects from ``"redline"``, ``"revisions"``, ``"editScript"``,
    ``"semanticChanges"``; ``None`` selects all four. Unrequested products are
    ``None`` on the result.

    Like :func:`docx_diff_compare`, this runs the raw engine; pass
    ``DocxDiffSettings(pre_accept_input_revisions=True)`` to compare as Word does.
    """
    args = _diff_args(left, right, settings)
    if products is not None:
        args["products"] = list(products)
    result = _call("docx_diff_compare_products", args)
    if not isinstance(result, Mapping):
        raise TypeError(
            f"docx_diff_compare_products: expected object, got {type(result).__name__}"
        )
    semantic = result.get("semanticChanges")
    return DocxDiffProducts(
        redline=base64.b64decode(result["redlineB64"]) if "redlineB64" in result else None,
        revisions=tuple(
            DocxDiffRevision._from_wire(r) for r in result["revisions"]
        ) if "revisions" in result else None,
        edit_script=dict(result["editScript"]) if "editScript" in result else None,
        semantic_changes=SemanticChangeSet._from_wire(semantic) if semantic is not None else None,
    )


def docx_diff_compare_batch(
    baseline: bytes,
    candidates: Sequence[bytes] | Mapping[str, bytes],
    settings: DocxDiffSettings | None = None,
    products: Sequence[str] | None = None,
) -> tuple[DocxDiffBatchResult, ...]:
    """Compare ONE baseline against MANY candidates, reading the baseline once (issue #617).

    The read is the single largest stage of a comparison, so a fan-out — one negotiated
    draft against every counterparty's markup — otherwise re-reads the baseline for each
    one. Mirrors .NET ``DocxDiff.CreateSnapshot``: the baseline is read once and every
    candidate is compared against that snapshot. Each result is identical to what
    :func:`docx_diff_compare_products` returns for the same pair.

    ``candidates`` may be a sequence of blobs (named by index) or a mapping of name to
    blob. ``products`` selects as in :func:`docx_diff_compare_products`.

    A candidate that fails carries :attr:`DocxDiffBatchResult.error` instead of products;
    the rest of the batch still comes back.

    Like :func:`docx_diff_compare`, this runs the raw engine; pass
    ``DocxDiffSettings(pre_accept_input_revisions=True)`` to compare as Word does.
    """
    items = (
        list(candidates.items())
        if isinstance(candidates, Mapping)
        else [(str(i), blob) for i, blob in enumerate(candidates)]
    )
    args: dict[str, Any] = {
        "baselineB64": base64.b64encode(baseline).decode("ascii"),
        "candidates": [
            {"name": name, "docB64": base64.b64encode(blob).decode("ascii")}
            for name, blob in items
        ],
    }
    if settings is not None:
        wire = settings.to_wire()
        if wire:
            args["settings"] = wire
    if products is not None:
        args["products"] = list(products)

    result = _call("docx_diff_compare_batch", args)
    if not isinstance(result, Mapping) or not isinstance(result.get("results"), list):
        raise TypeError(
            f"docx_diff_compare_batch: expected {{results: [...]}}, got {result!r}"
        )

    out: list[DocxDiffBatchResult] = []
    for entry in result["results"]:
        name = str(entry.get("name", ""))
        if "error" in entry:
            out.append(DocxDiffBatchResult(name=name, error=str(entry["error"])))
            continue
        semantic = entry.get("semanticChanges")
        out.append(
            DocxDiffBatchResult(
                name=name,
                products=DocxDiffProducts(
                    redline=base64.b64decode(entry["redlineB64"])
                    if "redlineB64" in entry
                    else None,
                    revisions=tuple(
                        DocxDiffRevision._from_wire(r) for r in entry["revisions"]
                    )
                    if "revisions" in entry
                    else None,
                    edit_script=dict(entry["editScript"]) if "editScript" in entry else None,
                    semantic_changes=SemanticChangeSet._from_wire(semantic)
                    if semantic is not None
                    else None,
                ),
            )
        )
    return tuple(out)


def docx_diff_get_revisions(
    left: bytes, right: bytes, settings: DocxDiffSettings | None = None
) -> tuple[DocxDiffRevision, ...]:
    """Compare two DOCX blobs; return the anchor-addressed revision list.

    Mirrors .NET ``DocxDiff.GetRevisions`` — the diff-as-revisions view, where
    each revision additionally carries the left/right block anchors it derives
    from.
    """
    result = _call("docx_diff_get_revisions", _diff_args(left, right, settings))
    revisions = result.get("revisions", []) if isinstance(result, dict) else []
    return tuple(DocxDiffRevision._from_wire(r) for r in revisions)


def docx_diff_get_edit_script(
    left: bytes, right: bytes, settings: DocxDiffSettings | None = None
) -> str:
    """Compare two DOCX blobs; return the engine's edit script as a JSON string.

    Mirrors .NET ``DocxDiff.GetEditScriptJson`` — the diff-as-data
    differentiator: the anchor-addressed block-operation list as machine-readable
    JSON, suitable for storage, transport, and review tooling.
    """
    result = _call("docx_diff_get_edit_script", _diff_args(left, right, settings))
    if not isinstance(result, str):
        raise TypeError(
            f"docx_diff_get_edit_script: expected str, got {type(result).__name__}"
        )
    return result


def docx_diff_get_semantic_changes(
    left: bytes, right: bytes, settings: DocxDiffSettings | None = None
) -> SemanticChangeSet:
    """Compare two DOCX blobs using the stable semantic-change schema.

    The result is versioned and deterministic, classifies modeled document
    meaning, and retains changes to unknown package parts as opaque facts.
    """
    result = _call(
        "docx_diff_get_semantic_changes", _diff_args(left, right, settings)
    )
    if not isinstance(result, Mapping):
        raise TypeError(
            "docx_diff_get_semantic_changes: expected object, "
            f"got {type(result).__name__}"
        )
    return SemanticChangeSet._from_wire(result)


def docx_diff_accept_revisions(redline: bytes) -> bytes:
    """Accept every tracked revision in a redlined DOCX; return the resulting bytes.

    Materializes the "right"/revised side: ``docx_diff_accept_revisions(
    docx_diff_compare(left, right))`` equals ``right`` at the per-block text level.
    Mirrors .NET ``RevisionProcessor.AcceptRevisions`` via ``DocxDiffOps``. The
    byte-in, byte-out counterpart of :func:`docx_diff_compare` — together they let
    a caller verify the round-trip contract of the redline, not just its shape.
    """
    result = _call("docx_diff_accept_revisions", {"docxB64": base64.b64encode(redline).decode("ascii")})
    if not isinstance(result, dict) or "docxB64" not in result:
        raise TypeError(f"docx_diff_accept_revisions: expected {{docxB64}}, got {result!r}")
    return base64.b64decode(result["docxB64"])


def docx_diff_reject_revisions(redline: bytes) -> bytes:
    """Reject every tracked revision in a redlined DOCX; return the resulting bytes.

    Materializes the "left"/original side: ``docx_diff_reject_revisions(
    docx_diff_compare(left, right))`` equals ``left`` at the per-block text level.
    Mirrors .NET ``RevisionProcessor.RejectRevisions`` via ``DocxDiffOps``.
    """
    result = _call("docx_diff_reject_revisions", {"docxB64": base64.b64encode(redline).decode("ascii")})
    if not isinstance(result, dict) or "docxB64" not in result:
        raise TypeError(f"docx_diff_reject_revisions: expected {{docxB64}}, got {result!r}")
    return base64.b64decode(result["docxB64"])


# ---------------------------------------------------------------------------
# DocxDiff consolidate — multi-reviewer composite diff
# ---------------------------------------------------------------------------
#
# These mirror the .NET ``DocxDiff`` consolidate overloads and the WASM/npm
# ``docxDiffConsolidate`` / ``docxDiffGetConflicts`` /
# ``docxDiffGetConsolidatedRevisions`` / ``docxDiffGetConsolidatedEditScript``
# wrappers. All four are stateless: pass a base DOCX byte blob and a sequence
# of reviewer blobs, get the result — no session. Unlike the two-way
# ``docx_diff_*`` calls, all four run the ``DocxCompare.Consolidate`` front-door
# policy: the base and every reviewer are compared on their accepted view.


def _consolidate_args(
    base: bytes,
    reviewers: "Iterable[DocxDiffReviewer]",
    settings: "DocxDiffConsolidateSettings | None",
) -> dict[str, Any]:
    args: dict[str, Any] = {
        "baseB64": base64.b64encode(base).decode("ascii"),
        "reviewers": [
            {
                "author": r.author,
                "docB64": base64.b64encode(r.document).decode("ascii"),
            }
            for r in reviewers
        ],
    }
    if settings is not None:
        wire = settings.to_wire()
        if wire:
            args["settings"] = wire
    return args


def docx_diff_consolidate(
    base: bytes,
    reviewers: "Iterable[DocxDiffReviewer]",
    settings: "DocxDiffConsolidateSettings | None" = None,
) -> bytes:
    """Consolidate reviewer DOCX blobs onto a base; return a redlined DOCX.

    Mirrors .NET ``DocxCompare.Consolidate``. Diffs each reviewer's document
    against ``base``, merges the resulting edit scripts, resolves conflicts
    per ``settings.conflict_resolution``, and renders a single tracked-changes
    document. Accepting its revisions yields the consolidated result; rejecting
    them yields ``base`` with its own pending tracked changes accepted.

    Like the other consolidate calls, this compares the ACCEPTED view of
    ``base`` and of every reviewer, as Word's Compare does: tracked changes the
    inputs already carry (in the body, headers, footers and notes) are accepted
    first, so they never reach the redline under their original authors.
    ``preserve_input_revisions`` still turns that pre-accept off.
    """
    result = _call("docx_diff_consolidate", _consolidate_args(base, reviewers, settings))
    if not isinstance(result, dict) or "docxB64" not in result:
        raise TypeError(
            f"docx_diff_consolidate: expected {{docxB64}}, got {result!r}"
        )
    return base64.b64decode(result["docxB64"])


def docx_diff_get_conflicts(
    base: bytes,
    reviewers: "Iterable[DocxDiffReviewer]",
    settings: "DocxDiffConsolidateSettings | None" = None,
) -> tuple[DocxDiffConflict, ...]:
    """Consolidate reviewer blobs against ``base``; return the conflict list.

    Mirrors .NET ``DocxDiff.GetConflicts`` — the conflicts-as-data view: every
    base span where two or more reviewers made incompatible edits, with each
    reviewer's competing text and the resolution policy that would be applied
    under the current settings.
    """
    result = _call("docx_diff_get_conflicts", _consolidate_args(base, reviewers, settings))
    conflicts = result.get("conflicts", []) if isinstance(result, dict) else []
    return tuple(DocxDiffConflict._from_wire(c) for c in conflicts)


def docx_diff_get_consolidated_revisions(
    base: bytes,
    reviewers: "Iterable[DocxDiffReviewer]",
    settings: "DocxDiffConsolidateSettings | None" = None,
) -> tuple[DocxDiffConsolidatedRevision, ...]:
    """Consolidate reviewer blobs against ``base``; return the merged revision list.

    Mirrors .NET ``DocxDiff.GetConsolidatedRevisions`` — the revisions-as-data
    view of the consolidated edit script, where each revision additionally carries
    the conflict id (if any) it derives from.
    """
    result = _call(
        "docx_diff_get_consolidated_revisions",
        _consolidate_args(base, reviewers, settings),
    )
    revisions = result.get("revisions", []) if isinstance(result, dict) else []
    return tuple(DocxDiffConsolidatedRevision._from_wire(r) for r in revisions)


def docx_diff_get_consolidated_edit_script(
    base: bytes,
    reviewers: "Iterable[DocxDiffReviewer]",
    settings: "DocxDiffConsolidateSettings | None" = None,
) -> str:
    """Consolidate reviewer blobs against ``base``; return the edit script as JSON.

    Mirrors .NET ``DocxDiff.GetConsolidatedEditScriptJson`` — the merged
    anchor-addressed block-operation list as machine-readable JSON, suitable for
    storage, transport, and review tooling.
    """
    result = _call(
        "docx_diff_get_consolidated_edit_script",
        _consolidate_args(base, reviewers, settings),
    )
    if not isinstance(result, str):
        raise TypeError(
            f"docx_diff_get_consolidated_edit_script: expected str, "
            f"got {type(result).__name__}"
        )
    return result


class DocxSession:
    """Handle to one open document session inside ``docxodus-pyhost``.

    Construct via :func:`open_session`; never instantiate directly.
    """

    __slots__ = ("_handle", "_closed", "_active_preconditions")

    def __init__(self, handle: int) -> None:
        self._handle = handle
        self._closed = False
        self._active_preconditions: MutationPreconditions | None = None

    # -- lifecycle --------------------------------------------------------

    @property
    def handle(self) -> int:
        """Integer handle in the host's ``SessionRegistry``. Stable for the session lifetime."""
        return self._handle

    @property
    def is_closed(self) -> bool:
        return self._closed

    def close(self) -> None:
        """Release the session in the host's ``SessionRegistry``. Idempotent."""
        if self._closed:
            return
        self._closed = True
        try:
            _call("close_session", {"handle": self._handle})
        except Exception:  # noqa: BLE001 — close must never raise out of user code
            pass

    def __enter__(self) -> "DocxSession":
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        self.close()

    def __del__(self) -> None:
        # Best-effort finalizer for forgotten sessions. Never relied on.
        if not getattr(self, "_closed", True):
            try:
                self.close()
            except Exception:  # noqa: BLE001
                pass

    def __repr__(self) -> str:
        state = "closed" if self._closed else "open"
        return f"DocxSession(handle={self._handle}, {state})"

    # -- core IO ----------------------------------------------------------

    def save(self, persist_anchor_ids: bool | None = None) -> bytes:
        """Serialize the (mutated) document back to DOCX bytes. Does not close the session.

        ``persist_anchor_ids`` overrides the session's open-time
        :attr:`DocxSessionSettings.persist_anchor_ids` for this save only:
        ``True`` keeps the anchor-id bookkeeping in the bytes so a session opened
        over them later resolves the same anchor ids (an anchor-stable checkpoint,
        at a file-size cost); ``False`` strips it (a clean deliverable from a
        session opened anchor-stable); ``None`` (default) uses the session's setting.
        """
        args: dict[str, Any] = {}
        if persist_anchor_ids is not None:
            args["persistAnchorIds"] = persist_anchor_ids
        result = self._call("save", args)
        return base64.b64decode(result["docxB64"])

    def to_html(self, options: HtmlOptions | None = None) -> str:
        """Render this session's current (possibly edited) state to HTML."""
        args: dict[str, Any] = {}
        if options is not None:
            args["options"] = options.to_wire()
        html = self._call("session_to_html", args)
        if not isinstance(html, str):
            raise TypeError(f"session_to_html: expected str, got {type(html).__name__}")
        return html

    def set_tracked_changes(self, mode: TrackedChangeMode) -> None:
        """Switch how subsequent mutations are recorded (issue #304).

        Session configuration, not a document mutation: not undoable, and
        already-applied markup is never touched — switching to ``ACCEPT`` does
        not resolve existing revisions, and switching to ``RENDER_INLINE`` does
        not retroactively track prior direct edits.
        """
        self._call("set_tracked_changes", {"mode": mode.value})

    def set_revision_author(self, author: str | None) -> None:
        """Author stamped on subsequent tracked-change markup; ``None`` restores the ``"docxodus"`` default."""
        self._call("set_revision_author", {"revisionAuthor": author})

    def set_revision_identities(self, identities: Sequence[RevisionIdentity] | None) -> None:
        """Configure account ownership; None or empty restores the display-name comparison."""
        self._call("set_revision_identities", {
            "revisionIdentities": None if identities is None else [identity.to_wire() for identity in identities],
        })

    def get_revision_author_name_status(self, author: str | None = None) -> RevisionAuthorNameInfo:
        """Check whether the current or proposed display name is free, own or taken."""
        return RevisionAuthorNameInfo._from_wire(self._call("get_revision_author_name_status", {"author": author}))

    def undo(self) -> bool:
        """Undo one snapshot. Returns ``True`` if the undo ring had something to pop."""
        result = self._call("undo", {})
        return bool(result.get("success")) if isinstance(result, dict) else bool(result)

    def redo(self) -> bool:
        """Redo one snapshot. Returns ``True`` if the redo ring had something to pop."""
        result = self._call("redo", {})
        return bool(result.get("success")) if isinstance(result, dict) else bool(result)

    def get_version(self) -> int:
        """Return the monotonic version of the live document state."""
        result = self._call("get_version", {})
        if not isinstance(result, dict) or not isinstance(result.get("version"), int):
            raise TypeError(f"get_version: expected {{version: int}}, got {result!r}")
        return int(result["version"])

    def get_package_manifest(self) -> PackageManifest:
        """Inspect the current logical checkpoint without mutating the session."""
        result = self._call("get_package_manifest", {})
        if not isinstance(result, Mapping):
            raise TypeError(f"get_package_manifest: expected object, got {result!r}")
        return PackageManifest._from_wire(result)

    def verify_deliverable(
        self, request: DeliverableVerificationRequest | None = None
    ) -> DeliverableVerificationResult:
        """Verify this session's clean-save checkpoint.

        Initial package capture is enabled by default; when present, those exact
        opening bytes are used as the report baseline. ``request`` (issue #747) adds
        the full policy, expected deltas and companion artifacts; omitted, the default
        policy applies.
        """
        result = self._call(
            "verify_deliverable", {} if request is None else {"request": request.to_wire()}
        )
        if not isinstance(result, Mapping):
            raise TypeError(f"verify_deliverable: expected object, got {result!r}")
        return DeliverableVerificationResult._from_wire(result)

    def register_page_map(
        self, page_map: PageMap, expected_renderer_fingerprint: str | None = None
    ) -> PageMapRegistrationResult:
        """Register browser-produced pagination without mutating the document."""
        result = self._call(
            "register_page_map",
            {
                "pageMap": page_map.to_wire(),
                "expectedRendererFingerprint": expected_renderer_fingerprint,
            },
        )
        return PageMapRegistrationResult._from_wire(result)

    def get_page_map_status(
        self, citation: PageCitationRequest | None = None
    ) -> PageMapStatus:
        args: dict[str, Any] = {}
        if citation is not None:
            args["citation"] = citation.to_wire()
        return PageMapStatus._from_wire(self._call("get_page_map_status", args))

    def get_page_citation(
        self, anchor_id: str, citation: PageCitationRequest
    ) -> PageCitation:
        return PageCitation._from_wire(
            self._call(
                "get_page_citation",
                {"anchorId": anchor_id, "citation": citation.to_wire()},
            )
        )

    def execute_batch(
        self,
        steps: Iterable[MutationBatchStep],
        mode: MutationBatchMode = MutationBatchMode.ATOMIC,
        *,
        transaction_id: str | None = None,
    ) -> MutationBatchResult:
        """Execute mutations atomically by default, or explicitly retain partial successes.

        ``transaction_id`` (a non-blank string of at most 256 Unicode scalar values) makes
        the batch safe to retry after a lost response: the session's journal replays the
        original result for an identical retry without executing again, refuses the id for a
        different batch with ``transaction_conflict``, and reports the identity on
        ``result.transaction``. The id is scoped to this open session and this transport.
        """
        args: dict[str, Any] = {"mode": mode.value, "steps": [step.to_wire() for step in steps]}
        if transaction_id is not None:
            args["transactionId"] = transaction_id
        result = self._call("execute_batch", args)
        if not isinstance(result, Mapping):
            raise TypeError(f"execute_batch: expected object, got {result!r}")
        return MutationBatchResult._from_wire(result)

    def preview_batch(
        self,
        steps: Iterable[MutationBatchStep],
        mode: MutationBatchMode = MutationBatchMode.ATOMIC,
        *,
        html_mode: MutationPreviewHtmlMode | str = MutationPreviewHtmlMode.NONE,
        html_anchor_id: str | None = None,
        retain: bool = False,
    ) -> MutationBatchResult:
        """Predict a batch on a complete clone without touching this live session.

        ``atomic`` is the safe default; choose ``best_effort`` explicitly to inspect
        partial-success semantics. Optional ``scoped``/``full`` HTML is rendered only
        from the predicted shadow package. ``html_mode`` accepts a
        :class:`MutationPreviewHtmlMode` or its wire string.

        ``retain=True`` keeps a successful preview's exact result package so
        :meth:`commit_preview` can later apply it as previewed; the receipt then carries
        ``result.retention``. Retention is bounded (count, bytes and time) and cleared
        when the session closes.
        """
        try:
            html = MutationPreviewHtmlMode(html_mode)
        except ValueError:
            raise ValueError(f"unknown preview html mode: {html_mode}") from None
        result = self._call(
            "preview_batch",
            {
                "mode": mode.value,
                "steps": [step.to_wire() for step in steps],
                "htmlMode": html.value,
                "htmlAnchorId": html_anchor_id,
                "retain": retain,
            },
        )
        if not isinstance(result, Mapping):
            raise TypeError(f"preview_batch: expected object, got {result!r}")
        return MutationBatchResult._from_wire(result)

    def get_delivery_evidence_status(self) -> DeliveryEvidenceStatus:
        """What the host-owned delivery evidence recorder holds (issue #748).

        ``enabled`` is ``False``, with the reason, unless the session was opened with
        ``DocxSessionSettings(capture_delivery_evidence=True)``.
        """
        result = self._call("get_delivery_evidence_status", {})
        if not isinstance(result, Mapping):
            raise TypeError(f"get_delivery_evidence_status: expected object, got {result!r}")
        return DeliveryEvidenceStatus._from_wire(result)

    def build_delivery_receipt(
        self,
        *,
        privacy_profile: DeliveryReceiptPrivacyProfile | str = DeliveryReceiptPrivacyProfile.HASH_AND_SUMMARY,
        fail_on_unexpected_changes: bool = False,
    ) -> DeliveryBundleResult:
        """Build the receipt-bearing delivery of this session.

        The shared bundle service returns the clean current package (``final-docx``), the
        source-to-delivered semantic delta and the change receipt (``change-receipt``) minted
        from the captured evidence; verify it with :func:`verify_delivery_receipt` against the
        returned artifact bytes. A history that cannot be attested yields an ``incomplete``
        bundle whose receipt artifact carries the reason, and ``result.evidence`` says why.
        """
        try:
            profile = DeliveryReceiptPrivacyProfile(privacy_profile)
        except ValueError:
            raise ValueError(f"unknown privacy profile: {privacy_profile}") from None
        result = self._call(
            "build_delivery_receipt",
            {
                "options": {
                    "privacyProfile": profile.value,
                    "failOnUnexpectedChanges": fail_on_unexpected_changes,
                },
            },
        )
        if not isinstance(result, Mapping):
            raise TypeError(f"build_delivery_receipt: expected object, got {result!r}")
        return DeliveryBundleResult._from_wire(result)

    def commit_preview(
        self,
        preview_id: str,
        *,
        transaction_id: str | None = None,
    ) -> MutationBatchResult:
        """Make a preview retained by :meth:`preview_batch` the live document, as previewed.

        The previewed package is restored byte-for-byte as one undo step, so the generated
        anchor ids, timestamps and ``package_hash`` are exactly those the preview reported.
        The commit is guarded: it refuses with ``preview_stale`` (editing nothing) when the
        session's version, package content, tracked-changes mode or revision author moved
        since the preview, and with ``preview_not_found`` once the preview expired, was
        evicted, or was already committed. ``transaction_id`` makes a retry after a lost
        response safe, exactly as for :meth:`execute_batch`.
        """
        args: dict[str, Any] = {"previewId": preview_id}
        if transaction_id is not None:
            args["transactionId"] = transaction_id
        result = self._call("commit_preview", args)
        if not isinstance(result, Mapping):
            raise TypeError(f"commit_preview: expected object, got {result!r}")
        return MutationBatchResult._from_wire(result)

    def check_preconditions(self, preconditions: MutationPreconditions) -> EditResult:
        """Evaluate guards without mutating the document or advancing its version."""
        return EditResult._from_wire(
            self._call("check_preconditions", {"preconditions": preconditions.to_wire()})
        )

    @contextmanager
    def preconditioned(
        self, preconditions: MutationPreconditions
    ) -> Iterator["DocxSession"]:
        """Attach guards to each mutation request made inside the context.

        The host evaluates them immediately before that request's mutation. Nested
        contexts restore the previous guard on exit. A session should not be shared
        across threads while a precondition context is active.
        """
        previous = self._active_preconditions
        self._active_preconditions = preconditions
        try:
            yield self
        finally:
            self._active_preconditions = previous

    # -- projection -------------------------------------------------------

    def project(self) -> MarkdownProjection:
        """Full-document anchor-addressed markdown projection."""
        return MarkdownProjection._from_wire(self._call("project", {}))

    def project_anchor(
        self,
        anchor_id: str,
        depth: ProjectionDepth | None = None,
        citation: PageCitationRequest | None = None,
    ) -> MarkdownProjection:
        """Scoped re-projection rooted at ``anchor_id``."""
        # An omitted depth takes the engine's default (SUBTREE_AND_FOLLOWING_SIBLINGS).
        args: dict[str, Any] = {"anchorId": anchor_id}
        if depth is not None:
            args["depth"] = int(depth)
        if citation is not None:
            args["citation"] = citation.to_wire()
        return MarkdownProjection._from_wire(self._call("project_anchor", args))

    # -- discovery: grep + find -------------------------------------------

    def grep(
        self,
        pattern: str,
        regex_options: RegexOptions = RegexOptions.NONE,
        scope: ProjectionScopes = ProjectionScopes.BODY,
        context_chars: int | None = None,
        whitespace: WhitespaceMode = WhitespaceMode.PRESERVE,
        boundary: ContextBoundary = ContextBoundary.CHAR,
        citation: PageCitationRequest | None = None,
        max_results: int | None = None,
    ) -> tuple[TextMatch, ...]:
        """Regex search over the projection. ``context_chars`` omitted takes the engine's
        default (80); ``max_results`` returns at most that many matches, in document order.

        A ``w:tab`` is one character, ``"\\t"``, of the searched text and of every span, as the
        projection prints it, so ``"\\t"`` matches a tab and a phrase copied from the projection
        across a tab matches."""
        args: dict[str, Any] = {
            "pattern": pattern,
            "regexOptions": int(regex_options),
            "scope": int(scope),
            "whitespace": int(whitespace),
            "boundary": int(boundary),
        }
        if context_chars is not None:
            args["contextChars"] = context_chars
        if max_results is not None:
            args["maxResults"] = max_results
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call(
            "grep",
            args,
        )
        return tuple(TextMatch._from_wire(m) for m in result)

    def grep_cross_block(
        self,
        pattern: str,
        regex_options: RegexOptions = RegexOptions.NONE,
        scope: ProjectionScopes = ProjectionScopes.BODY,
        context_chars: int | None = None,
        whitespace: WhitespaceMode = WhitespaceMode.PRESERVE,
        boundary: ContextBoundary = ContextBoundary.CHAR,
        citation: PageCitationRequest | None = None,
        max_results: int | None = None,
    ) -> tuple[CrossBlockMatch, ...]:
        args: dict[str, Any] = {
            "pattern": pattern,
            "regexOptions": int(regex_options),
            "scope": int(scope),
            "whitespace": int(whitespace),
            "boundary": int(boundary),
        }
        if context_chars is not None:
            args["contextChars"] = context_chars
        if max_results is not None:
            args["maxResults"] = max_results
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call(
            "grep_cross_block",
            args,
        )
        return tuple(CrossBlockMatch._from_wire(m) for m in result)

    def find_placeholders(
        self,
        kinds: PlaceholderKinds | None = None,
        scope: ProjectionScopes | None = None,
        context_chars: int | None = None,
        boundary: ContextBoundary | None = None,
        citation: PageCitationRequest | None = None,
    ) -> tuple[TemplatePlaceholder, ...]:
        # An omitted argument takes the engine's default: all kinds, the body, 80 characters of
        # context cut at a character.
        args: dict[str, Any] = {}
        if kinds is not None:
            args["kinds"] = int(kinds)
        if scope is not None:
            args["scope"] = int(scope)
        if boundary is not None:
            args["boundary"] = int(boundary)
        if context_chars is not None:
            args["contextChars"] = context_chars
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call(
            "find_placeholders",
            args,
        )
        return tuple(TemplatePlaceholder._from_wire(p) for p in result)

    def remaining_placeholders(
        self, kinds: PlaceholderKinds | None = None
    ) -> tuple[TemplatePlaceholder, ...]:
        args: dict[str, Any] = {} if kinds is None else {"kinds": int(kinds)}
        result = self._call("remaining_placeholders", args)
        return tuple(TemplatePlaceholder._from_wire(p) for p in result)

    def fill_placeholders(
        self,
        picker: Callable[[TemplatePlaceholder], str | None],
        options: FillOptions | None = None,
    ) -> BulkEditResult:
        """Picker-driven template fill — Python mirror of C# ``DocxSession.FillPlaceholders``.

        For every placeholder matching ``options.kinds``, invokes ``picker`` and,
        if the picker returns a non-``None`` string, replaces the placeholder
        (with optional ``$``-prefix preservation per ``options.preserve_dollar_prefix``).
        Iterates until no more placeholders match (or until ``options.max_passes``
        is reached, or a pass makes zero state changes).

        Bundles the three foot-guns every template-fill agent re-implements:

        - **Reverse-offset ordering** across matches within the same paragraph so
          earlier-offset spans stay valid after later edits land.
        - **``$``-prefix preservation** — when a match starts with ``$`` and the
          picker's return value doesn't, the ``$`` is prepended (so ``$[___]`` →
          ``$0.20`` instead of ``0.20``). Disable via ``preserve_dollar_prefix=False``.
        - **Multi-pass convergence** — ``find_placeholders`` returns innermost
          brackets only; stripping one layer can surface a previously-nested outer
          layer. The loop iterates up to ``max_passes`` (default 8) until a pass
          makes no changes.

        The loop runs entirely in Python (no new wire op) — same primitives the
        TypeScript wrapper uses. The picker may be invoked more than once for the
        same logical placeholder when ``options.kinds`` includes
        :attr:`PlaceholderKinds.ALTERNATIVE_CLAUSE` and inner brackets are
        stripped between passes; pickers must therefore be deterministic on
        ``p.match.text`` (return the same result for the same input text).
        Non-deterministic pickers can produce inconsistent fills.

        Returns a :class:`BulkEditResult` with ``filled`` / ``skipped`` / ``passes``
        counts plus ``unfilled`` (placeholders the picker said ``None`` to,
        deduplicated across passes) and ``errors`` (per-replacement failures).
        Raises ``ValueError`` if ``options.max_passes <= 0`` — matches the
        ``ArgumentOutOfRangeException`` the C# API throws.

        See ``docs/architecture/docx_mutation_api.md#fillplaceholders``.
        """
        opts = options or FillOptions()
        if opts.max_passes <= 0:
            raise ValueError("FillOptions.max_passes must be > 0")

        filled = 0
        work_passes = 0
        errors: list[EditError] = []
        unfilled: list[TemplatePlaceholder] = []
        seen_skip_keys: set[tuple[str, int, int]] = set()

        for pass_num in range(1, opts.max_passes + 1):
            placeholders = sorted(
                self.find_placeholders(
                    opts.kinds, opts.scope, opts.context_chars, opts.boundary
                ),
                key=lambda p: (p.match.enclosing_anchor.id, p.match.span.start),
                reverse=True,
            )
            if not placeholders:
                break

            pass_changes = 0
            for p in placeholders:
                pick = picker(p)
                if pick is None:
                    key = (p.match.enclosing_anchor.id, p.match.span.start, p.match.span.length)
                    if key not in seen_skip_keys:
                        seen_skip_keys.add(key)
                        unfilled.append(p)
                    continue

                replacement = pick
                if (
                    opts.preserve_dollar_prefix
                    and p.match.text.startswith("$")
                    and not replacement.startswith("$")
                ):
                    replacement = "$" + replacement

                r = self.replace_match(p.match, replacement)
                if r.success:
                    filled += 1
                    pass_changes += 1
                elif r.error is not None:
                    errors.append(r.error)

            if pass_changes > 0:
                work_passes = pass_num
            if pass_changes == 0:
                break

        # Recompute post-loop so callers can assert `still_present == 0` as the
        # single-call "is the template done?" check (mirrors C# field added in #191).
        still_present = len(
            self.find_placeholders(opts.kinds, opts.scope, opts.context_chars, opts.boundary)
        )

        return BulkEditResult(
            filled=filled,
            skipped=len(unfilled),
            passes=work_passes,
            still_present=still_present,
            unfilled=tuple(unfilled),
            errors=tuple(errors),
        )

    def find_by_text(self, needle: str, options: FindOptions | None = None) -> AnchorTarget | None:
        args: dict[str, Any] = {"needle": needle}
        if options is not None:
            args["options"] = options.to_wire()
        result = self._call("find_by_text", args)
        return AnchorTarget._from_wire(result) if result else None

    def find_all_by_text(
        self, needle: str, options: FindOptions | None = None
    ) -> tuple[AnchorTarget, ...]:
        args: dict[str, Any] = {"needle": needle}
        if options is not None:
            args["options"] = options.to_wire()
        result = self._call("find_all_by_text", args)
        return tuple(AnchorTarget._from_wire(a) for a in result)

    def find_by_regex(
        self,
        pattern: str,
        regex_options: RegexOptions | None = None,
        options: FindOptions | None = None,
    ) -> tuple[AnchorTarget, ...]:
        args: dict[str, Any] = {"pattern": pattern}
        if regex_options is not None:
            args["regexOptions"] = int(regex_options)
        if options is not None:
            args["options"] = options.to_wire()
        result = self._call("find_by_regex", args)
        return tuple(AnchorTarget._from_wire(a) for a in result)

    def find_by_kind(
        self,
        kind: str,
        scope: str | None = None,
        citation: PageCitationRequest | None = None,
    ) -> tuple[AnchorTarget, ...]:
        args: dict[str, Any] = {"kind": kind}
        if scope is not None:
            args["scope"] = scope
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call("find_by_kind", args)
        return tuple(AnchorTarget._from_wire(a) for a in result)

    def find_by_annotation(
        self, annotation_id: str, citation: PageCitationRequest | None = None
    ) -> tuple[AnchorTarget, ...]:
        args: dict[str, Any] = {"annotationId": annotation_id}
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call("find_by_annotation", args)
        return tuple(AnchorTarget._from_wire(a) for a in result)

    def find_by_label(
        self, label_id: str, citation: PageCitationRequest | None = None
    ) -> Mapping[str, tuple[AnchorTarget, ...]]:
        args: dict[str, Any] = {"labelId": label_id}
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call("find_by_label", args)
        return {
            ann_id: tuple(AnchorTarget._from_wire(a) for a in anchors)
            for ann_id, anchors in result.items()
        }

    def find_by_bookmark(
        self, bookmark_name: str, citation: PageCitationRequest | None = None
    ) -> tuple[AnchorTarget, ...]:
        args: dict[str, Any] = {"bookmarkName": bookmark_name}
        if citation is not None:
            args["citation"] = citation.to_wire()
        result = self._call("find_by_bookmark", args)
        return tuple(AnchorTarget._from_wire(a) for a in result)

    def list_hyperlinks(self, scopes: ProjectionScopes = ProjectionScopes.ALL) -> tuple[HyperlinkInfo, ...]:
        result = self._call("list_hyperlinks", {"scope": int(scopes)})
        return tuple(HyperlinkInfo._from_wire(item) for item in result)

    def add_hyperlink(self, anchor_id: str, span: CharSpan, kind: HyperlinkKind,
                      target: str) -> EditResult:
        return EditResult._from_wire(self._call("add_hyperlink", {
            "anchorId": anchor_id, "startOffset": span.start, "length": span.length,
            "kind": kind.value, "target": target,
        }))

    def update_hyperlink(self, hyperlink_id: str, kind: HyperlinkKind,
                         target: str) -> EditResult:
        return EditResult._from_wire(self._call("update_hyperlink", {
            "hyperlinkId": hyperlink_id, "kind": kind.value, "target": target,
        }))

    def remove_hyperlink(self, hyperlink_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("remove_hyperlink", {"hyperlinkId": hyperlink_id}))

    def get_image_capabilities(self) -> ImageCapabilities:
        """Return versioned runtime facts; this does not claim decoding, file, or network support."""
        return ImageCapabilities._from_wire(self._call("get_image_capabilities", {}))

    def list_images(self, scopes: ProjectionScopes = ProjectionScopes.ALL) -> tuple[ImageOccurrence, ...]:
        result = self._call("list_images", {"scope": int(scopes)})
        return tuple(ImageOccurrence._from_wire(item) for item in result)

    def insert_image(self, anchor_id: str, character_offset: int, image_bytes: bytes,
                     options: ImageInsertOptions | None = None) -> EditResult:
        return EditResult._from_wire(self._call("insert_image", {
            "anchorId": anchor_id, "characterOffset": character_offset,
            "imageBase64": base64.b64encode(image_bytes).decode("ascii"),
            "options": (options or ImageInsertOptions()).to_wire(),
        }))

    def replace_image(self, image_id: str, image_bytes: bytes) -> EditResult:
        return EditResult._from_wire(self._call("replace_image", {
            "imageId": image_id, "imageBase64": base64.b64encode(image_bytes).decode("ascii"),
        }))

    def embed_linked_image(self, image_id: str, image_bytes: bytes) -> EditResult:
        """Convert an external linked picture into an embedded one using bytes the caller
        fetched; the session never reaches the network itself."""
        return EditResult._from_wire(self._call("embed_linked_image", {
            "imageId": image_id, "imageBase64": base64.b64encode(image_bytes).decode("ascii"),
        }))

    def set_image_dimensions(self, image_id: str, dimensions: ImageDimensions) -> EditResult:
        return EditResult._from_wire(self._call("set_image_dimensions", {
            "imageId": image_id, "dimensions": dimensions.to_wire(),
        }))

    def set_image_metadata(self, image_id: str, alt_text: str | None,
                           title: str | None) -> EditResult:
        return EditResult._from_wire(self._call("set_image_metadata", {
            "imageId": image_id, "altText": alt_text, "title": title,
        }))

    def set_image_floating_layout(self, image_id: str,
                                  layout: FloatingImageLayout) -> EditResult:
        return EditResult._from_wire(self._call("set_image_floating_layout", {
            "imageId": image_id, "layout": layout.to_wire(),
        }))

    def remove_image(self, image_id: str) -> EditResult:
        return EditResult._from_wire(self._call("remove_image", {"imageId": image_id}))

    def list_content_controls(
        self, scopes: ProjectionScopes = ProjectionScopes.ALL
    ) -> tuple[ContentControlInfo, ...]:
        result = self._call("list_content_controls", {"scope": int(scopes)})
        return tuple(ContentControlInfo._from_wire(item) for item in result)

    def fill_content_control_text(self, anchor_id: str, text: str,
                                  options: ContentControlFillOptions | None = None) -> EditResult:
        return EditResult._from_wire(self._call("fill_content_control_text", {
            "anchorId": anchor_id, "text": text,
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def fill_content_control_rich_text(
        self, anchor_id: str, markdown: str,
        options: ContentControlFillOptions | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("fill_content_control_rich_text", {
            "anchorId": anchor_id, "markdown": markdown,
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def set_content_control_checked(
        self, anchor_id: str, checked: bool,
        options: ContentControlFillOptions | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("set_content_control_checked", {
            "anchorId": anchor_id, "checked": checked,
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def set_content_control_date(
        self, anchor_id: str, value: str, display_text: str | None = None,
        options: ContentControlFillOptions | None = None,
    ) -> EditResult:
        """Fill a date control with an ISO-8601 date or timestamp.

        The control stores the calendar day the value is written with at midnight UTC and
        keeps no time of day, so ``"2032-03-04T01:00:00+05:00"`` stores ``2032-03-04``.
        Without ``display_text`` the control shows that day in its own format and language, as the
        desktop word processor shows a picked date (for example "15 December 2026"); a non-Gregorian
        calendar, or a language whose usual calendar is another one, shows ``yyyy-MM-dd``.
        """
        return EditResult._from_wire(self._call("set_content_control_date", {
            "anchorId": anchor_id, "value": value, "displayText": display_text,
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def select_content_control_item(
        self, anchor_id: str, value: str,
        options: ContentControlFillOptions | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("select_content_control_item", {
            "anchorId": anchor_id, "value": value,
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def fill_content_control_picture(
        self, anchor_id: str, image_bytes: bytes,
        options: ContentControlFillOptions | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("fill_content_control_picture", {
            "anchorId": anchor_id,
            "imageBase64": base64.b64encode(image_bytes).decode("ascii"),
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def add_repeating_section_item(
        self, section_anchor_id: str, after_item_anchor_id: str | None = None,
        options: ContentControlFillOptions | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("add_repeating_section_item", {
            "sectionAnchorId": section_anchor_id, "afterItemAnchorId": after_item_anchor_id,
            "options": (options or ContentControlFillOptions()).to_wire(),
        }))

    def remove_repeating_section_item(self, item_anchor_id: str) -> EditResult:
        return EditResult._from_wire(self._call(
            "remove_repeating_section_item", {"itemAnchorId": item_anchor_id}))

    def list_bookmarks(self, scopes: ProjectionScopes = ProjectionScopes.ALL) -> tuple[BookmarkInfo, ...]:
        result = self._call("list_bookmarks", {"scope": int(scopes)})
        return tuple(BookmarkInfo._from_wire(item) for item in result)

    def add_bookmark(self, name: str, range: DocumentRange) -> EditResult:
        return EditResult._from_wire(self._call("add_bookmark", {"name": name, **range.to_wire()}))

    def rename_bookmark(self, name: str, new_name: str) -> EditResult:
        return EditResult._from_wire(
            self._call("rename_bookmark", {"name": name, "newName": new_name}))

    def move_bookmark(self, name: str, range: DocumentRange) -> EditResult:
        return EditResult._from_wire(self._call("move_bookmark", {"name": name, **range.to_wire()}))

    def remove_bookmark(self, name: str) -> EditResult:
        return EditResult._from_wire(self._call("remove_bookmark", {"name": name}))

    def update_fields(
        self,
        range: DocumentRange | None = None,
        pages: Mapping[str, str | int] | None = None,
        tables_of_contents_only: bool = False,
    ) -> EditResult:
        """Word's Update Field (F9). Tables of contents are built again from the headings (``TOC
        n`` entries, hyperlinks per ``\\h``, a ``PAGEREF`` to a hidden ``_Toc`` bookmark on each
        heading); ``REF`` fields take their bookmark's current text or number; ``PAGEREF`` fields
        take the page from ``pages`` (keyed by anchor id or unid); ``SEQ`` fields are numbered
        again. ``range`` limits it to the fields that start in those paragraphs; without it every
        field in the body is updated. A field it cannot work out exactly keeps its result, and the
        document stops asking Word to update fields on open only when none is left that needs it. ``tables_of_contents_only`` is Word's Update Table. One undo step (none when there is
        nothing to update); refused while changes are tracked."""
        args: dict[str, Any] = {}
        if range is not None:
            args["range"] = range.to_wire()
        if pages is not None:
            args["pages"] = {key: str(value) for key, value in pages.items()}
        if tables_of_contents_only:
            args["tablesOfContentsOnly"] = True
        return EditResult._from_wire(self._call("update_fields", args))

    def add_reference_bookmark(self, anchor_id: str) -> EditResult:
        """The hidden ``_Ref`` bookmark over the whole paragraph ``anchor_id`` (its text, not its
        list number), what Word makes for a cross-reference to a heading or numbered item. One
        that already spans it is reused and nothing changes; otherwise it is one undo step. The
        name is in ``EditResult.bookmark_name``, ready for ``insert_cross_reference``."""
        return EditResult._from_wire(self._call("add_reference_bookmark", {"anchorId": anchor_id}))

    def list_annotations(self) -> tuple[DocumentAnnotation, ...]:
        result = self._call("list_annotations", {})
        return tuple(DocumentAnnotation._from_wire(a) for a in result)

    # -- Tier E: annotations (write surface) -------------------------------

    def add_annotation(
        self,
        anchor_id: str,
        span: CharSpan | None,
        annotation: DocumentAnnotation,
    ) -> EditResult:
        """Annotate a range inside ``anchor_id``.

        When ``span`` is ``None`` the annotation wraps every inline run of
        the block. When ``annotation.id`` is empty, a 16-char hex id is
        auto-generated; check ``EditResult.annotation_id`` for the id used.
        """
        args: dict[str, Any] = {
            "anchorId": anchor_id,
            "annotation": annotation.to_wire(),
        }
        if span is not None:
            args["span"] = {"start": span.start, "length": span.length}
        return EditResult._from_wire(self._call("add_annotation", args))

    def remove_annotation(self, annotation_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("remove_annotation", {"annotationId": annotation_id})
        )

    def update_annotation(
        self,
        annotation_id: str,
        update: AnnotationUpdate,
    ) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "update_annotation",
                {"annotationId": annotation_id, "update": update.to_wire()},
            )
        )

    def move_annotation(
        self,
        annotation_id: str,
        new_anchor_id: str,
        new_span: CharSpan | None,
    ) -> EditResult:
        args: dict[str, Any] = {
            "annotationId": annotation_id,
            "newAnchorId": new_anchor_id,
        }
        if new_span is not None:
            args["newSpan"] = {"start": new_span.start, "length": new_span.length}
        return EditResult._from_wire(self._call("move_annotation", args))

    # -- discovery: anchor existence + info -------------------------------

    def exists(self, anchor_id: str) -> bool:
        return bool(self._call("exists", {"anchorId": anchor_id}))

    def get_anchor_info(self, anchor_id: str) -> AnchorInfo | None:
        result = self._call("get_anchor_info", {"anchorId": anchor_id})
        return AnchorInfo._from_wire(result) if result else None

    def get_anchor_infos(self, anchor_ids: Iterable[str]) -> dict[str, AnchorInfo | None]:
        result = self._call(
            "get_anchor_infos", {"anchorIds": list(anchor_ids)}
        )
        return {
            aid: AnchorInfo._from_wire(info) if info else None
            for aid, info in result.items()
        }

    def get_anchor_locations(self, anchor_ids: Iterable[str] | None = None) -> AnchorLocationsResult:
        """Locate projected XML elements without saving. None selects all keys, [] selects none."""
        result = self._call("get_anchor_locations", {
            "anchorIds": list(anchor_ids) if anchor_ids is not None else None,
        })
        return AnchorLocationsResult._from_wire(result)

    def get_block_metadata(self, anchor_id: str) -> BlockMetadata | None:
        """Resolve block-level metadata (style id+name, outline level, list
        membership, formatting probe) for an anchor. Returns None for unknown anchors."""
        result = self._call("get_block_metadata", {"anchorId": anchor_id})
        return BlockMetadata._from_wire(result) if result else None

    def get_block_metadatas(
        self, anchor_ids: Iterable[str]
    ) -> dict[str, BlockMetadata | None]:
        """Bulk variant of :meth:`get_block_metadata`."""
        result = self._call("get_block_metadatas", {"anchorIds": list(anchor_ids)})
        return {
            aid: BlockMetadata._from_wire(meta) if meta else None
            for aid, meta in result.items()
        }

    def get_list_membership(self, anchor_id: str) -> ListMembership | None:
        """Resolve the numbering facts for a list-item paragraph. Returns None
        when the anchor has no w:numPr."""
        result = self._call("get_list_membership", {"anchorId": anchor_id})
        return ListMembership._from_wire(result) if result else None

    def get_list_levels(self, anchor_id: str) -> tuple[ListLevelInfo, ...] | None:
        """The levels of the list the paragraph is an item of (directly or through its style),
        as Word's Define New Multilevel List shows them. None when the anchor is no list item."""
        result = self._call("get_list_levels", {"anchorId": anchor_id})
        return tuple(ListLevelInfo._from_wire(level) for level in result) if result is not None else None

    def get_section_info(self, anchor_id: str) -> SectionInfo | None:
        """Resolve page-layout info for the w:sectPr that governs an anchor.
        Returns None for anchors outside the body part."""
        result = self._call("get_section_info", {"anchorId": anchor_id})
        return SectionInfo._from_wire(result) if result else None

    def list_styles(self) -> tuple[StyleInfo, ...]:
        """Enumerate explicit document styles with resolved high-signal properties."""
        result = self._call("list_styles", {})
        return tuple(StyleInfo._from_wire(style) for style in result)

    def list_outline(self) -> tuple[OutlineEntry, ...]:
        """The body's headings in document order, as Word's Navigation Pane lists them: each
        top-level body paragraph (not one in a table cell or text box) with an outline level 1-9,
        resolved as Word does (the paragraph's own ``w:outlineLvl``, else its style chain's), so a
        localized heading style counts by its outline level, not its name."""
        result = self._call("list_outline", {})
        return tuple(OutlineEntry._from_wire(entry) for entry in result)

    def get_formatting(self, anchor_id: str) -> FormattingInspection | None:
        """Inspect explicitly separated direct/effective formatting for a paragraph."""
        result = self._call("get_formatting", {"anchorId": anchor_id})
        return FormattingInspection._from_wire(result) if result else None

    def list_inline_spans(self, anchor_id: str) -> tuple[InlineSpan, ...]:
        """Enumerate text runs as mutation-compatible anchor/span pairs."""
        result = self._call("list_inline_spans", {"anchorId": anchor_id})
        return tuple(InlineSpan._from_wire(span) for span in result)

    # -- discovery: summaries ---------------------------------------------

    def get_edit_summary(self) -> EditSummary:
        return EditSummary._from_wire(self._call("get_edit_summary", {}))

    def get_diff(self, format: DiffFormat | None = None) -> str:
        """The diff against the opening projection; an omitted ``format`` is JSON."""
        args: dict[str, Any] = {} if format is None else {"format": int(format)}
        return str(self._call("get_diff", args))

    def get_semantic_changes(self) -> SemanticChangeSet:
        """Return stable semantic changes from the opening package to current state."""
        result = self._call("get_semantic_changes", {})
        if not isinstance(result, Mapping):
            raise TypeError(
                f"get_semantic_changes: expected object, got {type(result).__name__}"
            )
        return SemanticChangeSet._from_wire(result)

    # -- Tier A: text mutations -------------------------------------------

    def replace_text(self, anchor_id: str, markdown: str) -> EditResult:
        return EditResult._from_wire(
            self._call("replace_text", {"anchorId": anchor_id, "markdown": markdown})
        )

    def replace_text_at_span(
        self, anchor_id: str, span_start: int, span_length: int, replace: str,
        *, format: FormatOp | None = None, deleted_text_side: DeletedTextSide | None = None,
    ) -> EditResult:
        """Replace a span, optionally formatting the replacement as one atomic undo unit.

        ``deleted_text_side`` places a zero-length insertion immediately before or after
        content at the offset that takes no room in the offsets (tracked deleted text, a
        picture, a field that counts no text, or a note citation alone at the offset); omit
        it for the default placement. A
        ``w:tab`` takes one offset, ``"\\t"``: a span covering it removes it, and a
        ``"\\t"`` in ``replace`` is written as a ``w:tab``. Returns an ordinary edit
        result; use execute_batch for a package-hashed receipt.
        """
        return EditResult._from_wire(
            self._call(
                "replace_text_at_span" if format is None else "replace_text_at_span_with_format",
                {
                    "anchorId": anchor_id,
                    "spanStart": span_start,
                    "spanLength": span_length,
                    "replace": replace,
                    **({"format": format.to_wire()} if format is not None else {}),
                    **({"deletedTextSide": DeletedTextSide(deleted_text_side).value}
                       if deleted_text_side is not None else {}),
                },
            )
        )

    def replace_text_range(
        self,
        anchor_id: str,
        find: str,
        replace: str,
        options: ReplaceOptions | None = None,
    ) -> tuple[EditResult, ...]:
        args: dict[str, Any] = {"anchorId": anchor_id, "find": find, "replace": replace}
        if options is not None:
            args["options"] = options.to_wire()
        result = self._call("replace_text_range", args)
        return tuple(EditResult._from_wire(r) for r in result)

    def replace_inner(
        self,
        match_text: str,
        anchor_id: str,
        span_start: int,
        span_length: int,
        new_inner: str,
    ) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "replace_inner",
                {
                    "matchText": match_text,
                    "anchorId": anchor_id,
                    "spanStart": span_start,
                    "spanLength": span_length,
                    "newInner": new_inner,
                },
            )
        )

    def replace_match(
        self, match: TextMatch, replace: str, *, format: FormatOp | None = None,
    ) -> EditResult:
        """Client-side sugar over :meth:`replace_text_at_span` keyed by a prior search hit.

        Sends no wire op beyond what ``replace_text_at_span`` already sends —
        the .NET side does not need to re-parse the full ``TextMatch``.
        """
        return self.replace_text_at_span(
            match.enclosing_anchor.id, match.span.start, match.span.length, replace, format=format,
        )

    def delete_block(self, anchor_id: str) -> EditResult:
        return EditResult._from_wire(self._call("delete_block", {"anchorId": anchor_id}))

    def move_block(
        self,
        source_anchor_id: str,
        target_anchor_id: str,
        position: Position,
    ) -> EditResult:
        """Move one top-level paragraph/list/table block before or after another. Refused where it
        would change what a bookmark, comment, permission or field covers. ``created`` holds the
        destination of a tracked move, then any empty paragraph added between two tables or after
        the last."""
        return EditResult._from_wire(
            self._call(
                "move_block",
                {
                    "sourceAnchorId": source_anchor_id,
                    "targetAnchorId": target_anchor_id,
                    "position": position.value,
                },
            )
        )

    def move_block_range(
        self,
        first_anchor_id: str,
        last_anchor_id: str,
        target_anchor_id: str,
        position: Position,
    ) -> EditResult:
        """Move the top-level blocks from ``first_anchor_id`` to ``last_anchor_id`` (inclusive,
        in document order) before or after ``target_anchor_id`` as one edit: a heading and
        everything under it, as Word's Navigation Pane drags it (``OutlineEntry.last_anchor_id``
        gives the end). One undo step. Refused across a section break, when it would change what a
        bookmark, comment, permission or field covers, onto a target inside the run, and under
        tracked changes. ``created`` holds any empty paragraph added between two tables or after the
        last."""
        return EditResult._from_wire(
            self._call(
                "move_block_range",
                {
                    "firstAnchorId": first_anchor_id,
                    "lastAnchorId": last_anchor_id,
                    "targetAnchorId": target_anchor_id,
                    "position": position.value,
                },
            )
        )

    def delete_range(self, from_anchor_id: str, to_anchor_id_exclusive: str) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "delete_range",
                {
                    "fromAnchorId": from_anchor_id,
                    "toAnchorIdExclusive": to_anchor_id_exclusive,
                },
            )
        )

    def delete_section(self, heading_anchor_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("delete_section", {"headingAnchorId": heading_anchor_id})
        )

    # -- Tier B: structural ------------------------------------------------

    def insert_paragraph(
        self, anchor_id: str, position: Position, markdown: str
    ) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "insert_paragraph",
                {"anchorId": anchor_id, "position": position.value, "markdown": markdown},
            )
        )

    def insert_content(self, anchor_id: str | None, position: Position, content: Content) -> EditResult:
        """Insert structured content before or after ``anchor_id`` as one edit: markdown (with pipe
        tables and ``---`` rules), or a list mixing markdown with the blocks of
        :mod:`docx_scalpel.content`. ``None`` for the anchor appends to the end of the document.

        The created blocks come back in order in ``EditResult.created``. When any part cannot be built
        nothing is inserted, and the error names the part, e.g. ``content[2].rows[1]: ...``."""
        args: dict[str, Any] = {"position": position.value, "content": _content_wire(content)}
        if anchor_id is not None:
            args["anchorId"] = anchor_id
        return EditResult._from_wire(self._call("insert_content", args))

    def append_content(self, content: Content) -> EditResult:
        """Insert structured content at the end of the document, as :meth:`insert_content` does."""
        return self.insert_content(None, Position.AFTER, content)

    def insert_horizontal_rule(
        self,
        anchor_id: str,
        position: Position,
        rule: ParagraphBorderEdge | None = None,
    ) -> EditResult:
        """Insert an empty paragraph drawn as a horizontal rule (a bottom paragraph border)
        before or after ``anchor_id``. ``rule`` sets the border edge; ``None`` takes the
        default single 1.5pt line. The rule paragraph comes back in ``EditResult.created``."""
        args: dict[str, Any] = {"anchorId": anchor_id, "position": position.value}
        if rule is not None:
            args["rule"] = rule.to_wire()
        return EditResult._from_wire(self._call("insert_horizontal_rule", args))

    def split_paragraph(
        self, anchor_id: str, character_offset: int, *, deleted_text_side: DeletedTextSide | None = None,
    ) -> EditResult:
        """Split a paragraph at a character offset.

        At an offset next to content that takes no room in the offsets (tracked deleted text, a
        picture, a field that counts no text, note citations), ``deleted_text_side`` "after" keeps
        that content at the end of the first paragraph, as Enter just after a footnote's citation
        does, and "before" moves it into the new one; omit it for the default placement, which
        moves it.
        """
        return EditResult._from_wire(
            self._call(
                "split_paragraph",
                {
                    "anchorId": anchor_id,
                    "characterOffset": character_offset,
                    **({"deletedTextSide": DeletedTextSide(deleted_text_side).value}
                       if deleted_text_side is not None else {}),
                },
            )
        )

    def merge_paragraphs(self, first_anchor_id: str, second_anchor_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "merge_paragraphs",
                {"anchorId": first_anchor_id, "secondAnchorId": second_anchor_id},
            )
        )

    # -- Headers / footers / page numbers ---------------------------------

    def set_header_text(
        self, anchor_id: str, kind: HeaderFooterKind, markdown: str
    ) -> EditResult:
        """Set the running header story for the section that owns ``anchor_id``.

        ``anchor_id`` is any body block in the target section. Creates the header part +
        ``w:headerReference`` if the story of ``kind`` doesn't exist yet, else replaces its
        content. The created header-paragraph anchors (scope ``hdr{N}``) come back in
        ``EditResult.created`` — pass one to :meth:`insert_page_number_field`.

        Under tracked changes the old content is kept as a deletion and the new is an insertion.
        Over an existing story its last paragraph stays and takes the last new paragraph's text,
        so it is reported in ``EditResult.modified`` rather than ``created``; use it as the
        page-number target. A tracked ``EVEN`` story while odd/even pages is off, or a story the
        section inherits from an earlier one, fails with ``TRACKED_OPERATION_UNSUPPORTED``.
        """
        return EditResult._from_wire(
            self._call(
                "set_header_text",
                {"bodyAnchorId": anchor_id, "kind": kind.value, "markdown": markdown},
            )
        )

    def set_footer_text(
        self, anchor_id: str, kind: HeaderFooterKind, markdown: str
    ) -> EditResult:
        """Set the running footer story for the section that owns ``anchor_id`` — see
        :meth:`set_header_text`. Created footer-paragraph anchors have scope ``ftr{N}``; under
        tracked changes over an existing footer, the kept last paragraph is in ``modified``."""
        return EditResult._from_wire(
            self._call(
                "set_footer_text",
                {"bodyAnchorId": anchor_id, "kind": kind.value, "markdown": markdown},
            )
        )

    def insert_page_number_field(
        self,
        anchor_id: str,
        field: PageNumberField | None = None,
        format: NumberFormat | None = None,
    ) -> EditResult:
        """Append a page-number field to the paragraph ``anchor_id`` (typically a header/footer
        paragraph). ``CURRENT_PAGE`` emits a ``PAGE`` field, ``TOTAL_PAGES`` a ``NUMPAGES`` field,
        and ``PAGE_OF_TOTAL`` Word's "Page X of Y" gallery entry — the text ``Page ``, a ``PAGE``
        field, `` of `` and a ``NUMPAGES`` field, every run inheriting the paragraph's last run
        formatting (the pieces cannot be composed from the single-field form: text after a field
        cannot be appended without rewriting the field's result). Returns the affected paragraph
        anchor in ``EditResult.modified``.

        ``format`` writes the field's own ``\\*`` general-formatting switch (``PAGE \\* roman`` →
        ``i, ii, iii``). Omitting it — the default — emits a plain field, which is what Word inserts
        and what follows the SECTION's format (:meth:`set_page_numbering`). Prefer the section
        setting for ordinary page numbering: a switch here overrides it for this one field and keeps
        overriding it if the section later changes. ``NumberFormat.BULLET`` is rejected.
        """
        args: dict[str, Any] = {"anchorId": anchor_id}
        if field is not None:
            args["field"] = field.value
        if format is not None:
            args["numberFormat"] = format.value
        return EditResult._from_wire(self._call("insert_page_number_field", args))

    def insert_table_of_contents(
        self,
        anchor_id: str,
        position: str | None = None,
        *,
        levels: str | None = None,
        hyperlinks: bool | None = None,
        hide_tab_and_page_numbers_in_web: bool | None = None,
        use_outline_levels: bool | None = None,
        title: str | None = _UNSET,
        right_tab_pos: int | None = None,
    ) -> EditResult:
        r"""Insert a **table of contents** before/after ``anchor_id`` (issue #607).

        ``position`` is ``"before"`` or ``"after"``; omitted, the engine places the table before
        the anchor, the same default every transport uses.

        The field is written dirty and the document asks for a field update on open, so Word
        paginates and fills the table itself rather than shipping a cached result that is stale the
        moment anything above it moves. The table is wrapped in the ``w:sdt`` content control Word
        puts around one, which is what gives it the *Update Table* control in Word's UI.

        Every option is a typed switch on the underlying ``TOC`` field — ``levels`` is ``\o``,
        ``hyperlinks`` ``\h``, and so on. The switch string never crosses the wire, which is the
        point: a malformed one renders as nothing in Word, silently.

        ``title=None`` inserts the table with no heading; omitting it keeps Word's "Contents".
        """
        options: dict[str, Any] = {}
        if levels is not None:
            options["levels"] = levels
        if hyperlinks is not None:
            options["hyperlinks"] = hyperlinks
        if hide_tab_and_page_numbers_in_web is not None:
            options["hideTabAndPageNumbersInWeb"] = hide_tab_and_page_numbers_in_web
        if use_outline_levels is not None:
            options["useOutlineLevels"] = use_outline_levels
        if title is not _UNSET:
            options["title"] = title
        if right_tab_pos is not None:
            options["rightTabPos"] = right_tab_pos
        return self._insert_reference_field(
            "insert_table_of_contents", anchor_id, position, options
        )

    def insert_table_of_figures(
        self,
        anchor_id: str,
        position: str | None = None,
        *,
        caption_label: str | None = None,
        hyperlinks: bool | None = None,
        right_tab_pos: int | None = None,
    ) -> EditResult:
        """Insert a **table of figures** — the captions carrying ``caption_label`` and their page
        numbers. Same field mechanics as :meth:`insert_table_of_contents`; Word writes this one as a
        bare paragraph rather than inside a content control, so this does too.
        """
        options: dict[str, Any] = {}
        if caption_label is not None:
            options["captionLabel"] = caption_label
        if hyperlinks is not None:
            options["hyperlinks"] = hyperlinks
        if right_tab_pos is not None:
            options["rightTabPos"] = right_tab_pos
        return self._insert_reference_field(
            "insert_table_of_figures", anchor_id, position, options
        )

    def insert_table_of_authorities(
        self,
        anchor_id: str,
        position: str | None = None,
        *,
        category: AuthorityCategory | None = None,
        hyperlinks: bool | None = None,
        entry_page_separator: str | None = None,
        right_tab_pos: int | None = None,
    ) -> EditResult:
        """Insert a **table of authorities** — the cases, statutes or other authorities marked in
        the document, grouped by ``category``.

        The table lists entries the document has MARKED with ``TA`` fields; a document with no
        marked citations produces a table that is correct and empty.
        """
        options: dict[str, Any] = {}
        if category is not None:
            options["category"] = category.value
        if hyperlinks is not None:
            options["hyperlinks"] = hyperlinks
        if entry_page_separator is not None:
            options["entryPageSeparator"] = entry_page_separator
        if right_tab_pos is not None:
            options["rightTabPos"] = right_tab_pos
        return self._insert_reference_field(
            "insert_table_of_authorities", anchor_id, position, options
        )

    def _insert_reference_field(
        self, op: str, anchor_id: str, position: str | None, options: dict[str, Any]
    ) -> EditResult:
        args: dict[str, Any] = {"anchorId": anchor_id}
        if position is not None:
            args["position"] = position
        if options:
            args["options"] = options
        return EditResult._from_wire(self._call(op, args))

    def set_page_numbering(
        self,
        anchor_id: str,
        start: int | None = None,
        format: NumberFormat | None = None,
    ) -> EditResult:
        """Set the page-numbering properties (``w:pgNumType``) of the section that owns
        ``anchor_id`` (any body block in that section) — Word's *Format Page Numbers…* dialog.

        ``start`` is the page number the section starts at (e.g. ``1`` to restart at a section
        break); ``format`` is the format its pages use (e.g. ``NumberFormat.LOWER_ROMAN`` for
        ``i, ii, iii`` front matter). Passing ``None`` for either leaves that attribute unchanged,
        so the start can be set without disturbing the format and vice versa. Creates the element,
        and a trailing ``w:sectPr``, if absent.

        Applying values the section already has is a successful no-op that does not consume undo
        history. ``NumberFormat.BULLET`` and a negative ``start`` are rejected with
        ``EditErrorCode.INVALID_PAGE_NUMBERING``.
        """
        op: dict[str, Any] = {}
        if start is not None:
            op["start"] = start
        if format is not None:
            op["format"] = format.value
        args: dict[str, Any] = {"anchorId": anchor_id}
        if op:
            args["op"] = op
        return EditResult._from_wire(self._call("set_page_numbering", args))

    def clear_page_numbering(self, anchor_id: str) -> EditResult:
        """Remove the section's page-numbering start/format: it reverts to continuing the previous
        section's numbering in Word's default ``1, 2, 3``. Chapter-numbering attributes
        (``w:chapStyle``/``w:chapSep``) are preserved. A section with nothing to clear is a no-op."""
        return EditResult._from_wire(
            self._call("clear_page_numbering", {"anchorId": anchor_id})
        )

    def ensure_header_footer_visible(
        self, anchor_id: str, kind: HeaderFooterKind
    ) -> EditResult:
        """Make the ``kind`` header/footer stories of the section owning ``anchor_id`` actually
        render: ``FIRST`` sets ``w:titlePg``, ``EVEN`` the document-global ``w:evenAndOddHeaders``;
        ``DEFAULT`` needs no flag and is a successful no-op. Idempotent.

        ``set_header_text``/``set_footer_text`` set these flags while writing content, which covers
        authoring a story from scratch — but not a document that already carries a first/even
        reference with the flag absent (Word leaves exactly that behind when "Different first page"
        is switched off), where the story's content would be present but invisible.
        """
        return EditResult._from_wire(
            self._call(
                "ensure_header_footer_visible",
                {"bodyAnchorId": anchor_id, "kind": kind.value},
            )
        )

    def set_header_footer_kind_enabled(
        self, anchor_id: str, kind: HeaderFooterKind, enabled: bool
    ) -> EditResult:
        """Word's "Different first page" / "Different odd & even pages" checkboxes as one verb:
        switch the ``kind`` story of the section owning ``anchor_id`` on or off.

        ``enabled=True`` is exactly :meth:`ensure_header_footer_visible`; ``enabled=False``
        removes the flag that selects the story — ``w:titlePg`` from the governing ``w:sectPr``
        for ``FIRST``, the document-global ``w:evenAndOddHeaders`` for ``EVEN`` — and leaves the
        story parts in place, which is what Word does when the checkbox is cleared (re-enabling
        brings the content straight back). Disabling ``DEFAULT`` fails with
        ``EditErrorCode.INVALID_PAGE_SETUP``: that story has no flag.

        A flag already in the requested state is a successful no-op that records no undo step.
        Read the current state from :attr:`SectionInfo.title_page` /
        :attr:`SectionInfo.even_and_odd_headers`.
        """
        return EditResult._from_wire(
            self._call(
                "set_header_footer_kind_enabled",
                {"anchorId": anchor_id, "kind": kind.value, "enabled": bool(enabled)},
            )
        )

    def set_page_setup(
        self,
        anchor_id: str,
        op: PageSetupOp | None = None,
        *,
        page_width_twips: int | None = None,
        page_height_twips: int | None = None,
        landscape: bool | None = None,
        margin_top_twips: int | None = None,
        margin_bottom_twips: int | None = None,
        margin_left_twips: int | None = None,
        margin_right_twips: int | None = None,
        header_distance_twips: int | None = None,
        footer_distance_twips: int | None = None,
        size: str | None = None,
    ) -> EditResult:
        """Set the page geometry (``w:pgSz`` / ``w:pgMar``) of the section that owns
        ``anchor_id`` — Word's *Page Setup* dialog: page size (by dimensions, or by name as
        ``size="a4"``), orientation, margins and header/footer distance. Pass a :class:`PageSetupOp` or the equivalent keyword fields;
        ``None`` leaves that attribute unchanged. All values are twips (1440 = 1 inch).

        ``landscape=True`` without an explicit size swaps a portrait-shaped page's width and
        height (``False`` swaps back), matching Word's orientation toggle. Invalid geometry — a
        non-positive size, a negative margin, or opposing margins that leave no room — fails with
        ``EditErrorCode.INVALID_PAGE_SETUP`` and touches nothing. Values the section already has
        are a successful no-op that consumes no undo history. Read the result back with
        :meth:`get_section_info`.
        """
        fields = PageSetupOp(
            page_width_twips=page_width_twips,
            page_height_twips=page_height_twips,
            landscape=landscape,
            margin_top_twips=margin_top_twips,
            margin_bottom_twips=margin_bottom_twips,
            margin_left_twips=margin_left_twips,
            margin_right_twips=margin_right_twips,
            header_distance_twips=header_distance_twips,
            footer_distance_twips=footer_distance_twips,
            size=size,
        ).to_wire()
        wire = {**(op.to_wire() if op is not None else {}), **fields}
        args: dict[str, Any] = {"anchorId": anchor_id}
        if wire:
            args["op"] = wire
        return EditResult._from_wire(self._call("set_page_setup", args))

    # -- Footnotes / endnotes ---------------------------------------------

    def insert_cross_reference(
        self,
        anchor_id: str,
        character_offset: int,
        bookmark_name: str,
        options: CrossReferenceOptions | None = None,
    ) -> EditResult:
        """Insert a Word-faithful internal cross-reference — a ``REF`` field targeting an
        existing bookmark — at ``character_offset`` within the paragraph ``anchor_id``.

        The field carries a cached result run (the bookmarked text, or the target's
        auto-number under ``reference_number``), so renderers that do not recompute fields
        show a faithful snapshot and Word updates it like a hand-authored cross-reference.
        A missing or incoherent bookmark fails with ``MISSING_BOOKMARK_TARGET``.
        """
        args: dict[str, Any] = {
            "anchorId": anchor_id,
            "characterOffset": character_offset,
            "bookmarkName": bookmark_name,
        }
        if options is not None:
            args["options"] = options.to_wire()
        return EditResult._from_wire(self._call("insert_cross_reference", args))

    def insert_footnote(
        self, anchor_id: str, character_offset: int, markdown: str
    ) -> EditResult:
        """Create a footnote with body ``markdown`` and cite it from the body paragraph
        ``anchor_id``, at ``character_offset`` characters into that paragraph's text (0 = before
        all text, text length = after all of it).

        On a document with no footnotes yet this also creates the footnotes part, Word's two
        reserved separator notes, the ``FootnoteText``/``FootnoteReference`` styles and the
        ``w:footnotePr`` settings declaration; otherwise the existing part is reused. The note id
        is allocated above every id already used in the package, so non-contiguous ids can't
        collide.

        The created note anchors come back in ``EditResult.created`` — the definition (kind
        ``fn``) and its paragraphs (kind ``p``, scope ``fn``) — so the note can immediately be
        edited with :meth:`replace_text` or removed with :meth:`delete_block` (which also drops
        the body-side reference).

        Body paragraphs only: Word does not allow a note reference inside a header/footer story or
        inside another note, so a non-body anchor fails with ``ANCHOR_WRONG_KIND``.
        """
        return EditResult._from_wire(
            self._call(
                "insert_footnote",
                {
                    "anchorId": anchor_id,
                    "characterOffset": character_offset,
                    "markdown": markdown,
                },
            )
        )

    def insert_endnote(
        self, anchor_id: str, character_offset: int, markdown: str
    ) -> EditResult:
        """Create an endnote — see :meth:`insert_footnote`; writes the endnotes part and a
        ``w:endnoteReference``, and the created definition anchor has kind ``en``."""
        return EditResult._from_wire(
            self._call(
                "insert_endnote",
                {
                    "anchorId": anchor_id,
                    "characterOffset": character_offset,
                    "markdown": markdown,
                },
            )
        )

    def list_notes(self, endnotes: bool) -> tuple[NoteListEntry, ...]:
        """The document's footnotes (``endnotes=False``) or endnotes (``endnotes=True``) in citation order.

        Each entry carries the note's ``w:id``, its definition anchor (kind ``fn``/``en``) and
        its ``ordinal``, the number Word displays for it. Notes are found through their body
        references, so Word's separator notes and a note nothing cites are not listed.
        """
        result = self._call("list_notes", {"endnotes": endnotes})
        return tuple(NoteListEntry._from_wire(n) for n in result)

    # -- Comments (issue #300) --------------------------------------------

    def add_comment(
        self,
        anchor_id: str,
        span: CharSpan | None,
        author: str,
        markdown: str,
        initials: str | None = None,
        date: str | None = None,
    ) -> EditResult:
        """Add a **native Word comment** (real ``w:comment`` markup, visible in Word's
        Reviewing pane — not the :meth:`add_annotation` overlay) on the body paragraph
        ``anchor_id``. ``span`` selects the commented character range; ``None`` comments
        the whole block. On a document with no comments yet this also creates the
        comments part and the ``CommentText``/``CommentReference`` styles. ``date``
        (ISO-8601) is written only when provided, keeping output deterministic by
        default.

        The created definition anchor (kind ``cmt``) and its paragraph anchors (kind
        ``p``, scope ``cmt``) come back in ``EditResult.created``, so the comment can
        immediately be edited with :meth:`update_comment` or removed with
        :meth:`remove_comment`.

        Body paragraphs only (Word has no comments-on-comments); a non-body anchor
        fails with ``ANCHOR_WRONG_KIND``, a zero-length span with ``EMPTY_COMMENT_SPAN``.
        """
        args: dict[str, Any] = {
            "anchorId": anchor_id,
            "author": author,
            "markdown": markdown,
        }
        if span is not None:
            args["span"] = {"start": span.start, "length": span.length}
        if initials is not None:
            args["initials"] = initials
        if date is not None:
            args["date"] = date
        return EditResult._from_wire(self._call("add_comment", args))

    def add_comment_to_revision(
        self,
        revision_id: str,
        author: str,
        markdown: str,
        initials: str | None = None,
        date: str | None = None,
    ) -> EditResult:
        """Add a native Word comment around a tracked revision's exact live extent.

        ``revision_id`` comes from :meth:`list_revisions`. Accepting or rejecting the
        revision keeps the comment anchored to surviving text, or collapses its range to
        a point when the targeted content vanishes. Unknown and already-resolved ids fail
        with ``REVISION_NOT_FOUND``.
        """
        args: dict[str, Any] = {
            "revisionId": revision_id,
            "author": author,
            "markdown": markdown,
        }
        if initials is not None:
            args["initials"] = initials
        if date is not None:
            args["date"] = date
        return EditResult._from_wire(self._call("add_comment", args))

    def update_comment(self, comment_anchor_id: str, markdown: str) -> EditResult:
        """Replace a comment's body text, addressed by its definition anchor (kind
        ``cmt``); the comment's author/initials/date are preserved, as is the last
        paragraph's ``w14:paraId`` (Word's reply-threading key)."""
        return EditResult._from_wire(
            self._call(
                "update_comment",
                {"commentAnchorId": comment_anchor_id, "markdown": markdown},
            )
        )

    def add_comment_reply(
        self,
        parent_comment_anchor_id: str,
        author: str,
        markdown: str,
        initials: str | None = None,
        date: str | None = None,
    ) -> EditResult:
        """Add a native Word reply that shares the parent comment's document anchor.

        The reply is linked through ``w15:paraIdParent``; flat parents are upgraded with
        find-or-created ``commentsExtended.xml`` and ``commentsIds.xml`` metadata. The new
        comment definition and paragraph anchors are returned in ``EditResult.created``.
        """
        args: dict[str, Any] = {
            "commentAnchorId": parent_comment_anchor_id,
            "author": author,
            "markdown": markdown,
        }
        if initials is not None:
            args["initials"] = initials
        if date is not None:
            args["date"] = date
        return EditResult._from_wire(self._call("add_comment_reply", args))

    def set_comment_resolved(
        self, comment_anchor_id: str, resolved: bool = True
    ) -> EditResult:
        """Resolve a native comment, or reopen it with ``resolved=False``.

        A flat comment is upgraded with Word's paraId-keyed extension metadata. The
        operation, including first-time part creation, is undoable.
        """
        return EditResult._from_wire(
            self._call(
                "set_comment_resolved",
                {"commentAnchorId": comment_anchor_id, "resolved": resolved},
            )
        )

    def remove_comment(self, comment_anchor_id: str) -> EditResult:
        """Remove a comment: the definition, its body marker triple everywhere in the
        package, and any ``commentsExtended``/``commentsIds`` threading entries keyed
        by it."""
        return EditResult._from_wire(
            self._call("remove_comment", {"commentAnchorId": comment_anchor_id})
        )

    def list_comments(self) -> tuple[CommentListEntry, ...]:
        """The document's native Word comments in comments-part order."""
        result = self._call("list_comments", {})
        return tuple(CommentListEntry._from_wire(c) for c in result)

    # -- Tracked revisions (issue #318) -----------------------------------

    def list_revisions(
        self,
        *,
        author: str | None = None,
        change_type: str | None = None,
        family: str | None = None,
        resolution_status: str | None = None,
        part_uri: str | None = None,
    ) -> tuple[RevisionListEntry, ...]:
        """Markup-native tracked-revision listing, in document order across body,
        headers, footers, footnotes, and endnotes. Ids are stable while the underlying
        markup exists and address ``accept_revision``/``reject_revision``;
        authors/dates are the markup's own (no accept/reject re-diff).

        Each keyword narrows the list to entries matching it: ``author``, ``change_type``
        (the entry's ``type``), ``family`` and ``resolution_status`` ignore case; ``part_uri``
        is exact."""
        args: dict[str, Any] = {}
        for key, value in (
            ("author", author), ("changeType", change_type), ("family", family),
            ("resolutionStatus", resolution_status), ("partUri", part_uri),
        ):
            if value is not None:
                args[key] = value
        result = self._call("list_revisions", args)
        return tuple(RevisionListEntry._from_wire(r) for r in result)

    def list_revision_repairs(self) -> tuple[RevisionRepairProposal, ...]:
        """The explicit repairs the registry offers for entries it refuses to resolve
        (issues #754–#758): which carriers are defective, whether a unique repair exists,
        and what it would do. Read-only; listing, accept and reject never repair."""
        result = self._call("list_revision_repairs", {})
        return tuple(RevisionRepairProposal._from_wire(r) for r in result)

    def repair_revisions(
        self, repairs: Iterable[RevisionRepairRequest]
    ) -> RevisionRepairResult:
        """Perform requested repairs atomically as one undo step.

        A kind the registry did not offer, a non-repairable proposal, or a wrap-as-deletion
        without ``author``/``date`` refuses the whole call (``revision_repair_rejected``)
        with nothing mutated. Repaired entries get new ids; re-list afterwards."""
        return RevisionRepairResult._from_wire(
            self._call("repair_revisions", {"repairs": [r.to_wire() for r in repairs]})
        )

    def accept_revision(self, revision_id: str) -> EditResult:
        """Accept ONE revision by the id ``list_revisions`` reported — insertions keep
        their content, deletions are carried out, a move materializes at its
        destination, a format change keeps the new properties. Undoable."""
        return EditResult._from_wire(
            self._call("accept_revision", {"revisionId": revision_id})
        )

    def reject_revision(self, revision_id: str) -> EditResult:
        """Reject ONE revision by id — the inverse of ``accept_revision``: insertions
        are removed, deleted content is restored, a move stays at its source, a format
        change restores the stored old properties. Undoable."""
        return EditResult._from_wire(
            self._call("reject_revision", {"revisionId": revision_id})
        )

    def accept_all_revisions(self) -> EditResult:
        """Accept every live revision as one undoable mutation.

        Fails closed: an unsupported, malformed, or ambiguous registry entry aborts the
        whole operation (``revision_unsupported``/``revision_malformed``/
        ``revision_ambiguous``) and nothing is mutated — except an entry that is ambiguous
        only to address (a ``w:id`` shared by two revisions, a move name joining
        differently stamped moves), which refuses ``accept_revision`` alone but not this.
        A ``supported`` entry's ``diagnostic`` is advisory and blocks nothing. There is no
        force mode — call ``list_revisions`` and read each entry's ``diagnostic``. Honors an
        active ``preconditions`` context like any other mutation."""
        return EditResult._from_wire(self._call("accept_all_revisions", {}))

    def reject_all_revisions(self) -> EditResult:
        """Reject every live revision as one undoable mutation.

        Fails closed the same way ``accept_all_revisions`` does."""
        return EditResult._from_wire(self._call("reject_all_revisions", {}))

    # -- Tier C: formatting -----------------------------------------------

    def apply_format(
        self, anchor_id: str, span: CharSpan | None, op: FormatOp
    ) -> EditResult:
        args: dict[str, Any] = {"anchorId": anchor_id, "format": op.to_wire()}
        if span is not None:
            args["span"] = span.to_wire()
        return EditResult._from_wire(self._call("apply_format", args))

    def apply_format_by_substring(
        self, anchor_id: str, substring: str, op: FormatOp
    ) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "apply_format_by_substring",
                {"anchorId": anchor_id, "substring": substring, "format": op.to_wire()},
            )
        )

    def set_paragraph_style(self, anchor_id: str, style_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "set_paragraph_style",
                {"anchorId": anchor_id, "styleId": style_id},
            )
        )

    def set_paragraph_format(
        self, anchor_id: str, op: ParagraphFormatOp
    ) -> EditResult:
        """Apply paragraph-level formatting to the paragraph at ``anchor_id``: alignment
        (``w:jc``), left-indent delta in twips (``w:ind/@w:left``, clamped at 0), first-line/
        hanging indent (``w:ind/@w:firstLine``/``@w:hanging`` — one either/or slot; setting one
        removes the other), before/after spacing (``w:spacing/@w:before``/``@w:after``), line
        spacing (``w:spacing/@w:line`` + ``@w:lineRule``), page-break-before
        (``w:pageBreakBefore``), and top/bottom paragraph borders (``w:pBdr``).

        Every field on ``op`` is tri-state: ``None`` leaves that property unchanged. All
        indent/spacing values are absolute twips (1440 = 1 inch; 20 = 1pt) except
        ``line_spacing`` under the default ``AUTO`` rule, which is in 240ths of a line
        (240 = single, 360 = 1.5x, 480 = double). Setting
        ``op.top_border``/``op.bottom_border`` adds or replaces that border edge;
        ``op.clear_borders=True`` removes the whole ``w:pBdr`` before either is applied in the
        same call. An (often empty) paragraph with only a bottom border is what an S-1-style
        horizontal rule is.

        The rest of Word's Paragraph dialog: ``op.left_indent``/``op.right_indent`` set absolute
        indents (may be negative; ``left_indent`` excludes ``indent_delta``), and
        ``op.keep_next``, ``op.keep_lines``, ``op.widow_control`` and ``op.contextual_spacing``
        turn those on or off. A toggle is written explicitly only where it differs from what the
        paragraph's style gives; otherwise the direct setting is removed.
        """
        return EditResult._from_wire(
            self._call(
                "set_paragraph_format",
                {"anchorId": anchor_id, "paragraphFormat": op.to_wire()},
            )
        )

    def get_tab_stops(self, anchor_id: str) -> TabStopsInfo | None:
        """The paragraph's tab stops as Word's Tabs dialog and ruler show them: the stops in
        effect, the ones its styles give it, and the default tab interval. None when the anchor
        is not a paragraph."""
        result = self._call("get_tab_stops", {"anchorId": anchor_id})
        return TabStopsInfo._from_wire(result) if result is not None else None

    def set_tab_stops(self, anchor_id: str, stops: Sequence[TabStop]) -> EditResult:
        """Make ``stops`` the paragraph's tab stops in effect, as Word does: its own ``w:tabs``
        holds each stop its styles do not already give it and a ``clear`` entry for each style
        stop not wanted. An empty list clears every stop (default tabs remain). One undo step;
        with changes tracked, one ``w:pPrChange``."""
        return EditResult._from_wire(self._call("set_tab_stops", {
            "anchorId": anchor_id, "stops": [stop.to_wire() for stop in stops],
        }))

    def set_default_tab_stop(self, twips: int) -> EditResult:
        """Set the document's default tab interval (``w:defaultTabStop`` in settings), in
        twips. One undo step; refused while changes are tracked (no revision records a settings
        change)."""
        return EditResult._from_wire(self._call("set_default_tab_stop", {"twips": twips}))

    def set_list_level(self, anchor_id: str, level_delta: int) -> EditResult:
        return EditResult._from_wire(
            self._call(
                "set_list_level",
                {"anchorId": anchor_id, "levelDelta": level_delta},
            )
        )

    def remove_list_membership(self, anchor_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("remove_list_membership", {"anchorId": anchor_id})
        )

    def set_list_levels(self, anchor_id: str, levels: Sequence[ListLevelSpec]) -> EditResult:
        """Change levels of the list the paragraph is an item of, as Word's Define New
        Multilevel List does: each ``ListLevelSpec`` names a level and the fields to write. Only
        that list changes (a definition other lists share is copied first). Refused under
        tracked changes, since numbering definitions cannot carry them. One undo step."""
        return EditResult._from_wire(
            self._call(
                "set_list_levels",
                {"anchorId": anchor_id, "levels": [level.to_wire() for level in levels]},
            )
        )

    def continue_numbering(self, anchor_id: str) -> EditResult:
        """Word's Continue Numbering: the item, and the items of its list after it, join the
        nearest earlier list whose number format and text at the item's level match (lists in
        between that do not match are passed over), and number on from it. Refused when no
        matching list comes before it, and under tracked changes."""
        return EditResult._from_wire(
            self._call("continue_numbering", {"anchorId": anchor_id})
        )

    def set_list_membership(self, anchor_id: str, num_id: int, level: int) -> EditResult:
        """Make the paragraph an item of an existing list: numbering instance ``num_id`` (a
        ``ListMembership.num_id`` read from one of its items) at ``level`` (0-8). The paragraph
        then numbers on in that list, as Word's Format Painter does when it copies a numbered
        paragraph's formatting. A list item moves to that list. A level the list does not define
        is defined first (refused under tracked changes, since that change to the numbering
        cannot be tracked). One undo step."""
        return EditResult._from_wire(
            self._call(
                "set_list_membership",
                {"anchorId": anchor_id, "numId": num_id, "level": level},
            )
        )

    def apply_list_format(
        self, anchor_id: str, list_format: ListFormat
    ) -> EditResult:
        """Make the paragraph a bullet/numbered list item (synthesizing a reusable numbering
        definition if needed), or strip list membership with ``ListFormat.NONE``. Unlike
        :meth:`set_list_level` / :meth:`remove_list_membership` this PROMOTES a plain
        paragraph."""
        return EditResult._from_wire(
            self._call(
                "apply_list_format",
                {"anchorId": anchor_id, "listFormat": list_format.value},
            )
        )

    def apply_list_format_range(
        self, first_anchor_id: str, last_anchor_id: str, list_format: ListFormat
    ) -> EditResult:
        """:meth:`apply_list_format` across the contiguous sibling run from
        ``first_anchor_id`` to ``last_anchor_id`` INCLUSIVE (either document order). Every
        member shares ONE ``w:num`` instance so the numbering sequence stays intact, and the
        whole range is a single undo step."""
        return EditResult._from_wire(
            self._call(
                "apply_list_format_range",
                {
                    "firstAnchorId": first_anchor_id,
                    "lastAnchorId": last_anchor_id,
                    "listFormat": list_format.value,
                },
            )
        )

    def set_list_start_override(self, anchor_id: str, value: int) -> EditResult:
        """Restart the anchored list item's numbering at ``value`` — Word's *Set Numbering
        Value…* (issue #314). Writes a ``w:lvlOverride/w:startOverride`` on a dedicated
        ``w:num`` instance and repoints the anchored item plus every following member of its
        sequence, so a mid-list restart splits the sequence exactly like Word (earlier items
        keep their numbers, the tail continues from ``value``). A negative ``value`` fails
        with ``EditErrorCode.INVALID_LIST_START_VALUE``."""
        return EditResult._from_wire(
            self._call(
                "set_list_start_override",
                {"anchorId": anchor_id, "startValue": value},
            )
        )

    def clear_list_start_override(self, anchor_id: str) -> EditResult:
        """Remove the numbering restart from the anchored item's whole sequence (the inverse
        of :meth:`set_list_start_override`); the sequence reverts to the numbering
        definition's own start. A sequence with no override at the item's level is a
        successful no-op that consumes no undo history."""
        return EditResult._from_wire(
            self._call("clear_list_start_override", {"anchorId": anchor_id})
        )

    # -- Tier D: tables ---------------------------------------------------

    def get_table_metadata(self, table_anchor_id: str) -> TableMetadataResult:
        """Resolve a canonical ``tbl`` anchor to explicit table/row/column/cell identities."""
        return TableMetadataResult._from_wire(
            self._call("get_table_metadata", {"tableAnchorId": table_anchor_id})
        )

    def resolve_table_cell_anchor(self, cell_anchor_id: str) -> TableCellResolutionResult:
        """Resolve a canonical ``tc`` anchor to its zero-based table-grid coordinate."""
        return TableCellResolutionResult._from_wire(
            self._call("resolve_table_cell_anchor", {"cellAnchorId": cell_anchor_id})
        )

    def resolve_table_cell_coordinate(
        self, table_anchor_id: str, row_index: int, column_index: int
    ) -> TableCellResolutionResult:
        """Resolve a table-grid coordinate to the physical ``tc`` covering it."""
        return TableCellResolutionResult._from_wire(
            self._call("resolve_table_cell_coordinate", {
                "tableAnchorId": table_anchor_id,
                "rowIndex": row_index,
                "columnIndex": column_index,
            })
        )

    def insert_table(
        self, anchor_id: str, position: Position, rows: int, columns: int,
        options: TableInsertOptions | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("insert_table", {
            "anchorId": anchor_id, "position": position.value, "rows": rows,
            "columns": columns, "options": options.to_wire() if options else {},
        }))

    def insert_table_row(self, cell_anchor_id: str, position: Position) -> EditResult:
        return EditResult._from_wire(self._call("insert_table_row", {
            "cellAnchorId": cell_anchor_id, "position": position.value,
        }))

    def insert_table_column(self, cell_anchor_id: str, position: Position) -> EditResult:
        return EditResult._from_wire(self._call("insert_table_column", {
            "cellAnchorId": cell_anchor_id, "position": position.value,
        }))

    def delete_table_row(self, cell_anchor_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("delete_table_row", {"cellAnchorId": cell_anchor_id})
        )

    def delete_table_column(self, cell_anchor_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("delete_table_column", {"cellAnchorId": cell_anchor_id})
        )

    def merge_cells(
        self, cell_anchor_id: str, row_span: int, column_span: int,
        content: str = "append",
    ) -> EditResult:
        return EditResult._from_wire(self._call("merge_cells", {
            "cellAnchorId": cell_anchor_id, "rowSpan": row_span,
            "colSpan": column_span, "mergeContent": content,
        }))

    def unmerge_cells(self, cell_anchor_id: str) -> EditResult:
        return EditResult._from_wire(
            self._call("unmerge_cells", {"cellAnchorId": cell_anchor_id})
        )

    def set_column_widths(self, cell_anchor_id: str, widths: Sequence[int]) -> EditResult:
        return EditResult._from_wire(self._call("set_column_widths", {
            "cellAnchorId": cell_anchor_id, "widths": list(widths),
        }))

    def set_table_style(self, anchor_id: str, style_id: str) -> EditResult:
        """Apply an existing table style at a table or cell anchor, recording it when tracking."""
        return EditResult._from_wire(self._call("set_table_style", {
            "anchorId": anchor_id, "styleId": style_id,
        }))

    def set_table_borders(
        self, cell_anchor_id: str, spec: TableBorderSpec | None = None,
    ) -> EditResult:
        return EditResult._from_wire(self._call("set_table_borders", {
            "cellAnchorId": cell_anchor_id, "spec": spec.to_wire() if spec else {},
        }))

    def set_cell_shading(
        self, cell_anchor_id: str, fill: str | None, scope: str | None = None,
    ) -> EditResult:
        """Shade the anchor's cell, or with ``scope="row"`` every cell of its row. ``scope``
        omitted takes the engine's default, ``"cell"``."""
        args: dict[str, Any] = {"cellAnchorId": cell_anchor_id, "fill": fill}
        if scope is not None:
            args["shadingScope"] = scope
        return EditResult._from_wire(self._call("set_cell_shading", args))

    def set_repeat_header_row(
        self, cell_anchor_id: str, repeat: bool | None = None,
    ) -> EditResult:
        """Mark (or with ``repeat=False`` unmark) the row containing the cell as a repeating
        header row. An omitted ``repeat`` marks it."""
        args: dict[str, Any] = {"cellAnchorId": cell_anchor_id}
        if repeat is not None:
            args["repeat"] = repeat
        return EditResult._from_wire(self._call("set_repeat_header_row", args))

    def set_table_row_options(
        self, cell_anchor_id: str, options: TableRowOptions,
    ) -> EditResult:
        return EditResult._from_wire(self._call("set_table_row_options", {
            "cellAnchorId": cell_anchor_id,
            "repeatHeader": options.repeat_header,
            "allowBreakAcrossPages": options.allow_break_across_pages,
            "heightTwips": options.height_twips,
            "heightRule": options.height_rule,
        }))

    def set_table_properties(self, cell_anchor_id: str, op: TablePropertiesOp) -> EditResult:
        """Word's Table Properties for the table containing the cell (or ``tbl``) anchor: its
        preferred width, alignment, indent, default cell margins and alt text. One undo step."""
        return EditResult._from_wire(self._call("set_table_properties", {
            "cellAnchorId": cell_anchor_id, "op": op.to_wire(),
        }))

    def set_cell_properties(
        self, cell_anchor_id: str, op: CellPropertiesOp, scope: str | None = None,
    ) -> EditResult:
        """The vertical alignment of the anchor's cell, or with ``scope`` ``"row"``,
        ``"column"`` or ``"table"`` of every cell there (a merged cell covering the column
        included). ``scope`` omitted takes ``"cell"``. One undo step."""
        args: dict[str, Any] = {"cellAnchorId": cell_anchor_id, "op": op.to_wire()}
        if scope is not None:
            args["scope"] = scope
        return EditResult._from_wire(self._call("set_cell_properties", args))

    def get_table_properties(self, cell_anchor_id: str) -> TablePropertiesInfo | None:
        """The Table Properties dialog's values for the cell's table, row and cell; None when
        the anchor is not in a table."""
        result = self._call("get_table_properties", {"cellAnchorId": cell_anchor_id})
        return TablePropertiesInfo._from_wire(result) if result is not None else None

    def replace_cell_content(self, cell_anchor_id: str, markdown: str) -> EditResult:
        """Replace content of the canonical ``tc`` anchor. Legacy paragraph-in-cell anchors
        remain translated during the documented compatibility window."""
        return EditResult._from_wire(
            self._call(
                "replace_cell_content",
                {"cellAnchorId": cell_anchor_id, "markdown": markdown},
            )
        )

    # -- raw XML escape hatch ---------------------------------------------

    @property
    def raw(self) -> "_RawOps":
        """Sub-proxy exposing the raw-XML escape hatch (``get_xml``/``insert_xml``/``replace_xml``)."""
        return _RawOps(self)

    # -- internals --------------------------------------------------------

    def _call(self, op: str, args: dict[str, Any]) -> Any:
        if self._closed:
            raise ValueError(f"session {self._handle} is closed")
        if self._active_preconditions is not None and "preconditions" not in args:
            args = {**args, "preconditions": self._active_preconditions.to_wire()}
        payload = {"handle": self._handle, **args}
        return _call(op, payload)


class _RawOps:
    """Raw-XML escape hatch bound to a ``DocxSession``."""

    __slots__ = ("_s",)

    def __init__(self, session: DocxSession) -> None:
        self._s = session

    def get_xml(self, anchor_id: str) -> str:
        return str(self._s._call("raw_get_xml", {"anchorId": anchor_id}))

    def insert_xml(self, anchor_id: str, position: Position, xml: str) -> EditResult:
        return EditResult._from_wire(
            self._s._call(
                "raw_insert_xml",
                {"anchorId": anchor_id, "position": position.value, "xml": xml},
            )
        )

    def replace_xml(self, anchor_id: str, xml: str) -> EditResult:
        return EditResult._from_wire(
            self._s._call("raw_replace_xml", {"anchorId": anchor_id, "xml": xml})
        )
