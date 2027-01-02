# docx-scalpel

**Edit Word documents from Python or an AI agent, and record the edits as native tracked changes.** The Python client for [Docxodus](https://github.com/JSv4/Docxodus), the open-source Word engine.

`docx-scalpel` exposes Docxodus' stateful DOCX editor over a long-running .NET subprocess (`docxodus-pyhost`). The session lives in the host's memory until you explicitly release it, so an LLM agent can issue dozens of small edits against one document without paying the OOXML parse + Unid annotation + projection cost on every call.

> **Status:** Beta. Wheels ship a bundled `docxodus-pyhost` for linux-x64, linux-arm64, osx-arm64, and win-x64; any other platform installs from the sdist and needs a host of its own (see below).

## Installation

```bash
pip install docx-scalpel
```

That resolves a wheel on linux-x64, linux-arm64, osx-arm64, or win-x64 — each carrying a self-contained `docxodus-pyhost` built from the same commit as the release, so there's no .NET runtime to install and no version to pin.

Source installs (`pip install` of the sdist, or `pip install -e .` from a dev clone) don't include a bundled host. Set `DOCXODUS_HOST=/path/to/docxodus-pyhost` to point at one you built, or run `dotnet build tools/python-host/pyhost.csproj` inside a Docxodus monorepo clone — the locator auto-discovers it.

## Quick start

```python
from docx_scalpel import open_session, FormatOp, Position

with open("contract.docx", "rb") as f:
    docx_bytes = f.read()

with open_session(docx_bytes) as session:
    # Walk template placeholders and fill them. The picker returns a string to
    # replace, or None to skip. fill_placeholders handles reverse-offset
    # ordering, $-prefix preservation, and multi-pass nested-bracket convergence
    # in one call.
    result = session.fill_placeholders(lambda p: "filled value")
    print(f"filled {result.filled} placeholders in {result.passes} passes")

    # Add a heading after the first body paragraph.
    proj = session.project()
    first_p = next(
        t for t in proj.anchor_index.values()
        if t.kind in ("p", "h") and t.scope == "body"
    )
    session.insert_paragraph(first_p.id, Position.AFTER, "## Reviewed by counsel")

    # Bold the first 8 characters of that paragraph.
    session.apply_format_by_substring(first_p.id, "Reviewed", FormatOp(bold=True))

    new_bytes = session.save()

with open("filled.docx", "wb") as f:
    f.write(new_bytes)
```

### Create a document from scratch

`create_docx` takes markdown, or a list mixing markdown with typed blocks, and returns the bytes of a
finished Word document:

```python
from docx_scalpel import Heading, Paragraph, Table, create_docx

docx_bytes = create_docx(
    [
        Paragraph("Engagement Letter", style_id="Title"),
        "We will charge the fees below. They are due in **30 days**.",
        Table([["Service", "Fee"], ["Review", "$5,000"]], header_rows=1),
        Heading("Terms"),
        "1. Either party may end this engagement.\n2. New York law governs.",
    ],
    author="Smith LLP",
    footer="Page {page} of {pages}",
)
```

The blocks are `Heading`, `Paragraph`, `ListBlock`, `Table`, `Image`, `PageBreak`, `HorizontalRule`,
`TableOfContents` and `Section`; a paragraph's text can hold `Text`, `Footnote`, `CrossReference`,
`PageNumber` and `Image` items. Options set the fonts, styles, page, headers and footers, and automatic
heading numbers. A mistake raises an error that names its place, e.g. `content[2].rows[1]: ...`.

To draft step by step instead, open a blank document and add the same content to it:

```python
from docx_scalpel import create_blank_docx, open_session

with open_session(create_blank_docx()) as session:
    session.append_content("# Memo\n\nFirst paragraph.")
    session.append_content(Table([["A", "B"], [1, 2]], header_rows=1))
    docx_bytes = session.save()
```

`session.insert_content(anchor_id, position, content)` adds it anywhere in an existing document. Every
block and option is listed in [Creating documents](../docs/architecture/document_creation.md).

### Atomic mutation batches

Use `execute_batch` when a plan spans several edits that must either all land or
all disappear. Atomic is the default; success is one version/undo unit and failure
returns the indexed operation error after restoring the complete package and
history state. Pass `transaction_id="..."` so a retry after a lost response returns
the original result instead of applying again (`result.transaction` carries the
identity; reusing an id for a different batch fails with `transaction_conflict`):

```python
from docx_scalpel import MutationBatchStep

result = session.execute_batch([
    MutationBatchStep("replace_text", {
        "anchorId": first_p.id,
        "markdown": "Replacement text",
    }),
    MutationBatchStep("set_header_text", {
        "anchorId": first_p.id,
        "kind": "default",
        "markdown": "Confidential",
    }),
])
if not result.success:
    print(result.failure.index, result.failure.action, result.failure.error)
```

Select `MutationBatchMode.BEST_EFFORT` explicitly only when retaining successful
steps after another step fails is intended.

### Isolated previews

`preview_batch` takes the same steps and predicts their outcome on a complete clone of the
package. The live session is never a mutation target, so its bytes, version and undo/redo
history are untouched whatever the steps do:

```python
from docx_scalpel import MutationPreviewHtmlMode

preview = session.preview_batch(
    [
        MutationBatchStep("replace_text", {
            "anchorId": first_p.id,
            "markdown": "Proposed replacement",
        }),
    ],
    html_mode=MutationPreviewHtmlMode.FULL,
)
print(preview.html)
print(preview.revision_changes.added, preview.comment_changes.added, preview.warnings)
```

Both `preview_batch` and `execute_batch` return the enriched receipt: `base_version`,
`result_version`, `package_hash`, `{added, removed, modified}` change sets for revisions,
comments and annotations, and `warnings`. `MutationPreviewHtmlMode.SCOPED` renders one block
and requires `html_anchor_id`. `package_hash` is `None` — never `""` — when it could not be
computed, so check it before using it as a replay assertion.

A preview predicts generated values (new anchor ids, comment ids, revision timestamps), but a
later `execute_batch` runs afresh and may generate them differently. `retain=True` keeps the
successful preview's exact result package, and `commit_preview` makes it the live document as
previewed — one undo step, same ids, same `package_hash`:

```python
preview = session.preview_batch(steps, retain=True)
show_to_reviewer(preview.html, preview.revision_changes)
commit = session.commit_preview(preview.retention.preview_id, transaction_id="plan-42-commit")
assert commit.package_hash == preview.package_hash
```

The commit refuses with `EditErrorCode.PREVIEW_STALE`, editing nothing, if the session's
version, package content, tracked-changes mode or revision author moved since the preview,
and with `PREVIEW_NOT_FOUND` once the preview expired, was evicted (8 previews, 64 MiB,
15 minutes per session) or was already committed.

### Delivery receipts from captured evidence

A session opened with `DocxSessionSettings(capture_delivery_evidence=True)` records the
evidence a delivery change receipt needs as its edits execute — the exact package before and
after every mutation, every direct operation's request (the host describes each one), each
`execute_batch` step, transaction ids, and undo/redo lineage — and `build_delivery_receipt`
mints a receipt `verify_delivery_receipt` accepts:

```python
from docx_scalpel import DeliveryReceiptPrivacyProfile, DocxSessionSettings, verify_delivery_receipt

with open_session(docx_bytes, DocxSessionSettings(capture_delivery_evidence=True)) as session:
    session.replace_text(first_p.id, "Final wording")
    session.execute_batch(steps, transaction_id="plan-42")
    bundle = session.build_delivery_receipt(privacy_profile=DeliveryReceiptPrivacyProfile.HASH_AND_SUMMARY)

receipt = bundle.artifact("change-receipt")
artifacts = {a.artifact_id: a.bytes for a in bundle.artifacts
             if a.bytes is not None and a.artifact_id != "change-receipt"}
assert verify_delivery_receipt(receipt.bytes.decode(), artifacts).is_valid
```

Deliver the bundle's `final-docx` artifact: it is the bytes the receipt attests.
`get_delivery_evidence_status()` names the first reason a receipt cannot be minted (capture
off, retention of 256 states / 512 MiB exceeded); the bundle is then `incomplete` and the
receipt artifact carries the reason instead of claiming a history.

A step's `operation` is any mutating session operation, including the structural
table ops (`insert_table`, `insert_table_row`, `merge_cells`, …); read-only
operations, `undo`/`redo`, and session configuration are rejected as
`invalid_batch_step`.

The `with` block is the documented lifecycle path — it calls `session.close()` on the way out, which releases the session from the host's `SessionRegistry`. A `__del__` finalizer is a fallback for forgotten sessions but should not be relied on; interpreter shutdown may skip it.

## Why a subprocess?

`DocxSession` holds a parsed `WordprocessingDocument`, an `AnchorIndex` of Unid-stamped block-level targets, a cached `MarkdownProjection`, and a bounded `UndoRing` of per-part XDocument snapshots. Recreating it costs tens of ms on small docs and seconds on large ones. The subprocess model lets one Python process drive many sessions across many calls, all in one host's memory, until you decide to close them.

Architecture:

```
Python process                 docxodus-pyhost (.NET 10)
─────────────                  ──────────────────────────
DocxSession  ──NDJSON──>       Dispatcher
                               │
                               ▼
                               DocxSessionOps
                               │
                               ▼
                               SessionRegistry (handle → DocxSession)
```

One host per Python process. Many sessions inside the host. `atexit` sends `shutdown` and (if the host doesn't comply) terminates / kills.

Full design + wire-protocol spec: [`docs/architecture/python_docxodus.md`](../docs/architecture/python_docxodus.md).
Delta-spec for the `docx-scalpel` rebrand: [`docs/superpowers/specs/2026-05-26-docx-scalpel-design.md`](../docs/superpowers/specs/2026-05-26-docx-scalpel-design.md).

## Development

### Build the host binary (one-time)

```bash
# From the Docxodus repo root:
dotnet build tools/python-host/pyhost.csproj -c Release
```

This produces `tools/python-host/bin/Release/net10.0/docxodus-pyhost`. `_host_locator.py` discovers it automatically when you `pip install -e .` from a monorepo clone.

For non-monorepo development, set `DOCXODUS_HOST=/path/to/docxodus-pyhost` to override the discovery path.

A `dotnet build` host is framework-dependent, so it needs the .NET 10 runtime at launch. If your *system* `dotnet` is older and .NET 10 lives elsewhere (e.g. `~/.dotnet`), the host will exit with `You must install or update .NET to run this application`; export `DOTNET_ROOT` to point at the newer install. Released wheels are unaffected — they bundle a self-contained host with no runtime lookup.

```bash
export DOTNET_ROOT="$HOME/.dotnet"
```

### Editable install + tests

```bash
cd python
python -m venv .venv
.venv/bin/pip install -e .[test]
.venv/bin/pytest -v
```

### Test layout

- `tests/test_smoke.py` — end-to-end mirror of `Docxodus.Tests/DocxSessionSmokeTest.cs`. v1 acceptance gate.
- `tests/test_lifecycle.py` — proves session persistence, idempotent close, singleton host, finalizer fallback.
- `tests/test_table_addressing.py` — canonical table identities, coordinate resolution, every table mutation, mappings, and anchor-stable reopen.

Tests share the Docxodus monorepo's `TestFiles/` corpus so divergence between Python and .NET on identical inputs is detectable.

## API surface

The `DocxSession` class exposes every op in `Docxodus.Internal.DocxSessionOps` as a snake-case method:

`session.get_anchor_locations()` maps current projected anchors to their package part and a
namespace-independent element XPath, without saving or changing the session. Pass a list of ids
for a subset (`[]` returns none); unknown ids map to `None`. The result includes the live version,
and each location includes its canonical `anchor_id`, `part_uri` and `element_path`. Version-zero
paths work against the caller's original ZIP XML, including repaired packages. Re-query after edits;
see the [path contract](../docs/architecture/docx_mutation_api.md#read-only-package-locations--getanchorlocations-1396).

Package verification is available statelessly as `generate_package_manifest(docx_bytes)` and for
the current logical checkpoint as `session.get_package_manifest()`. Both return frozen typed
dataclasses for the schema documented in
[`package_manifests.md`](../docs/architecture/package_manifests.md); validation failures are
structured findings rather than editable-package exceptions. Closed wire vocabularies decode to
`str` enums, and decimal-string ZIP64 sizes decode to exact Python `int` values.

The default delivery gate is likewise available as `verify_deliverable(docx_bytes, baseline=None)`
and `session.verify_deliverable()`. Both return a typed `DeliverableVerificationResult`. The stateless
form binds the report to the exact supplied bytes; the session form verifies its clean-save
checkpoint and, with the default initial capture, compares it with the exact opening bytes.

| Tier | Methods |
|---|---|
| **Lifecycle** | `save`, `close`, `undo`, `redo`, `get_version`, `get_package_manifest`, `verify_deliverable`, `execute_batch`, `preview_batch`, `to_html`, `register_page_map`, `get_page_map_status`, `get_page_citation` |
| **Projection** | `project`, `project_anchor` |
| **Discovery** | `grep`, `grep_cross_block`, `find_placeholders`, `find_by_text`, `find_all_by_text`, `find_by_regex`, `find_by_kind`, `find_by_annotation`, `find_by_label`, `find_by_bookmark`, `list_annotations`, `exists`, `get_anchor_info`, `get_anchor_infos`, `get_edit_summary`, `remaining_placeholders`, `get_diff` |
| **Inspection** | `list_styles`, `list_outline`, `get_formatting`, `list_inline_spans`, `get_block_metadata`, `get_block_metadatas`, `get_list_membership`, `get_list_levels`, `get_section_info` |
| **Native links/bookmarks** | `list_hyperlinks`, `add_hyperlink`, `update_hyperlink`, `remove_hyperlink`, `list_bookmarks`, `add_bookmark`, `move_bookmark`, `rename_bookmark`, `remove_bookmark`, `add_reference_bookmark`, `update_fields` |
| **Native images** | `get_image_capabilities`, `list_images`, `insert_image`, `replace_image`, `embed_linked_image`, `set_image_dimensions`, `set_image_metadata`, `set_image_floating_layout`, `remove_image` |
| **A: text mutations** | `replace_text`, `replace_text_range`, `replace_text_at_span`, `replace_inner`, `replace_match`, `delete_block`, `move_block`, `move_block_range`, `delete_range`, `delete_section` |
| **B: structural** | `insert_paragraph`, `split_paragraph`, `merge_paragraphs`, `insert_horizontal_rule` |
| **B: headers/footers/page numbers** | `set_header_text`, `set_footer_text`, `ensure_header_footer_visible`, `set_header_footer_kind_enabled`, `insert_page_number_field`, `set_page_numbering`, `clear_page_numbering`, `set_page_setup` |
| **B: footnotes/endnotes** | `insert_footnote`, `insert_endnote`, `list_notes` |
| **B: native comments** | `add_comment`, `add_comment_to_revision`, `add_comment_reply`, `update_comment`, `set_comment_resolved`, `remove_comment`, `list_comments` |
| **C: formatting** | `apply_format`, `apply_format_by_substring`, `set_paragraph_style`, `set_paragraph_format`, `set_list_level`, `remove_list_membership`, `apply_list_format`, `apply_list_format_range`, `set_list_start_override`, `clear_list_start_override`, `set_list_levels`, `continue_numbering`, `set_list_membership`, `get_tab_stops`, `set_tab_stops`, `set_default_tab_stop` |
| **D: tables** | `get_table_metadata`, `resolve_table_cell_anchor`, `resolve_table_cell_coordinate`, `insert_table`, `insert_table_row`, `insert_table_column`, `delete_table_row`, `delete_table_column`, `merge_cells`, `unmerge_cells`, `set_column_widths`, `set_table_style`, `set_table_borders`, `set_cell_shading`, `set_repeat_header_row`, `set_table_row_options`, `set_table_properties`, `set_cell_properties`, `get_table_properties`, `replace_cell_content` |
| **D: tracked changes** | `set_tracked_changes`, `set_revision_author`, `list_revisions`, `accept_revision`, `reject_revision` |
| **E: annotations** | `add_annotation`, `remove_annotation`, `update_annotation`, `move_annotation` |
| **Raw XML** | `session.raw.get_xml`, `session.raw.insert_xml`, `session.raw.replace_xml` |

Every mutation method returns an `EditResult` envelope — transport-level failures raise `DocxodusTransportError`, but a business outcome (`anchor_not_found`, `malformed_markdown`, etc.) returns `EditResult(success=False, error=EditError(...))`. **Never** an exception across the API boundary.

`PageMap` accepts physical pagination materialized by an external renderer. Registration requires
the session's exact document version and validates the renderer fingerprint, page/section order,
canonical anchors, geometry, story, table ownership, and fragment order. Pass the same
`PageCitationRequest` to search/scoped reads to attach citations. Continuous/no-map and stale
layouts return typed unavailable results; the client never guesses page numbers. See the
[portable PageMap contract](../docs/architecture/page_map.md).

For optimistic concurrency, build a `MutationPreconditions` object and use
`session.check_preconditions(...)` for a read-only probe or
`with session.preconditioned(guards): ...` to attach it to each mutation request in
the block. The guard can require the document version, anchor hash/exact visible
text or range/kind/scope, and an exact replacement match count. A mismatch returns
`EditErrorCode.PRECONDITION_FAILED` with structured expected/actual/current target
metadata and leaves bytes, version, and undo history unchanged.

### Stateless functions

Alongside the session API, the package exposes stateless one-shot functions at the module root — no session handle, they take DOCX bytes in and return bytes / data out:

| Function | Signature | Returns |
|---|---|---|
| `convert_docx_to_html` | `(data, options=None)` | HTML `str` |
| `docx_diff_compare` | `(left, right, settings=None)` | redlined DOCX `bytes` (native `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`/`w:rPrChange` markup) |
| `docx_diff_get_revisions` | `(left, right, settings=None)` | `tuple[DocxDiffRevision, ...]` |
| `docx_diff_get_edit_script` | `(left, right, settings=None)` | edit-script JSON `str` |
| `docx_diff_get_semantic_changes` | `(left, right, settings=None)` | versioned `SemanticChangeSet` with typed operations, families, locations, and before/after values |
| `docx_diff_accept_revisions` | `(redline)` | `bytes` — accept every tracked change (≡ the right side of the diff) |
| `docx_diff_reject_revisions` | `(redline)` | `bytes` — reject every tracked change (≡ the left side) |
| `docx_diff_consolidate` | `(base, reviewers, settings=None)` | multi-author redlined DOCX `bytes` — merge N `DocxDiffReviewer` diffs against one shared base |
| `docx_diff_get_conflicts` | `(base, reviewers, settings=None)` | `tuple[DocxDiffConflict, ...]` |
| `docx_diff_get_consolidated_revisions` | `(base, reviewers, settings=None)` | `tuple[DocxDiffConsolidatedRevision, ...]` |
| `docx_diff_get_consolidated_edit_script` | `(base, reviewers, settings=None)` | edit-script JSON `str` |

The `docx_diff_*` family is a thin client over Docxodus' `DocxDiff` IR diff engine, with the
engine's defaults, deliberately: it mirrors .NET's `DocxDiff`, not the `DocxCompare.Compare` front
door that the `redline` CLI, the browser's `compareDocuments` and the MCP `docxodus_compare` tool use.
The engine compares the accepted view of each input's body, but copies carried-over parts (headers,
footers, unchanged notes) verbatim, so pending tracked changes in an input's header or footnotes
survive into the redline under their original authors. To compare as Word's Compare does (and as the
front door does), pass `DocxDiffSettings(pre_accept_input_revisions=True)`. Tune pairwise comparisons with `DocxDiffSettings` and N-way consolidation with `DocxDiffConsolidateSettings` (whose `conflict_resolution` takes a `ConflictResolution` value). `DetectMoves`/format-change tracking, header/footer comparison, and per-reviewer attribution all round-trip through these calls.

**Two reviewers editing one phrase.** Consolidation reports a conflict when two reviewers make
different changes to the same words, or add different text at the same spot. Reviewers who make
the identical change agree, and that is not a conflict. Edits to different words are all kept. So
if one reviewer changes "six dozen" to "nine dozen" and another adds "extra" after "dozen", there
is no conflict, and accepting everything reads "nine dozen extra", which neither of them wrote.
The desktop word processor's own combine feature does the same.

If you would rather see that as a conflict, split the text only at sentence punctuation, so a
whole sentence counts as one piece. Pass the same settings to both calls:

```python
from docx_scalpel import (
    ConflictResolution, DocxDiffConsolidateSettings, DocxDiffSettings,
    docx_diff_consolidate, docx_diff_get_conflicts,
)

settings = DocxDiffConsolidateSettings(
    diff=DocxDiffSettings(word_separators=".;!?"),
    conflict_resolution=ConflictResolution.BASE_WINS,
)
conflicts = docx_diff_get_conflicts(base, reviewers, settings)
redline = docx_diff_consolidate(base, reviewers, settings)
```

This applies to the whole document, so two different edits to the same unbroken stretch of a
sentence now conflict (reviewers who make the identical edit still agree). A change of
formatting, punctuation or a picture still splits a sentence into separate pieces, and edits to
different pieces do not conflict. Read the conflicts before you rely on the merged wording.

**Numbered entries.** Some documents put a short label on its own line before each entry: "P1",
then the entry's text, then "P2", and so on. Adding or removing an entry changes every later
label, and the comparison can then report the entries' unchanged text as moved. Telling it that
a paragraph needs at least two words before it is used to line the documents up makes it match
the entries by their text instead, so each label just shows its number changing:

```python
from docx_scalpel import DocxDiffSettings, docx_diff_compare

redline = docx_diff_compare(left, right, DocxDiffSettings(minimum_anchor_word_count=2))
```

Leave it at the default, 0, for other documents.

**Fonts and sizes that come from the theme or the document defaults.** A redline cannot track a change
to the document defaults, the theme or a table style's borders. By default it keeps the original's, so
rejecting everything gives back the original exactly, and such a change may not show after accepting.
To make the redline and its accepted view look like the revised document, take them from it instead:

```python
from docx_scalpel import DocxDiffFormattingSource, DocxDiffSettings, docx_diff_compare

settings = DocxDiffSettings(untracked_formatting_source=DocxDiffFormattingSource.REVISED)
redline = docx_diff_compare(left, right, settings)
```

Rejecting then restores the original's text and tracked formatting, but not those three.

For an open session, `session.get_semantic_changes()` compares the exact opening package with the
current logical checkpoint. It requires the default
`DocxSessionSettings(capture_initial_projection=True)`. The schema and package-suppression rules are
documented in [`semantic_diff.md`](../docs/architecture/semantic_diff.md).

```python
from docx_scalpel import docx_diff_compare, docx_diff_get_revisions, DocxDiffSettings

with open("v1.docx", "rb") as f: left = f.read()
with open("v2.docx", "rb") as f: right = f.read()

redline = docx_diff_compare(left, right, DocxDiffSettings(author_for_revisions="Reviewer"))
for rev in docx_diff_get_revisions(left, right):
    print(rev.type, rev.text)
```

## Portable history files

`open_history_archive(bytes)` opens a standalone readonly history. `history.document(id)`
binds version controls; `history.import_history_archive(bytes)` resumes exact history in
host-owned storage. See the [short usage guide](../docs/history-clients.md#python) and
[real archives](../TestFiles/HistoryArchive/README.md). No transport or autosave is added.

## License

MIT. The Python client for [Docxodus](https://github.com/JSv4/Docxodus), which began as a fork of Open-Xml-PowerTools.
