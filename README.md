<p align="center">
  <img src="docxodus-logo.png" alt="Docxodus" width="380">
</p>

<p align="center">
  <strong>The open-source Word engine for AI agents and the apps around them.</strong><br>
  Open a real contract, change one clause, and get back the same .docx with that change tracked in Word.<br>
  Everything you didn't touch stays as it was.
</p>

<p align="center">
  <a href="https://github.com/JSv4/Docxodus/actions/workflows/ci.yml"><img src="https://github.com/JSv4/Docxodus/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="https://www.nuget.org/packages/Docxodus"><img src="https://img.shields.io/nuget/v/Docxodus?label=nuget" alt="NuGet"></a>
  <a href="https://www.npmjs.com/package/docxodus"><img src="https://img.shields.io/npm/v/docxodus?label=npm" alt="npm"></a>
  <a href="https://pypi.org/project/docx-scalpel/"><img src="https://img.shields.io/pypi/v/docx-scalpel?label=pypi" alt="PyPI"></a>
  <a href="https://opensource.org/licenses/MIT"><img src="https://img.shields.io/badge/License-MIT-yellow.svg" alt="License: MIT"></a>
  <a href="https://jandira-tech.github.io/neurotic_docx_bench/"><img src="https://raw.githubusercontent.com/jandira-tech/neurotic_docx_bench/main/docs/badges/redline-11-chill-neurotic-benched.svg" alt="neurotic_docx_bench"></a>
</p>

---

```python
from pathlib import Path
from docx_scalpel import DocxSessionSettings, TrackedChangeMode, open_session

contract = Path("contract.docx").read_bytes()
settings = DocxSessionSettings(
    tracked_changes=TrackedChangeMode.RENDER_INLINE, revision_author="Contract agent")

with open_session(contract, settings) as doc:
    clause = doc.find_by_text("registered office")
    doc.replace_text_range(clause.id, "State of Delaware", "State of Nevada")
    doc.add_comment(clause.id, None, "Contract agent", "Client is a Nevada corporation.")
    Path("redline.docx").write_bytes(doc.save())
```

Run on the [NVCA model charter](TestFiles/NVCA-Model-COI.docx), this writes one tracked
deletion, one tracked insertion and one comment. Of the 44 files inside the `.docx`, 40 come back
byte for byte the same; the other four are the document body, the setting that turns tracking on,
and the two that register the comment. [A test](python/tests/test_readme_example.py) runs the
example and checks those numbers.

That is the Python client, `pip install docx-scalpel`. [Get started](#get-started) has .NET,
JavaScript and the command line, and [For AI agents](#for-ai-agents) has the MCP server.

| How an agent can edit a contract | What happens to the contract |
|---|---|
| Read and write the raw XML | Most of what the model reads is markup, and one misplaced element can leave a file Word won't open. |
| Convert to markdown, edit, generate a new `.docx` | You get a new document. The original's styles, numbering, footnotes and headers don't come with it. |
| **Docxodus** | The model reads markdown with an id on every block and edits by id. The rest of the document is left alone, and a reviewer accepts or rejects each change in Word. |

The same engine compares two documents into a redline, merges several reviewers' copies into one,
renders to HTML and PDF, builds new documents from markdown or typed content, and runs a Word-style
editor in the browser. It comes as a **.NET library**, a **JavaScript/TypeScript package**, a **Python
client**, an **MCP server** and three **CLI tools**, so a document behaves the same everywhere.

**From JavaScript it is an ordinary package.** Plain ES modules with TypeScript types bundled:
`import` it in the browser or in Node, pass a `File` or `Uint8Array`, `await` the result. There is no
.NET to install and no server to run — the engine ships inside the package as WebAssembly.

```
                    ┌───────────────────────────────────────────┐
  your .docx  ──▶   │       Docxodus  ·  one Word engine        │   ──▶   .docx  (lossless)
                    └────┬─────────┬──────────┬──────────┬──────┘
                         │         │          │          │
                      render     edit      compare    project
```

Every screenshot below is real output, captured from the
[NVCA model financing documents](https://nvca.org/model-legal-documents/) — the venture-financing
forms that every startup lawyer actually redlines.

---

## For AI agents

An agent reads a document as markdown in which every block carries an anchor id, edits by anchor
instead of re-sending the file, and saves a `.docx` whose untouched formatting, numbering and
footnotes are exactly what they were.

| The agent needs to… | Use |
|---|---|
| Call tools over the Model Context Protocol | [`Docxodus.McpServer`](tools/mcp-server/README.md) — 23 tools over stdio: create, open, search, edit, format, comment, compare, track changes, save |
| Script edits from Python | [`docx-scalpel`](python/README.md) — `pip install docx-scalpel`, no .NET install |
| Call it from JavaScript or TypeScript, in a browser or Node, with no server | [`docxodus`](docs/npm-package.md) — `npm install docxodus`, import `docxodus/core`; ES modules with types included |
| Shell out | `redline old.docx new.docx out.docx`, `docx2html document.docx` |

The MCP server is zero config: paste this into your client. It runs through `dnx`, which comes with
the .NET 10 SDK, so install that first. The server runs locally and makes no network calls once
installed.

```json
{
  "mcpServers": {
    "docxodus": {
      "command": "dnx",
      "args": ["Docxodus.McpServer", "--yes"]
    }
  }
}
```

`dotnet tool install -g Docxodus.McpServer` installs it as the `docxodus-mcp` command instead, and
from a clone it runs with `dotnet run --project tools/mcp-server`.

Pair it with the [OpenContracts](https://github.com/Open-Source-Legal/OpenContracts) MCP server and
an agent can look up how a clause was settled in past agreements, then write that language into a
draft as a tracked change with a comment citing the source:
[both servers in one configuration](tools/mcp-server/README.md#with-opencontracts-precedent-in-tracked-changes-out).

[`llms.txt`](docs/llms.txt) is a plain-text index of the same ground for a model to read: each
common task — compare, render, convert to markdown or PDF, edit, accept and reject changes — with
the call that does it on every surface. It is also served at
<https://jsv4.github.io/Docxodus/llms.txt>.

---

## Compare — a redline Word will open

Docxodus compares two Word documents structurally — a docx diff, or a blackline if that is your
firm's word for it — and emits **native Word tracked-changes markup**:
`w:ins`, `w:del`, `w:moveFrom`/`w:moveTo`, and `w:pPrChange`. Not a text diff with highlighting — a
file you can hand to opposing counsel, who accepts and rejects changes in Word as usual.

![A redlined venture financing agreement](docs/images/redline.png)

One frame, four kinds of change, all detected automatically: a **struck definition** (red), an
**inserted definition** (green), **word-level substitutions** inside an otherwise untouched sentence
(`Series A` replacing a blank; `means` replacing `shall mean and include`), and a **move** — the
interpretation clause struck at the bottom in purple and re-inserted at the top, linked as one
operation rather than reported as an unrelated delete and insert. Note the list numbering: it
renumbers as if every change were already accepted — the struck `(g)` is followed by the live
`(g)`, exactly the duplicate-number display Word uses in All Markup view — so the letters a reader
cites are the final document's.

- **Round-trip contract:** `accept(compare(left, right)) ≡ right` and `reject(...) ≡ left`, verified
  at the block-text level.
- **The diff is also data.** `GetRevisions()` returns typed revisions carrying stable
  `kind:scope:unid` anchors; `GetEditScriptJson()` returns the whole edit script as JSON, so you can
  drive a review UI or an approval workflow without parsing OOXML.
- **Semantic verification.** `GetSemanticChanges()` returns a deterministic, versioned change set
  for text, formatting, styles, numbering, tables, sections, stories, review data, relationships,
  media, and opaque package changes while suppressing serialization-only noise;
  `GetSemanticChangesJson()` emits its JSON representation.
- **Deliverable gate.** `DeliverableVerifier.VerifyDeliverable()` combines bounded package/schema
  validation, cross-part closure, workflow residue, baseline-aware findings, expected deltas, and
  digest-bound renderer artifacts into one canonical pass/failed report. Default report operations
  are also available through WASM/npm, Python, and MCP.
- **Delivery change receipts.** `DeliveryChangeReceiptBuilder` binds one delivery into a
  canonical, hash-addressed record — source/delivered package identities, every normalized
  request and transaction with its undo/redo lineage, requested/derived/unexpected change
  attribution, typed semantic evidence, page citations pinned to a render fingerprint, and
  the digest of every artifact — and `DeliveryChangeReceiptVerifier` re-checks all of it
  from raw bytes, so a recipient can verify what an automated edit did (and that nothing
  else changed) without trusting the system that produced it. Core .NET today; the
  cross-surface ripple is tracked in #520.
- **N-way consolidate.** Merge many reviewers' copies against one base into a single multi-author
  tracked-changes document, with a structured conflict report.
- Headers and footers are compared too — the way Word's own "Headers and footers" option does.

Two entry points share one engine:

- **`DocxCompare.Compare`** — the front door, and the one to start from. It compares the
  *accepted* view of each input, as Word's Compare does, so documents that already carry tracked
  changes still produce a clean redline. The `redline` CLI and the browser package's
  `compareDocuments` go through it.
- **`DocxDiff`** — the engine underneath. Call it directly when you want more than a redlined
  document: revisions as data, the edit script, semantic changes, N-way consolidation, or the
  engine's own defaults. Those defaults compare each input's raw markup, including any tracked
  changes it already has, which turns a revision-bearing input into whole-document churn unless you
  set `PreAcceptInputRevisions` (or `PreserveInputRevisions`).

`DocxDiff` replaced the older `WmlComparer` engine, which was removed in v11.0.0.

See [`docs/architecture/ir_diff_engine.md`](docs/architecture/ir_diff_engine.md).

---

## Render — fidelity, not approximation

DOCX → HTML that keeps the things naive converters drop: justification, style inheritance, legal
numbering, tables, images, comments, headers and footers, and real footnotes with back-references.

![The NVCA model charter rendered to HTML](docs/images/render.png)

- **Paginated mode** flows content into real page boxes with per-page numbers, page-anchored
  footnotes, and running heads — a print-accurate preview in the browser.
- **Tracked changes render as `<ins>`/`<del>`** with author metadata and move-aware styling (that's
  exactly what the redline screenshot above is).
- **Comments** render endnote-style, inline, or in a margin; annotations can be overlaid
  incrementally without re-converting the document (~0.3 ms to add one, vs. a full re-conversion).
- `HtmlToWmlConverter` goes the other way.

---

## Project — a text view an LLM can actually address

`WmlToMarkdownConverter` renders a document as markdown where **every block carries a stable id**.
The same document, two views, one addressing system:

![Markdown projection beside the rendered document](docs/images/projection.png)

An anchor like `{#p:body:09612b1c13…}` is content-derived and survives edits elsewhere in the
document. That gives an agent something a raw text dump can't: a way to *point*.

- Read the markdown, decide "rewrite the indemnification clause", write back to that anchor.
- Anchors are shared across the whole stack — the same id addresses a projection block, a rendered
  DOM node (`data-anchor`), a diff revision, and an edit target.
- Resolve intent to anchors by text, regex, kind, bookmark, or annotation id; enumerate and safely
  mutate native hyperlinks and multi-paragraph bookmarks — no re-walking the
  document.
- Also exports to [OpenContracts](docs/architecture/opencontracts_export.md) format with PAWLS page
  layout and token positions, for NLP and document-analysis pipelines.

---

## Create — a document from nothing

Describe a document as markdown, as typed blocks, or as a mix, and get a finished `.docx`: native styles,
numbering, tables, footnotes, cross-references, sections, headers and footers.

```ts
import { initialize, createDocx } from 'docxodus/core';

await initialize();
const docx = createDocx([
  { type: 'paragraph', text: 'Services Agreement', styleId: 'Title' },
  '# Fees\n\nFees are due in **30 days** of each invoice.',
  { type: 'table', headerRows: 1, rows: [['Service', 'Fee'], ['Contract review', '$5,000']] },
], { author: 'Smith LLP', footer: 'Page {page} of {pages}', headingNumbering: [{ text: '%1.' }] });
```

The same description works in .NET (`DocxSession.CreateDocxBytes`), Python (`create_docx`) and over MCP
(`docxodus_open` with `create: true`), and the same blocks can be added to a document that is open. A mistake
is refused with its place, such as `content[2].rows[1]`, rather than left for Word to find. See
[`docs/architecture/document_creation.md`](docs/architecture/document_creation.md).

---

## Edit — programmatically, or in a browser

`DocxSession` is a stateful, anchor-addressed editor over the live document. Every mutation returns a
typed result envelope — no exceptions across the API boundary — and the document stays a real,
valid `.docx` the whole time.

Text and structure (replace, split, merge, insert, delete), tables (insert/delete rows and columns),
formatting (character ranges, paragraph styles, lists, borders), headers and footers, page numbering,
footnotes and endnotes, annotations, bounded undo/redo, and a raw-OOXML escape hatch for anything
the markdown subset can't express. Set `TrackedChanges = RenderInline` and edits are recorded
as native tracked changes. Comments and annotations are applied directly, since they aren't
revisions; any other edit that can't be tracked is refused, not applied silently.

`DocxEditor` is the browser editor built on top of it — framework-agnostic TypeScript, WASM engine,
no server:

![The in-browser DOCX editor](docs/images/editor/editor-overview.png)

The document you see is the document you get: edits go through the session, and **only the changed
block re-renders** — so a structural op costs ~90–360 ms on a 346-block, 94-footnote filing
template, not the ~6 s a full remount used to take. `save()` returns lossless bytes.

The ribbon covers the Word most people use — fonts, colour and highlight, paragraph spacing and
the numbering gallery, styles read from the document, find and replace, links, pictures, tables
with merge and shading, page setup, tracked changes with accept/reject — and comments render the
way Word renders them: the range highlighted inline, the thread as a bubble in the margin.
Headers and footers are edited in place on the page.

<p align="center">
  <img src="docs/images/editor/comments.png" alt="Comment bubbles beside the page" width="49%">
  <img src="docs/images/editor/paginated.png" alt="Page view with a footer being edited in place" width="49%">
</p>

More of the surface — ribbon anatomy, the comment gutter, in-page headers and footers, per-operation
costs — is in [`docs/architecture/editor_ui_surface.md`](docs/architecture/editor_ui_surface.md).

---

## Get started

<table>
<tr><th align="left">.NET</th><th align="left">JavaScript / TypeScript</th></tr>
<tr valign="top"><td>

```bash
dotnet add package Docxodus
```

```csharp
using Docxodus;

var redline = DocxCompare.Compare(
    new WmlDocument("v1.docx"),
    new WmlDocument("v2.docx"));

redline.SaveAs("redline.docx");
```

</td><td>

```bash
npm install docxodus
```

```ts
import { initialize, compareDocuments } from 'docxodus/core';

await initialize();
const redline = await compareDocuments(v1, v2);
```

Use `docxodus/core` for the engine in Node or browser code. Browser editor APIs such as
`DocxEditor` and `mountRibbon` are available from `docxodus`.

</td></tr>
<tr><th align="left">Python</th><th align="left">CLI</th></tr>
<tr valign="top"><td>

```bash
pip install docx-scalpel
```

```python
from docx_scalpel import open_session

with open_session(docx_bytes) as s:
    s.replace_text(anchor, "new text")
    out = s.save()
```

</td><td>

```bash
dotnet tool install -g Redline
redline old.docx new.docx out.docx
```

Also `Docx2Html` and `Docx2OC`, plus
[standalone binaries](https://github.com/JSv4/Docxodus/releases)
for Windows, Linux and macOS.

</td></tr>
</table>

Opening an editor in a page is a few lines more — see [`npm/examples/editor.html`](npm/examples/editor.html)
for a complete ribbon implementation, and [`docs/npm-package.md`](docs/npm-package.md) for the
TypeScript API and React hooks.

---

## Where it runs

| Surface | Package | Notes |
|---|---|---|
| .NET 10 library | [`Docxodus`](https://www.nuget.org/packages/Docxodus) (NuGet) | The engine. Everything else wraps it. |
| JavaScript / TypeScript (browser and Node) | [`docxodus`](https://www.npmjs.com/package/docxodus) (npm) | Plain ES modules with bundled types; the engine is WebAssembly inside the package, so there is no .NET install and no server. Web Worker and React hooks included. |
| Python | [`docx-scalpel`](https://pypi.org/project/docx-scalpel/) (PyPI) | Long-running host process, so an agent can issue dozens of edits against one open session. *Beta; wheels for linux-x64/arm64, osx-arm64, win-x64.* |
| CLI | `Redline`, `Docx2Html`, `Docx2OC` | `dotnet tool install -g`, or download a self-contained binary. |
| MCP server | [`Docxodus.McpServer`](https://www.nuget.org/packages/Docxodus.McpServer) (NuGet) | Stdio server for AI agents, command `docxodus-mcp`. `dotnet tool install -g`, or run with `dnx`. |
| DOCX → PDF | [`@docxodus/export`](https://www.npmjs.com/package/@docxodus/export) (npm) | Paginated HTML and PDF from Node or `docxodus convert`, through a pinned Chromium. |

---

## What else is in the box

| | |
|---|---|
| **New documents** | [Create one](#create--a-document-from-nothing) from markdown or typed content on every surface, start from a blank one, or convert HTML with `HtmlToWmlConverter` in .NET |
| **DocumentBuilder** | Merge and split DOCX files, with section and style fidelity |
| **OpenXmlRegex** | Regex search/replace across DOCX |
| **RevisionProcessor** | Accept and reject tracked revisions, byte-to-byte |
| **FormattingAssembler** | Resolve and flatten inherited formatting |
| **MetricsGetter** | Extract document metrics — styles, fonts, languages |
| **ExternalAnnotationProjector** | Overlay annotations onto rendered HTML without touching the DOCX |

---

## Documentation

Design docs for every subsystem live in [`docs/architecture/`](docs/architecture/). The ones worth
reading first:

| Doc | What it covers |
|---|---|
| [`ir_diff_engine.md`](docs/architecture/ir_diff_engine.md) | `DocxDiff` — pipeline, edit script, settings, parity with Word |
| [`semantic_diff.md`](docs/architecture/semantic_diff.md) | Stable semantic-change schema, package coverage, canonicalization, and limits |
| [`docx_agent_server.md`](docs/architecture/docx_agent_server.md) | The MCP server — every tool, its arguments and result shape |
| [`docx_mutation_api.md`](docs/architecture/docx_mutation_api.md) | `DocxSession` — full surface, anchor lifecycle, error catalog, markdown subset |
| [`document_creation.md`](docs/architecture/document_creation.md) | Creating documents — content blocks, document options, and the same call on every surface |
| [`native_content_controls.md`](docs/architecture/native_content_controls.md) | Native Word content-control registry, fills, binding/lock safety, and transports |
| [`delivery_change_receipt.md`](docs/architecture/delivery_change_receipt.md) | Deterministic delivery receipts, LIFO lineage, exact semantic/package artifacts, privacy, citations, and verification |
| [`markdown_projection.md`](docs/architecture/markdown_projection.md) | The projection spec and anchor format |
| [`docx_converter.md`](docs/architecture/docx_converter.md) | `WmlToHtmlConverter` internals |
| [`editor_ui_surface.md`](docs/architecture/editor_ui_surface.md) | The browser editor, control by control |
| [`ooxml_corner_cases.md`](docs/ooxml_corner_cases.md) | Where Word disagrees with the spec — and what we do about it |

---

## Build and test

```bash
dotnet build Docxodus.sln            # build
dotnet test Docxodus.Tests/Docxodus.Tests.csproj   # .NET unit tests

cd npm && npm install && npx playwright install chromium
npm run build && npm test           # WASM + Playwright browser tests
```

`npm run build` compiles the library to WebAssembly (`scripts/build-wasm.sh`) and bundles the
TypeScript — re-run it after touching C#, TypeScript, or the test harness, or the browser tests will
run against stale artifacts. Release builds treat warnings as errors. See
[`CLAUDE.md`](CLAUDE.md) for the full development workflow and repository layout.

## Requirements

The .NET 10.0 SDK, to build from source. Consumers of the npm and PyPI packages need no .NET
install of their own.

## Part of the Open Source Legal stack

Open-source infrastructure for legal AI. Each project works on its own, and they are built to fit together.

| Layer | Project | What it does |
| --- | --- | --- |
| Backend | [OpenContracts](https://github.com/Open-Source-Legal/OpenContracts) | Document backend: ingestion, annotation, permissions, citation graph and agents behind GraphQL, REST and MCP |
| Parse | [Doc Chipper](https://github.com/Open-Source-Legal/doc-chipper) · [Warp-Ingest](https://github.com/Open-Source-Legal/Warp-Ingest) | PDF, DOCX and text in; text, token layout and structure out |
| Word | **Docxodus** (this repository) · [Python-Redlines](https://github.com/JSv4/Python-Redlines) | Render, edit and redline .docx with native tracked changes |
| Extract | [Tabula Razer](https://github.com/Open-Source-Legal/tabula-razer) | Run a fieldset across a corpus and get grounded JSONL per field |
| Data model | [contract-data-model](https://github.com/Open-Source-Legal/contract-data-model) | Token layers, annotations and relationships as Python types and JSON Schema |
| Display | [react-contract-annotate](https://github.com/Open-Source-Legal/react-contract-annotate) | Control-free React viewer and annotator for PDF and DOCX |

Recipe: [give an AI agent Word tracked changes](https://opensource.legal/articles/give-an-agent-word-tracked-changes). More projects and guides at [opensource.legal](https://opensource.legal).

## License

MIT — see [LICENSE](LICENSE).

Contributors are asked to sign the [Contributor License Agreement](CLA.md); the CLA bot prompts
you on your first pull request, and signing is a single comment.

---

*Built on the shoulders of [Open-Xml-PowerTools](https://github.com/OfficeDev/Open-Xml-PowerTools).
Thanks to Eric White, Thomas Barnekow, and all original contributors.*
