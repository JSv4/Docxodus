# Agent-Facing DOCX Editing Server (MCP)

**Status:** Implemented. Source: `tools/mcp-server/` (`Program.cs`, `Dispatcher.cs`, `SessionStore.cs`,
`ToolCatalog.cs`, `JsonRpc.cs`, plus the storage layer `IDocumentStore.cs`,
`LocalFileDocumentStore.cs`, `DocumentStores.cs`). Tests:
`Docxodus.Tests/McpServerDispatcherTests.cs` (`MCP###`). Packaged as the `dotnet tool`
`docxodus-mcp`.

## What this is

A [Model Context Protocol](https://modelcontextprotocol.io) (MCP) server that lets an AI agent
open a `.docx` file, read it, edit it through a small set of high-level tools, and save it back
— entirely locally over stdio, no network calls, no telemetry. It is the agent-facing counterpart
to `tools/python-host/` (a stdio host for a *library-shaped* API, one request per method call):
this server groups the same underlying `DocxSession` surface into a smaller number of
**intent-shaped tools**, because that is the granularity an LLM tool-calling loop wants — a model
picks from a short, memorable list of verbs (`docxodus_edit`, `docxodus_format`,
`docxodus_table`, `docxodus_links`, …) with an `action` discriminator, rather than one MCP tool per one of
`DocxSession`'s ~40 public methods.

Every tool call ultimately routes through `Docxodus.Internal.DocxSessionOps` (and, for tracked
changes, the public `RevisionProcessor` plus `Docxodus.Internal.DocxDiffOps`) — the exact same
facade the WASM bridge and the Python stdio host use. No new editing logic lives in this server;
`Dispatcher.cs` is argument-shape translation only.

### Why this shape

Document-editing MCP servers built around "open a file into a stateful in-memory session,
address every subsequent edit by a stable anchor id, group many operations under a handful of
grouped-intent tools (read / preview / pagination / search / edit / format / create / list /
comment / annotate / links / images / content-controls / track-changes / batch-mutate / table), save on request" are a known-good shape for this problem — it matches how
this class of tool is used in practice: an agent reads a projection once, holds anchor ids in its
context, and issues a sequence of small, anchor-addressed mutations before saving. This server
adopts that shape but is a clean-room implementation against Docxodus's own `DocxSession` engine
— no code or fixtures from any other project were copied into this repository. Where Docxodus
doesn't yet have a matching capability, the corresponding tool/action is either omitted or
explicitly documented as a gap below, rather than faked.

## Architecture

```
MCP client (stdin/stdout, newline-delimited JSON-RPC 2.0)
     │
     ▼
tools/mcp-server/Program.cs        — JSON-RPC transport: initialize, tools/list, tools/call
     │
     ▼
tools/mcp-server/Dispatcher.cs     — (tool, action) → Docxodus API call; arg parsing only
     │                                also: tools/mcp-server/SessionStore.cs (external session_id
     │                                → DocxSessionOps handle + opened-from location)
     │
     ├──▶ IDocumentStore  ─────────  where bytes come from and go to (see Document storage)
     │      LocalFileDocumentStore    scope-rooted local filesystem — the only backend today
     ▼
Docxodus.Internal.DocxSessionOps / DocxDiffOps   (the same facade the WASM bridge and
     │                                             tools/python-host route through)
     ▼
Docxodus.DocxSession   (the real work — see docs/architecture/docx_mutation_api.md)
```

`SessionStore` is the one piece of state this server owns that `DocxSessionOps` doesn't: a
string `session_id` → `{ handle, location }` map. The external protocol uses that
unguessable id as its document capability, while `docxodus_save` uses the remembered location
to write back without requiring the caller to repeat the path. Tracked-revision resolution now
mutates the live session through `DocxSessionOps`; it does not rebind a whole-document transform.

Session ids are 16 random bytes, not a counter. The id **is** the capability — holding one is
what lets a caller act on that document — so a guessable id would let anything able to make tool
calls address a session it was never handed.

## Wire protocol

Newline-delimited JSON-RPC 2.0 on stdin/stdout — the MCP stdio transport. Diagnostics go to
stderr only. Alternatively, `docxodus-mcp --http PORT` serves the same protocol over a minimal
streamable-HTTP binding (each POST carries one message and gets one `application/json` response —
no SSE, no session-id handshake, no TLS), so the server can sit behind a tunnel (`ngrok http PORT`)
for remote-MCP or ChatGPT Apps development. Requests are serialized under a lock either way; the
session registry assumes single-threaded access.

- `initialize` → `{ protocolVersion, capabilities: { tools: {}, resources: {}, extensions: { "io.modelcontextprotocol/ui": ... } }, serverInfo }`
  — the requested `protocolVersion` is echoed when present (every implemented method is
  shape-stable across published revisions; the UI extension negotiates via `capabilities.extensions`)
- `notifications/initialized` → no response (notification)
- `tools/list` → `{ tools: [ { name, description, inputSchema, _meta? }, ... ] }` — the 20 tools below
- `tools/call` params `{ name, arguments }` → `{ content: [ { type: "text", text: <JSON string> } ], isError }`
  (plus `structuredContent`/`_meta` on the two preview-related tools — see "Inline preview" below)
- `resources/list` / `resources/read` / `resources/templates/list` — serve the `ui://` viewer
  template (see "Inline preview" below)

**`isError` semantics:** a tool result is marked `isError: true` when either (a) the JSON text is
a Docxodus `EditResult`-shaped object with `"success": false` (anchor not found, malformed
markdown, etc. — a normal business outcome the agent should see and can often recover from), or
(b) the dispatcher itself threw (bad arguments, unknown session id, unknown tool/action). Neither
case is a JSON-RPC protocol error — those are reserved for malformed JSON-RPC envelopes and
unknown methods, which a well-behaved client should never produce.

## Session lifecycle

```
docxodus_open(path) → session_id          # or docxodus_open(path, create: true, content?) for a new document
   ↓ (any number of docxodus_edit / docxodus_format / docxodus_create / docxodus_table /
   ↓  docxodus_list / docxodus_comment / docxodus_annotate / docxodus_links / docxodus_images / docxodus_track_changes /
   ↓  docxodus_mutations calls)
docxodus_save(session_id, path?)
   ↓
docxodus_close(session_id)
```

Sessions are in-memory only; `docxodus_close` (or process exit) discards unsaved changes.
Anchor ids returned by `docxodus_open` → `docxodus_get_content`/`docxodus_search` remain valid
across mutations per the anchor-lifecycle contract in `docs/architecture/docx_mutation_api.md`
(the `created`/`removed`/`modified` lists on every `EditResult` are the ground truth — don't
assume an anchor you haven't seen invalidated is still resolvable forever, but do trust that
list).

### Anchor stability across save→reopen

Within one session anchors are stable, but a plain `docxodus_save` deliberately strips the
`PtOpenXml:Unid` bookkeeping they are derived from (clean OOXML out by default — persisting it
bloats a file by hundreds of KB; see `docs/architecture/docx_mutation_api.md`). After a
save→`docxodus_close`→`docxodus_open` round-trip, anchors for content that was inserted or
edited in the previous session therefore 404 with `anchor_not_found` (unchanged content gets
the same deterministic ids back; changed content does not).

When a workflow knows it will need a close+reopen — the concrete case is switching
`trackedChanges` mode mid-workflow, which is also an open-time-only setting — opt in:

- `docxodus_open(persistAnchorIds: true)` makes every save of that session keep the
  bookkeeping, so a session reopened over the saved file resolves the same anchor ids.
- `docxodus_save(persistAnchorIds: true|false)` overrides the open-time choice for one save:
  `true` makes a single anchor-stable checkpoint from a default session; `false` produces a
  clean deliverable from a session that was opened anchor-stable.

Both default to the stripping behavior; nothing changes for callers that pass neither.

## Document storage

Everything this server reads or writes goes through one small interface, `IDocumentStore`:
`Resolve` (turn a caller-supplied location into the canonical in-scope identifier, or reject it),
then byte-level `Read`/`Write` of an already-resolved location. `DocumentStores` is the single
owner of "which backend, rooted where," built once at startup from the environment — the same
single-owner-facade shape the core library uses for `DocxSessionOps`/`DocxDiffOps`.

Today there is exactly one backend, `LocalFileDocumentStore`. The seam exists so that adding
another — object storage, a content repository — is a new `IDocumentStore` implementation plus a
case in `DocumentStores.Create`, with no change to the dispatcher, the tool schemas, or any
session logic. The interface is deliberately three methods over opaque location *strings* rather
than a filesystem-shaped API, so a backend without directories doesn't have to pretend to have
them.

### Isolation is a property, not a check

A store is constructed **already rooted at its scope**, and every location a tool call names
passes through `Resolve` before anything touches it. There is no read or write path that skips
resolution, so a session physically cannot name a document outside its scope — the guarantee
doesn't depend on remembering to write an `if` in the dispatcher.

The rules `LocalFileDocumentStore` enforces:

- A **relative** location resolves under the scope root.
- An **absolute** location is accepted only if it canonicalizes to something inside that root.
  This is what keeps ordinary local use working — with the default root, an agent can open
  `~/Downloads/contract.docx` by its natural path — while a narrower root confines the exact same
  unmodified tool surface completely.
- Containment is checked against **symlink-resolved** paths, both root and candidate, resolving
  every component from the volume root down rather than just the leaf. The case that motivates
  it: `{root}/link → /elsewhere`, then naming `{root}/link/secret.docx`, whose own leaf is not a
  link at all — leaf-only resolution (and deepest-existing-ancestor resolution) both miss it.
  Dangling links are detected by reading the link rather than following it, so a link to a
  not-yet-existing directory can't be used as a write escape.
- Segment boundaries are respected, so `/srv/base-2` is not inside `/srv/base`. The check uses
  `Path.GetRelativePath` rather than a string prefix test, which also gets the platform's case
  rules right.

### Configuration

Backend and root are **operator configuration, never tool arguments** — if the agent could name
a backend or a root per call, the scope would be chosen by the very thing it exists to contain.
The only storage input a tool call carries is a location *within* the configured store.

| Variable | Meaning |
|---|---|
| `DOCXODUS_STORAGE_BACKEND` | Backend id. Only `file` is implemented; defaults to `file`. |
| `DOCXODUS_STORAGE_ROOT` | Directory every location must resolve inside. Defaults to the user's home directory — permissive enough for real local work, still a genuine boundary. Set it narrower to confine the server; set it to the filesystem root to opt out of confinement entirely. |
| `DOCXODUS_STORAGE_SCOPE` | Optional single path segment appended to the root, making the effective root `{root}/{scope}`. Two processes launched with different scopes cannot see each other's documents. |

Misconfigured storage is fatal at startup rather than surfaced per call: a server that answered
`tools/list` and then failed every open would be harder to diagnose than one that refuses to
start with the reason on stderr.

### How scope reaches the server

`DOCXODUS_STORAGE_SCOPE` is supplied by **whoever launches the server**, not by the agent, which
never learns it and has no argument through which to name one. That is deliberate: stdio MCP has
no in-band authentication — there is no channel on which a caller proves who it is, because the
process was spawned by the client and whatever env and credentials it was spawned with *is* the
authorization. Server-side ACL logic would only ever be checking a self-asserted identity, so the
scope belongs at the trust boundary that actually exists: process spawn.

Two consequences worth stating plainly:

- **Persistence is free.** The scope is a stable path segment, so passing the same value next
  session reaches the same documents. There is no scope registry, no token format, and no
  revocation list — persistence is the filesystem's.
- **One process spans exactly one scope.** A caller needing documents from two scopes runs two
  server processes. That is a real constraint, and the right one: it keeps the isolation boundary
  identical to the process boundary rather than introducing an in-process notion of "current
  tenant" that a confused agent could be talked across.

This design assumes the launching client is trusted to pick its own scope. Handing a scope to
something *not* trusted to choose one would need a verifiable capability token (signed, so the
server can confirm it issued it) — deliberately not built, since it also brings a revocation
problem that has no good answer at this layer.

## Tool reference

Three lifecycle tools, four read/preview tools, thirteen grouped-intent tools, and three sessionless
operations (`docxodus_compare`, `docxodus_deliver`, `docxodus_verify_receipt`). Every grouped tool takes `sessionId` plus an
`action` string; see `tools/mcp-server/ToolCatalog.cs` for the exact JSON Schema advertised over
`tools/list` (this section is the narrative version).

### Object arguments: `options`, `rule`, `spec`

Fifteen actions take one object argument, the same object the facade, the stdio host, WASM and
npm take, and MCP parses it with the same `DocxSessionJson` parser (issue #1025):

| Object | Actions |
|---|---|
| `options` | `docxodus_edit` `replace_text_range`; `docxodus_create` `insert_table`, `insert_table_of_contents`, `insert_table_of_figures`, `insert_table_of_authorities`; `docxodus_table` `insert`; `docxodus_links` `insert_cross_reference`; every mutating `docxodus_content_controls` action except `remove_repeating_item` |
| `rule` | `docxodus_create` `insert_horizontal_rule` |
| `spec` | `docxodus_table` `set_borders` |

So every field the facade supports is reachable, for example
`{"action":"replace_text_range", …, "options":{"maxReplacements":1}}` or
`{"action":"insert_horizontal_rule", …, "rule":{"style":"dotted","size":24,"color":"FF0000"}}`.

Before #1025, MCP spread these objects across top-level properties (`caseSensitive`,
`ruleStyle`, `borderScope`/`borderStyle`/`borderSize`/`borderColor`, `bindingPolicy`, `levels`, …)
and could not reach some fields at all. The flat properties are still accepted as deprecated
aliases, and the schema still lists them, marked deprecated. `tools/mcp-server/ObjectArguments.cs`
is the one table of them and the one place they are folded into the object. A field sent both
ways must carry the same value, or the call is refused, as with every other deprecated alias.
`caseSensitive` is the negation of `options.ignoreCase`. With neither sent, MCP still matches
case-insensitively, which was its default before the object existed. The flat `ruleStyle` keeps its
narrower `single | double | thick` enum, while `rule.style` takes any OOXML border style. New
options are added as object fields only, never as new flat properties.

### Lifecycle

| Tool | Arguments | Result |
|---|---|---|
| `docxodus_open` | `path` (a location within the configured scope — see Document storage), `create?` (start a new document there instead of opening one), and with it `content?`, `documentOptions?` and `overwrite?` (see [Creating documents](document_creation.md)), `trackedChanges?` (`accept`\|`render_inline`\|`strip_deletions`), `revisionAuthor?`, `undoDepth?`, `persistAnchorIds?` (default false — see Anchor stability below), `captureInitialProjection?` (default true; false frees the per-session baseline copy of the opening package and makes `semantic_changes`/diff formats refuse), `captureDeliveryEvidence?` (default false; records every mutation's exact before/after package, each tool call's request, transaction ids and undo/redo lineage so `docxodus_deliver` can mint a `changeReceipt` — see `delivery_change_receipt.md`) | `{ sessionId, path, created? }` — `path` is the **resolved** location; `created: true` for a new document, which is not on disk until it is saved |
| `docxodus_save` | `sessionId`, `path?` (resolved the same way; defaults to the location the session was opened from), `persistAnchorIds?` (per-call override of the session's open-time setting; absent = use it) | `{ path, bytesWritten }` |
| `docxodus_close` | `sessionId` | `{ closed: true }` |

### `docxodus_history` — grouped history

Session-scoped immutable history over the opt-in host-configured `DOCXODUS_HISTORY_ROOT`.
Actions: `read`, `updates`, `create`, `list`, `get`, `export`, `materialize`, `replay`,
`resolveTime`, `restore`, `render`, `exportDocx`, `exportArchive`, `importArchive`,
`operations`, `getOperation`, `exportOperationProposal`, and `compare` (two retained IDs).
Archive import accepts `archiveB64` (64 MiB decoded cap) only for the session's exact embedded
document identity; never remaps it or overwrites a different local head.
Shares the .NET/npm/Python history facade and existing
MCP dispatch/session gate; adds no transport. `create` captures the session's clean bytes,
while restore appends history without modifying the session or source file. Document identity
is the canonical scoped session location, never a caller-selected history key.
See [history clients](../history-clients.md#mcp) for fields, precise counters, and rendering.

### `docxodus_get_content` — read

`format`: `markdown` (anchor-addressed projection — `DocxSessionOps.Project`/`ProjectAnchor`),
`html` (`DocxSessionOps.RenderHtml`/`RenderBlockHtml`), `text` (markdown with a best-effort
regex-based syntax strip — an approximation, not a real markdown parser; use `markdown` for
anything that needs to survive a write-back), `blocks` (every addressable block's
`BlockMetadata` — style id/name, outline level, list facts), `styles` (the document's style catalog
with resolved high-signal properties), `outline` (the headings as Word's Navigation Pane lists
them, each with the `lastAnchorId` that `move_block_range` takes), `formatting` (explicit direct/effective paragraph and run
formatting for `anchorId`), `spans` (enumerable mutation-compatible inline spans for `anchorId`),
`manifest` (the full deterministic OPC inventory, three package identities, relationships, facts,
and validation findings described in [`package_manifests.md`](package_manifests.md)),
`semantic_changes` (the document-wide, versioned semantic change set from the opening package to
the current logical checkpoint),
and `info` (`GetEditSummary` plus the `SectionInfo` governing `anchorId`, or the first body block
when it is omitted). `anchorId` is required for `formatting`/`spans` and forbidden for `manifest`,
which always covers the complete logical package; otherwise it optionally scopes
`markdown`/`text`/`html` to one block's subtree via
`ProjectionDepth.SubtreeAndFollowingSiblings`. The full markdown/text/blocks
reads include every projected package story, including `hdr*`/`ftr*`; an `anchorId` returned by
`set_header_text` or `set_footer_text` can also be handed straight back to markdown, text, or HTML
read-back. (The unscoped continuous HTML render is body-oriented; use the story anchor for
header/footer HTML.)

`semantic_changes` requires the opening baseline captured by the default
`captureInitialProjection: true` setting and rejects `anchorId`; a partial subtree would violate the
schema's package-wide completeness contract. See [`semantic_diff.md`](semantic_diff.md).

The read surface is designed for inspect-before-edit workflows: style ids returned by `styles`,
anchors returned by list/section/formatting records, and `(anchorId, span)` pairs returned by
`spans` are accepted unchanged by the corresponding mutation tools.

### `docxodus_preview` — render for the inline widget

`{ sessionId, anchorId? }` → the same converter profile as `docxodus_get_content format:"html"`
(`DocxSessionOps.RenderHtml`, or `RenderBlockHtml` when `anchorId` is given), but shaped for a UI
host instead of the model: the markup rides in the result's `_meta["docxodus/html"]`, which MCP
Apps hosts deliver to the widget (`ui/notifications/tool-result`) and ChatGPT exposes as
`window.openai.toolResponseMetadata` — while `content`/`structuredContent` carry only
`{ sessionId, anchorId?, htmlLength }`. A multi-hundred-KB render therefore costs the model's
context nothing. Call it again after edits to refresh the view; the widget's Refresh button does
exactly that via widget-initiated `tools/call`. See "Inline preview" below.

This preview is continuous until #434 provides a server-side paginated HTML substrate. With a
valid citation token it displays the exact cited page label and highlights the source anchor, but
returns `pageNavigation: "unavailable_continuous_preview"` rather than pretending a physical page
box exists.

### `docxodus_pagination` — register or consume an exact PageMap

`action: register` validates a renderer-materialized `PageMap`; `status` and `cite` consume it
with an exact `{ documentVersion, rendererFingerprint }` token. Mutations stale the map
automatically. Continuous/no-map, stale, fingerprint-mismatched, and unmapped-anchor results are
explicitly unavailable. The server does not estimate pages or bundle a browser; see
[`page_map.md`](page_map.md).

### `docxodus_search` — find text or blocks, get reusable anchor ids back

`mode: text` and `regex` use `DocxSessionOps.Grep` (returns span + context, not just an anchor —
useful for a follow-up `apply_format`/`replace_text_at_span`-style edit, though this server only
exposes the anchor-level ops from `docxodus_edit`/`docxodus_format` today). `mode: kind`,
`annotation`, `bookmark` use `FindByKind`/`FindByAnnotation`/`FindByBookmark` (anchor-only
results). Text/regex searches remain body-only by default for backward compatibility; optional
`scope: body|headers|footers|header_footer|all` widens them to every part in those story
categories (`headers` covers every `hdr*`, not merely `hdr1`). Text/regex results carry the
reusable id at `enclosingAnchor.id`; anchor-only results carry it at `id`. Either is the same
anchor every other tool's `anchorId`/`cellAnchorId` argument expects — this server doesn't invent
a separate "search result handle" concept; Docxodus's anchors already are one.
All search modes accept the exact citation token and attach a citation envelope to each result.

### `docxodus_edit` — text/block CRUD + undo/redo

`insert_paragraph`, `replace_text`, `replace_text_range`, `delete_block`, `move_block`,
`move_block_range`, `delete_range`, `replace_text_at_span_with_format`, `update_fields`, `delete_section`, `split_paragraph`, `merge_paragraphs`,
`undo`, `redo` → the identically-named
(camelCase) `DocxSession` methods via `DocxSessionOps`. `replace_text_at_span_with_format` takes an
optional `deletedTextSide` (`before`/`after`) that puts a zero-length insertion on that side of content
at the offset that takes no room in the offsets: tracked deleted text, a picture, a field that counts no text, or a note citation
that is the only such content at the offset. `markdown` payloads use the supported
subset documented in `docx_mutation_api.md` (ATX headings, bulleted/ordered lists, bold/italic/
code/strike, links, hard breaks).

### `docxodus_format` — formatting

`apply_format`/`apply_format_by_substring` (`FormatOp`: bold/italic/underline/strike/code/color/
vertAlign/fontSizePts/fontFamily/highlight/caps/smallCaps), `set_paragraph_style`, `set_paragraph_format`
(`ParagraphFormatOp`: alignment/indentDelta/firstLineIndent/hangingIndent/spacingBefore/
spacingAfter/lineSpacing/lineSpacingRule/pageBreakBefore/topBorder/bottomBorder/clearBorders —
indent/spacing values are twips (1440 = 1in, 20 = 1pt); `firstLineIndent`/`hangingIndent` are
one either/or `w:ind` slot (setting one evicts the other, both in one call is rejected);
`lineSpacing` is measured per `lineSpacingRule` (`auto` default = 240ths of a line, so 240 =
single/480 = double; `exact`/`atLeast` = twips); `topBorder`/`bottomBorder` add or replace a
`w:pBdr` edge, `clearBorders` removes the whole `w:pBdr` before either is applied in the same
call), `set_list_level`, `remove_list_membership`, `apply_list_format`.

`get_tab_stops` is a read: the paragraph's stops in effect, the ones its styles give it, and the
default tab interval. `set_tab_stops` takes `stops`, an array of
`{positionTwips, alignment?, leader?}`, and makes them the ones in effect; an empty array clears
them all. `set_default_tab_stop` takes `twips` and no `anchorId`, and is refused while changes are
tracked.

### `docxodus_create` — new structural content

`insert_content` takes any amount of content in one call: `content` is markdown (with tables and rules), or an
array mixing markdown strings with typed blocks, in the form [Creating documents](document_creation.md)
describes. It goes beside `anchorId`, or at the end of the document when that is omitted, as one undo step; a
part that cannot be built fails the whole call with its place in the message. It is a batch step like any other
insert.

The other actions insert one thing each: `insert_paragraph`, `insert_heading` (sugar: builds a `"#".."######" + " " + text` markdown
payload and calls `InsertParagraph` — Docxodus has no separate heading-insert primitive, so this
server composes one from the paragraph op and the markdown subset's ATX-heading support),
`insert_table`, `insert_horizontal_rule`, `insert_footnote`, `insert_endnote`,
`insert_page_number_field`, plus the header/footer story actions from the existing session API:

- `set_header_text` / `set_footer_text`: `bodyAnchorId` selects the governing section,
  `kind: default|first|even` selects its running story, and `markdown` replaces that story's
  content. The result's `created` list contains the new `p:hdr*`/`p:ftr*` paragraph anchor.
  Under tracked changes over an existing story, the story's last paragraph is kept and takes the
  new text, so it comes back in `modified` (and `created` holds only paragraphs added before it);
  take the page-number target from `modified` in that case. A tracked `even` story while
  odd/even pages is off, or a story the section inherits from an earlier one, is refused with
  `tracked_operation_unsupported`.
- `ensure_header_footer_visible`: `bodyAnchorId` + `kind` enables Word's first-page or even-page
  visibility flag for a story already referenced by that section (default is a successful no-op).

The existing `insert_page_number_field` composes with the returned story paragraph: pass its id
as `anchorId` to append `PAGE`/`NUMPAGES` inside the header/footer, exactly as it already does for
any other paragraph. No MCP-only editing logic is involved; all three routes are thin calls into
`DocxSessionOps`.

Section layout and the note listing (issue #1026) are thin calls into `DocxSessionOps` as well.
Each section action takes `anchorId`, any body block of the section, and the object arguments
are taken whole under their canonical name `op`, the same object the other transports send:

- `set_page_setup`: `op` is `{pageWidthTwips?, pageHeightTwips?, landscape?, marginTopTwips?,
  marginBottomTwips?, marginLeftTwips?, marginRightTwips?, headerDistanceTwips?,
  footerDistanceTwips?}`. Omitted fields stay unchanged, and invalid geometry fails with
  `invalid_page_setup` without touching the section.
- `set_page_numbering`: `op` is `{start?, format?}`, the section's `w:pgNumType`.
  `clear_page_numbering` removes it.
- `set_header_footer_kind_enabled`: `kind: first|even` and a required `enabled` turn Word's
  "Different first page" or "Different odd & even pages" switch on or off.
- `list_notes` (read-only): a required `endnotes` boolean picks footnotes or endnotes. The result
  is `{"notes":[{id, defAnchorId, ordinal}]}` in citation order, where `ordinal` is the number Word
  displays. Like the other listings it runs outside the mutation guard, and it is not a
  `docxodus_mutations` step.

The four section actions are batchable `docxodus_mutations` steps, and a direct call is
recorded as delivery evidence like every other mutation.

### `docxodus_list` — list membership

`apply_format` (promotes/demotes a paragraph to a real, auto-numbered `w:numPr` list via
`ApplyListFormat`; a markdown `"- item"` / `"1. item"` payload written through the create or
edit tools reaches the same numbering owner directly, see `docx_mutation_api.md`), `apply_format_range` (the same conversion across a
contiguous sibling run via `ApplyListFormatRange(firstAnchorId, lastAnchorId, format)` — one call
instead of one per item, and the members are *guaranteed* to share one `w:num` instance so the
sequence stays intact), `set_level`, `remove`, `get_membership`. `listFormat` accepts the full
`ListFormat` vocabulary: `bullet`, `decimal`, `lowerLetter`, `upperLetter`, `lowerRoman`,
`upperRoman`, plus the `*Parenthesis` variants of the numbered formats (`decimalParenthesis` →
`(1)`, `lowerRomanParenthesis` → `(i)` — the legal-drafting presets) and `none` (issue #313).

### `docxodus_comment` — native Word review comments (issues #300, #317, and #341)

`add`/`reply`/`resolve`/`update`/`remove`/`list` over `DocxSession`'s comment API — real
`w:comment` markup with `w:commentRangeStart`/`End` + `w:commentReference` body plumbing,
visible in Word/Google Docs/LibreOffice's Reviewing pane. `add` requires exactly one target:
a body paragraph (`anchorId` + optional `span`) or a tracked change from
`docxodus_track_changes list` (`revisionId`; `span` is not accepted). Revision targeting brackets
the change's live extent, preserving the comment as an anchored range or collapsed point after
accept/reject. Both forms require `author`; `initials`/`date` are optional and `w:date` is written
only when provided, keeping output deterministic. `reply` takes the parent
definition's `commentAnchorId`, gives the reply its own definition/id plus an adjacent reference,
and links it with Word's `w15:paraIdParent` metadata; only the thread root owns range markers,
so nested replies inherit that range through reference-only parents. `resolve` addresses
one comment by `commentAnchorId`; `resolved` defaults true and false reopens it without losing
parentage. Flat comments are upgraded with find-or-created `commentsExtended.xml` and
`commentsIds.xml` parts when first replied to or resolved.

`list` returns part-order entries, each carrying the comment's numeric `id` (the `w:id` that
rendered HTML exposes as `data-comment-id`), with additive `parentAnchorId` and `resolved` fields
when a Word extension entry exists; an absent field means legacy/flat metadata rather than reopened.
`update`/`remove` use the same definition anchor. Removing a comment also prunes the extension
entries it owned and clears child links that would otherwise dangle. Documented at
`docs/architecture/docx_mutation_api.md` (Comments section).

### `docxodus_annotate` — annotation overlay

`add`/`update`/`remove`/`move`/`list`/`find` over `DocxSession`'s Tier E annotation API
(`AddAnnotation`/`UpdateAnnotation`/`RemoveAnnotation`/`MoveAnnotation`/`ListAnnotations`/
`FindByAnnotation`) — a highlight + label overlay stored in a bookmark and a custom-XML part
(`Docxodus/DocumentAnnotation.cs`), documented at `docs/architecture/custom_annotations.md`.
Deliberately distinct from `docxodus_comment`: the overlay semantically tags regions for
external tools (e.g. OpenContracts) and never appears in Word's Reviewing UI.

### `docxodus_links` — native hyperlinks, bookmarks, and cross-references

`list_hyperlinks`/`add_hyperlink`/`update_hyperlink`/`remove_hyperlink` and
`list_bookmarks`/`add_bookmark`/`move_bookmark`/`rename_bookmark`/`remove_bookmark` map directly to
the first-class session API, and `insert_cross_reference` (issue #545) inserts a Word-faithful
`REF` field targeting an existing bookmark at a character offset — a real field Word re-resolves
on refresh, not an internal hyperlink. Its `options.referenceNumber`/`hyperlink`/`includePosition`
booleans are the field's `\r`/`\h`/`\p` switches, and the written `w:fldSimple` carries a
cached result run (the bookmarked text, or the target's auto-number under `referenceNumber`) so
non-recomputing renderers show a faithful snapshot. `options.numberNoContext`
(`\n`) and `numberFullContext` (`\w`) are the other number switches; `pageNumber` writes a `PAGEREF`
whose cached result is `cachedPage` (or a dirty `1`). `add_reference_bookmark` takes the `anchorId`
of a heading or numbered item and returns, as `bookmarkName`, the hidden `_Ref` bookmark over it. A
missing or incoherent bookmark fails with `missing_bookmark_target`. Hyperlink targets use `kind: "external"|"internal"`; bookmark
ranges use `startAnchorId`/`startOffset` and `endAnchorId`/`endOffset`. List actions accept the
same numeric `ProjectionScopes` flag mask as the core API, comments included — a comment
paragraph is anchor-addressable and owns its own hyperlink relationships like any other story.

The result is structured enough for an agent to round-trip unchanged: hyperlink ids feed update
or remove, while bookmark names feed move/rename/remove. Missing targets, duplicate/invalid names,
cross-part ranges, active inbound links, unsupported inline boundaries, and tracked-mode metadata
edits are ordinary typed `EditResult` failures. External relationships are owned by the actual
body/header/footer/note part; internal targets are relationship-free `w:anchor` links.

### `docxodus_images` — native Word images

`capabilities` needs no session and reports the runtime's exact formats, operations, writable
wrap/reference vocabulary, limits, units, and lack of network/file I/O. `list` accepts
`scope: body|headers|footers|footnotes|endnotes|comments|all` and returns one occurrence per DrawingML
`a:blip` or VML `v:imagedata`, including owner part, anchor/span, relationship topology, detected
binary format and dimensions, rendered size, metadata, floating layout, an explicit
`canMutate`/`unsupportedReason` summary, and an `operations` matrix answering
`replace`/`embed_linked`/`set_dimensions`/`set_metadata`/`set_floating_layout`/`remove` one by
one for the session's current tracked-change mode (issue #762).

`insert` takes a paragraph `anchorId`, `characterOffset`, `imageBase64`, and optional placement,
size, metadata, and floating-layout options. `replace`, `embed_linked`, `set_dimensions`,
`set_metadata`, `set_floating_layout`, and `remove` consume the `imageId` returned by insert/list.
This JSON tool accepts bytes only as base64: it never interprets a URL or local path, and
malformed base64 is a typed `invalid_image_data` result. Rendered width/height are points;
floating offsets and wrap distances are exact EMUs. Omitted insert size uses intrinsic pixels at
96 DPI (0.75 point/pixel).

Coverage follows the markup, and `capabilities.markups` publishes the same matrix per family:
embedded canonical DrawingML pictures take every operation; a linked picture takes
`embed_linked` (the caller's fetched bytes become an embedded media part) instead of `replace`;
an SVG or artistic-effect picture refuses `replace` but sizes, describes and removes; legacy VML
replaces, sizes, describes and removes but refuses `set_floating_layout`; a canonical
`mc:AlternateContent` picture changes every branch at once; multi-picture drawings stay
inspection-only. PNG, JPEG, GIF, BMP, TIFF and WebP are writable, and floating wrap covers
`none`/`square`/`tight`/`through`/`top_and_bottom` (tight/through take an optional
`wrapPolygon`). Under `render_inline` every image mutation is recorded natively: an insert is a
tracked insertion, and any change to an existing picture is a tracked deletion of its run plus a
tracked insertion of the changed copy, so accepting yields the intended picture and rejecting
restores the original bytes, relationship, metadata and geometry. The full core and
cross-language contract is in `docs/architecture/native_images.md`.

### `docxodus_content_controls` — native Word content controls (issue #452)

`list` accepts `scope: body|headers|footers|footnotes|endnotes|comments|all` and returns every
structured-document tag in outer-before-inner story order: the stable `sdt:` anchor, family
(`plain_text`, `rich_text`, `checkbox`, `date`, `drop_down_list`, `combo_box`, `picture`,
`repeating_section`, `repeating_section_item`, `unsupported`), placement
(`inline`/`block`/`row`/`cell`/`unknown`), owning part and scope, parent anchor and depth, the
native `w:sdtPr` metadata (`nativeId`, `tag`, `alias`, `lock`, `showingPlcHdr`), any
data-binding, current text, list item values, and an explicit `canMutate`/`unsupportedReason`
decision.

That decision is the whole point of `list`: it evaluates the *same* gates a mutation would, in
the same order, so a plan built from the registry does not turn into a batch of guaranteed
failures. It accounts for malformed or duplicate native ids, malformed ancestors, unsupported
families and placements, nested targets, repeating-section topology, picture topology, bookmark
ranges the fill would orphan or that an internal hyperlink still targets, locks (own or
inherited), data bindings (own or inherited), **and the session's tracked-change mode** — under
`render_inline` a checkbox, date or list control reports `canMutate: false` with the tracked
reason (its state lives in `w:sdtPr`, which no revision covers), while text, rich-text and
picture fills and repeating-item add/remove record native tracked changes (issue #763). Each
entry also carries `nestedControlAnchorIds` and an `operations` array — one
`{ operation, nestedControls?, canMutate, reason? }` per operation of the family, and per
nested policy when the target contains nested controls — evaluated by the very gate the
operation applies, so an agent can pick the option that will apply instead of guessing.

`fill_text`, `fill_rich_text`, `set_checked`, `set_date`, and `select_item` replace the target's
complete `w:sdtContent` payload while preserving the wrapper and its `w:sdtPr` metadata (the
placeholder definition survives; only `w:showingPlcHdr` is cleared). They are refused for
row/cell placements and when the replacement would orphan a bookmark range or dangle an
internal hyperlink. A target containing nested controls refuses by default; `fill_text` and
`fill_rich_text` take `nestedControls: preserve` (keep every nested control in place and
replace only the content outside them, optionally filling named nested text controls through
`childFills: { anchorId: text }` in the same call) or `nestedControls: replace` (discard the
whole payload, nested controls included — each is reported removed, and a locked or
data-bound nested control refuses). `fill_picture` retargets the blip
relationship of the single canonical embedded image a picture control owns — it does not rebuild
the payload. `add_repeating_item`/`remove_repeating_item` clone or drop one direct
`w15:repeatingSectionItem`; the clone gets fresh `w:sdtPr/w:id`, `wp:docPr` and `w14:paraId`
identities, and a section whose item carries markup whose identity is semantic (bookmarks,
comment or note references, permissions, custom-XML or tracked-revision ranges) is refused
rather than duplicated.

`options.bindingPolicy` defaults to `preserve`: a data-bound control fails closed with
`content_control_bound`. `detach_target` removes only the selected control's own
`w:dataBinding`/`w15:dataBinding` element; a binding on any ancestor still fails closed, and the
custom-XML part itself is never touched. The full core and cross-language contract is in
`docs/architecture/native_content_controls.md`.

### `docxodus_track_changes` — list/accept/reject tracked changes, switch recording mode, prove reversibility

`set_mode` (issue #304) switches how the session records its *own subsequent* edits —
`mode: "accept" | "render_inline" | "strip_deletions"` (the same values `docxodus_open`'s
`trackedChanges` takes), plus optional `revisionAuthor` (absent = leave the current author
unchanged; empty string = reset to the `"docxodus"` default). Backed by
`DocxSession.SetTrackedChanges`/`SetRevisionAuthor`: session configuration, not a document
mutation — not undoable, and already-applied markup is never touched (switching to `accept`
does not resolve existing revisions — that's `accept_all`; switching to `render_inline` does
not retroactively track prior direct edits). The response echoes the now-current state:
`{"success":true,"trackedChanges":"render_inline","revisionAuthor":"Reviewer A"}`. Before this
action existed, flipping the mode meant `docxodus_save` → `docxodus_close` → `docxodus_open`
(and, without `persistAnchorIds`, losing every anchor id at that boundary); that dance is no
longer needed for mode switching.

Once a mutation actually emits native revision markup, the session also enables
`w:trackRevisions` in `settings.xml` (creating the part when absent), so Word keeps tracking later
interactive edits. This setting is distinct from display: `docxodus_get_content(format: "html")`
always renders pending markup as `<ins>`/`<del>`; accepting or rejecting it requires an explicit
track-changes action.

`list` (issues #318 and #455) reads the live, part-aware revision registry. It includes
content, paragraph/row/property changes, named moves, cell insert/delete/merge operations,
content-control envelopes, and numbering-property revisions across body, headers, footers,
footnotes, and endnotes. Each entry carries an opaque stable `rev2-…` id, coarse `type`, exact
`family`, native `constituentIds`, author/date/text, owning `partUri` and canonical `scope`, all
affected anchors, and a fail-closed `resolutionStatus` plus diagnostic when needed.
This replaced the original listing, which re-diffed `RevisionProcessor.RejectRevisions` vs
`.AcceptRevisions` output through `DocxDiffOps.GetRevisionsJson` — that shape had no stable
identity to address, substituted engine-default authors/dates for the markup's real ones, and
cost ~3s on a 49-page document. `author`, `changeType`, `family`, `resolutionStatus`, and
`partUri` are display-only filters. The session facade applies them
(`DocxSessionOps.ListRevisions(handle, RevisionListFilter)`), so the stdio host, the Python
`list_revisions(...)` keywords and the npm `listRevisions(filter)` filter the same way. The
`docxodus_search` `maxResults` cap is the facade's too.

`accept`/`reject` resolve ONE revision by `revisionId` as an ordinary undoable session
mutation (`DocxSession.AcceptRevision`/`RejectRevision` — no whole-document
`RevisionProcessor` round-trip, no session rebind, anchors stay live), returning the standard
EditResult envelope with the affected blocks in `modified`/`removed`. An unknown or
already-resolved id fails with `revision_not_found`. Unsafe registry entries fail with a typed
unsupported/malformed/ambiguous error. `accept_all`/`reject_all` use that same resolver,
rebuilding the live registry after each entry; the complete operation is atomic and undoable.

`prove_reversibility` (issue #464) answers a different question from the rest of this tool: not
*what* is in the redline, but whether the redline is honest. Given `baselinePath` and
`intendedFinalPath` — both resolved through the document store like any other location, so
neither can escape the server's scope — it accepts only the session's *generated* revisions and
checks that the result reproduces the intended final, rejects only those same revisions and
checks that the result reproduces the baseline, and reports whether any pre-existing review state
was consumed on either path. The response is the canonical
`redline-reversibility-proof/v1` document described in
`docs/architecture/redline_reversibility_proof.md`.

The package under proof is the session's **clean-save checkpoint** — the same bytes
`docxodus_get_content(format: "verification")` gates — so an agent proves what it would ship
rather than an anchor-annotated working copy. Two consequences follow from this being evidence
rather than a mutation: it is read-only and never appears in the session's undo history, and it
is deliberately **not** a `docxodus_mutations` step, because a batch is a sequence of mutations.

Malformed, encrypted, and safety-limited inputs come back as typed proof findings rather than
errors, and fail closed: when a package cannot be admitted, neither path is attempted at all, so
a partial result can never be misread as evidence.

### `docxodus_compare` — versions into one attributed redline (issue #466)

Sessionless: `baselinePath` plus either `revisedPath` (two-way `DocxDiff` compare) or
`revisedPaths` (N-way consolidate, each reviewer's changes attributed to the matching `authors`
entry) produce a native tracked-changes redline written to `outputPath`. Every path — inputs and
output — resolves through the document store's containment check exactly like `docxodus_open`'s,
so the tool can neither read nor write outside the server's scope. The response summarizes the
generated revisions by author; the written file is a plain DOCX an agent then opens with
`docxodus_open` to inspect, comment on, resolve, or prove with `prove_reversibility`.

Two-way and fan-out comparisons go through the `DocxCompare` front door (issue #1006), the same
policy as the `redline` CLI and the browser's `compareDocuments`: each input's own pending tracked
changes are accepted before comparing, as Word's Compare does. Identical packages follow the same
rule (issue #1894): with pending changes they return the accepted view, without them the baseline
unchanged. The raw engine already compares the accepted view of the body, but it copies
carried-over parts (headers, footers, unchanged notes) verbatim, so their pending markup used to leak
into the redline under its original authors. N-way consolidate takes the same policy through
`DocxCompare.Consolidate`'s settings helper (issue #1020): the baseline and every reviewer copy are
accepted before they are merged.

A third form, `mode: "fan_out"` (issue #617), reads `revisedPaths` as *separate* comparisons
rather than one merge: the baseline is compared against each entry on its own and each redline is
written to the matching `outputPaths` entry, with the response carrying one result per pair. The
default for `revisedPaths` stays consolidate, so this has to be asked for. What makes it worth a
mode rather than a loop of two-way calls is that the baseline is read **once** for the whole set —
the read is the largest stage of a comparison, so a loop pays for the baseline once per
counterparty. A revised version that fails carries its `error` and the rest of the fan-out still
completes.

Some documents put a one-word number label on its own line before each entry: "P1", then the
entry's text, then "P2", and so on. Adding or removing an entry changes every later label, and the
comparison can then report the entries' unchanged text as moved. A minimum anchor word count of 2
tells it that a paragraph needs at least two words before it is used to line the documents up. The
entries are then matched by their text, and each label shows only its number changing. It works in
all three forms, and the default is 0:

```json
{ "baselinePath": "schedule-v1.docx", "revisedPath": "schedule-v2.docx",
  "outputPath": "changes.docx", "minimumAnchorWordCount": 2 }
```

A redline cannot track a change to the document defaults, the theme or a table style's borders. By default
it keeps the original's, so rejecting is exact and such a change may not show after accepting. In the
two-way and fan-out forms `"untrackedFormattingSource": "revised"` takes them from the revised document
instead: the redline and its accepted view look like the revised document, and rejecting restores the
original's text and tracked formatting but not those.

It is sessionless because it operates on stored documents, not the open session's state, and it
is not a `docxodus_mutations` step for the same reason a proof is not: a batch is a sequence of
session mutations, and this mutates no session.

### `docxodus_mutations` — atomic batches, explicit partial apply, or isolated preview

`steps: [{ tool, args }]` where `tool` is one of `docxodus_edit`/`docxodus_format`/
`docxodus_create`/`docxodus_table`/`docxodus_list`/`docxodus_comment`/`docxodus_links`/
`docxodus_images`/`docxodus_content_controls`/`docxodus_track_changes` (their `undo`/`redo` and
read-only actions — e.g. `get_membership`, comment `list` — are rejected as steps; a batch is a
sequence of *mutations*). A step may also be written flat — the action and its arguments
directly beside `tool`, the same shape as the standalone tool call — and the server lifts the
non-envelope keys into `args` (issue #596); a step with neither `args` nor `action` gets an
error that spells out the nested shape.

`mode: atomic` is the recommended default. The server preflights every supported
action, required argument/enum, and step precondition against the batch-start state
before step zero. Success creates one undo entry and advances the version once. Any
failed or thrown step restores the complete DOCX package, relationships, session
state, version, and undo/redo cursors; the receipt identifies the failing
`index`/`tool`/`action`/`error` and reports `rolledBack: true`.

`mode: best_effort` is the explicit partial-success mode. It runs every step in
order and evaluates a step preflight immediately before that step, returning a
`{ status, editsApplied, results, errors }`-compatible receipt (`status` is
`ok`/`partial`/`failed`). `mode: apply` is a deprecated compatibility alias for
`best_effort`; new clients should use the risk-signaling spelling.

Preview never executes against the live handle. `mode: preview` is an atomic-preview shorthand;
`previewPolicy: best_effort` opts into partial-success prediction. New clients may instead combine
`preview: true` with `mode: atomic` or `mode: best_effort`. The server captures the complete logical
OPC package (all parts, relationships, media, and opaque custom XML), mutable session configuration,
version and revision/transaction generators, and the original `GetDiff()` baseline into an isolated
shadow session with independent caches and empty undo/redo history. It then builds the same step
delegates and invokes the same `ExecuteBatch` path used by apply. Success, structured failure, thrown
exceptions, timeout/abandonment, and disposal therefore need no live rollback: live bytes, anchor
state, version, caches, settings, and both history cursors were never mutation targets.

Preview receipts use the same typed result as apply: `baseVersion`, predicted `resultVersion`, each
step's `created`/`removed`/`modified` anchors and markdown patch, revision/comment/annotation
`{ added, removed, modified }` deltas, warnings, and a `packageHash`. Delta membership is decided on
each entry's serialized wire projection, never on CLR object equality, so a pre-existing revision or
comment a batch never touched is reported in no bucket at all. `packageHash` is `null` — never an
empty string — when it could not be computed, so an unavailable hash cannot compare equal to another
unavailable hash. `previewHtml` may be `scoped` (with `previewAnchorId`) or `full`; rendering occurs
only from the final shadow package, and an optional rendering failure is a warning rather than
turning a committed/predicted mutation into an apparent failure. The render profile is owned once, by
`HtmlConversionOps.PreviewDocumentOptions()`/`PreviewBlockOptions()`, and every surface (typed core,
handle façade, WASM bridge, npm, stdio/Python, this server) consumes it — a preview shows tracked
changes, comments, annotations, notes and headers/footers, which is deliberately NOT the editor's
authoring render profile. The content hash is SHA-256 over sorted OPC entry names plus their
uncompressed payload bytes with fixed little-endian framing, excluding ZIP timestamps/compression but
not XML timestamps or generated OOXML ids.

Receipt enrichment is unconditional and is not free. Every batch — applied or previewed — inspects
revisions, comments and annotations twice (before and after, each forcing an anchor index) and
computes `packageHash`, which serializes a full package checkpoint and hashes it. A preview adds a
package clone and a second open `WordprocessingDocument` on top, roughly doubling peak memory for its
duration. On a large document this is the dominant cost of a small batch. There is currently no
opt-out; whether to gate it behind a setting is an open public-API decision.

Equivalence is exact for deterministic batches: replaying at the same base state produces the same
step outcomes, semantic deltas, and package hash. For create/comment/note/image operations that
generate anchors or OOXML ids, and operations that stamp the execution clock, equivalence means the
same success/failure outcomes and the same document structure, content, and relationship semantics
modulo those generated ids/timestamps. Such receipts carry warnings; clients must not require anchor
id or `packageHash` equality unless the operation supplies stable ids/timestamps or is otherwise
known deterministic.

**Guarded commit of a retained preview (issue #760).** A preview run with `retainPreview: true`
keeps its exact result package on the session and reports
`retention: { previewId, baseVersion, basePackageHash, expiresAt }`. A later
`docxodus_mutations` call with `commitPreviewId` (and no `steps`) makes that package the live
document as one undo step — the previewed anchor ids, comment/note ids, revision timestamps and
`packageHash` are exactly what the document then contains, and the returned receipt is the
previewed one with `preview: false` and the generated-value caveats removed. The commit refuses
with `preview_stale`, editing nothing, if the session's version, package content, tracked-changes
mode or revision author moved since the preview, and with `preview_not_found` once the preview
expired, was evicted (8 previews / 64 MiB / 15 minutes per session), was already committed, or
the session was reopened. `retainPreview` is preview-only and a commit takes no steps; both
misuses are argument errors. A commit may carry a `transactionId` like any applying batch.

Applying batches may carry a caller-chosen root `transactionId` (a non-blank string up to 256
Unicode scalar values). Its first terminal success, partial result, structured failure,
precondition failure, or safely-caught exception is recorded for the lifetime of that open session.
An identical retry returns the original serialized `MutationBatchResult` byte-for-byte before
evaluating current preconditions or running a step; it therefore preserves generated anchors,
timestamps, versions, outcome, semantic deltas, and `packageHash` from the original call. The
result has one additional top-level identity — not a parallel receipt model:

```json
{
  "transaction": {
    "schemaVersion": 1,
    "transactionId": "caller-operation-42",
    "requestFingerprint": "sha256:..."
  }
}
```

The request fingerprint excludes only root `sessionId` and `transactionId`; it sorts object keys,
normalizes JSON whitespace and equivalent string escapes, preserves array order, string spelling,
numeric token spelling, unknown properties, and every omitted/explicit distinction except the root
default `mode` (`mode` omitted is canonicalized as `"atomic"`). Deprecated `apply` remains distinct
from `best_effort`. Duplicate keys are rejected at any depth. Reusing an id for a different
fingerprint returns `transaction_conflict`. Transaction ids are for mutating batches only: direct
tools, step args, `mode: preview`, and `preview: true` reject them.
Replay after an ordinary undo or redo still returns the historical response: it never reapplies,
undoes, or redoes the mutation, changes the current document, or moves either history cursor. A
caller that wants an undone mutation present again must use ordinary `redo` while it remains
available. Saving preserves the in-session journal. Closing clears it, and reopening the document
starts a new transaction-identity namespace even when it opens the same saved file.

**Retention is bounded by count *and* bytes.** The per-session journal retains at most 128 full
responses *and* at most 32 MiB of retained response text (`DefaultFullRecordCapacity` /
`DefaultResponseByteBudget`), evicting oldest-first until both hold, then keeps 1,024 response-less
FIFO tombstones. A count alone is not a memory bound: a retained entry is the complete serialized
`MutationBatchResult`, which emits every step's `results` twice (`steps[].results` plus the
duplicate top-level `results`, `DocxSessionJson.cs`) alongside `patch.markdown` and the
revision/comment/annotation deltas. A one-step `insert_paragraph` batch on a blank document already
measures ~3.2 KB retained; scoped batches over real documents are far larger, so the worst case is
~32 MiB per open session. A single response exceeding the whole budget evicts itself rather than
raising the ceiling — the identity stays bound and answers `transaction_result_evicted`, which is a
safe answer, where an unbounded retained response would not be a bound at all. **Not bounded:**
the number of open sessions, and elapsed time — there is no TTL and no idle-session eviction, so
sessions that are never closed accumulate. A TTL / idle-session reaper is deliberately left as a
separate design question rather than smuggled in here.

An identical retry whose response has been evicted returns `transaction_result_evicted`, while its
tombstone still prevents conflicting reuse. An id whose reservation never recorded a terminal
response returns `transaction_incomplete`: the fingerprints match, so reporting a conflict would
state the opposite of the truth, and the caller's real situation is that the outcome is unknown.
The Dispatcher cannot strand a reservation — it completes or abandons every one — so this is
reachable through direct component use; an abandoned reservation becomes an outcome-unknown
tombstone, and uncompleted reservations are FIFO-bounded like completed ones.

Three lifecycle facts a client must design around:

- **A validation failure burns the id.** `mode: "sideways"` is a terminal structured response and is
  cached as such, so correcting the typo and resending under the same id yields
  `transaction_conflict`. Use a fresh id after any failure you intend to correct; reuse an id only
  to resend a byte-identical request.
- **HAZARD — tombstone expiry lets a stale retry silently re-apply.** Once ~128 further
  transactions plus 1,024 further tombstones have passed, the identity is genuinely forgotten and a
  late retry executes as a *fresh mutation* (`MCP449_DispatcherSerializesEvictedResultAndConflictAndReusesOnlyAfterTombstone`
  pins exactly this: version 2 → 4). Idempotency here is a bounded-window guarantee, not a
  permanent one.
- **The same journal serves every transport (issue #761).** `execute_batch` through the stdio
  host / `docx-scalpel` (`transaction_id=`) and `session.executeBatch(steps, mode,
  { transactionId, request })` through WASM/npm run the identical contract on the session's
  one journal — see `docx_mutation_api.md`, "Transaction ids". Ids are scoped to the transport
  that minted them because each transport's request language differs.

The batch itself and each step's `args` may carry `preconditions`, using the same
camel-case guard object as the core API (`expectedVersion`, `anchorId`,
`expectedContentHash`, exact text/range/kind/scope, and `expectedMatchCount`). A
failure is the standard structured `precondition_failed` result. Atomic mode
evaluates all step guards at the common batch-start boundary; best-effort mode
evaluates them sequentially. `expectedMatchCount` is the single exception in both
modes: only the replacement itself can count live matches, so that guard is carried
into the step and enforced at the step's own turn against the state the step sees.
A batched step's receipt is the ordinary `EditResult` envelope in full — a table
step keeps its `tableAnchors` mapping, so an agent can address the cells the same
batch just created. `docxodus_get_content` with `format: "version"` reads the current
monotonic document version; `format: "check_preconditions"` evaluates guards
without mutating. Preview evaluates these guards and predicts versions entirely on the shadow, so a
dry-run does not make an otherwise-current live plan stale.

Image `insert`/`replace`/`embed_linked`/`set_dimensions`/`set_metadata`/`set_floating_layout`/`remove`
actions are batchable; image `capabilities` and `list` are rejected as read-only steps.

### `docxodus_deliver` — verified delivery bundle (issue #465)

Builds one verified delivery bundle from a store-scoped baseline document and the current
session's saved state through the same `DeliveryBundleService` the .NET API and the
`docxodus-deliver` CLI use — request/policy shapes, artifact vocabulary, manifest, and
verification are documented in [`delivery_bundle.md`](delivery_bundle.md). `baselinePath`
resolves through the standard store resolver, so it cannot point outside the served directory.
The response returns canonical manifest bytes plus every available artifact as base64, bounded
to 64 MiB before base64 expansion. HTML/PDF/PageMap/render-report artifacts require the
process-owned export host configuration (`DOCXODUS_NODE_PATH`, `DOCXODUS_EXPORT_HOST_PATH`,
optionally `DOCXODUS_CHROMIUM_PATH`); tool arguments can never select an executable. Not
batchable: a bundle is evidence about a saved document, not a mutation.

A `changeReceipt` artifact is minted from the evidence the session captured as its edits
executed (issue #748; open the session with `captureDeliveryEvidence: true`). Every direct
mutating tool call is described to the recorder by the dispatcher — tool, action and arguments
— and every `docxodus_mutations` batch by its steps and, when it carried one, its
`transactionId` and request fingerprint, so a receipt entry and a replayed response name the
same transaction and an identical retry adds nothing. `undo`/`redo` are lineage events;
`docxodus_save` is not a transaction. The working document of such a delivery is the recorder's
current state, so the delivered bytes are the last recorded after-state by construction. The
receipt attests the session's own edits from the package it opened: `baselinePath` must be that
package (save elsewhere, or keep a copy, before delivering) and `baselineDocumentVersion` /
`finalDocumentVersion` must be the versions the captured history starts and ends at. Optional
`changeReceipt: { privacyProfile, failOnUnexpectedChanges }` sets the receipt policy. When the
receipt cannot be minted — capture off, retention exceeded (256 states / 512 MiB per session),
a mismatched baseline or version, a history the receipt contract rejects — the artifact is
reported unavailable and the response's `evidence` block (the recorder status) names the
reason; a `required` receipt then fails the bundle unless `returnIncompleteBundle` is set.

### `docxodus_verify_receipt` — portable receipt verification (issue #520)

Sessionless recipient-side check of a delivery change receipt: the receipt's canonical payload
digest, contract, and citation bindings are validated, and each artifact file supplied through
`artifactPaths` (`{artifactId: path}`, every path resolved in the document scope) is
independently re-hashed against the length and digest the receipt records. The receipt arrives
as exactly one of `receiptPath` (a JSON file in the scope) or `receiptJson` (inline). Routing is
through the shared `DeliveryOps.VerifyChangeReceiptJson` facade, so the verdict shape —
`isValid`, the envelope booleans, per-artifact statuses (`verified`/`missing`/
`digest_mismatch`/…), and findings — is identical across the WASM, npm, Python, and MCP
transports, and malformed input returns a structured invalid verdict rather than an error.

### `docxodus_table` — tables

`insert`, `insert_row`, `insert_column`, `delete_row`, `delete_column`, `replace_cell_content`,
the read actions `get_metadata`, `resolve_cell_anchor`, `resolve_cell_coordinate`, plus the
post-insert styling actions (issue #315 Stage A): `set_column_widths` (`widths`, one
positive twip value per column), `set_borders` (`spec`: `scope` `all`/`outside`/`inside`,
`style` — `none` removes the targeted edges — `size`, `color`), `set_shading`
(`fill` hex/`auto`, omit to clear; `shadingScope` `cell`/`row` — row is header-row banding), and
`set_repeat_header_row` (`repeat`, default true), `set_row_options` (`repeatHeader` — `repeat`
is accepted as a deprecated alias — `allowBreakAcrossPages`, `heightTwips`, `heightRule`),
`merge_cells`, and `unmerge_cells`. Every default named here is the session facade's
(`DocxSessionOps`), not the MCP dispatcher's, so the stdio host and the npm/Python clients apply the
same one (issue #960).

The input schema does not overload anchor fields: `insert` uses `anchorId` for the neighboring
block, metadata/coordinate reads use `tableAnchorId` (`tbl`), and every cell operation uses
`cellAnchorId` (`tc`). `insert` returns canonical `tc` anchors in `created`; `get_metadata`
enumerates the explicit `tbl`/`tr`/`col`/`tc` identities and coordinates. A legacy paragraph
inside a cell is still translated during the compatibility window, but new tool calls should use
only the canonical fields and identities. Shape mutations include a deterministic `tableAnchors`
retained/added/invalidated mapping in their result.

## Inline preview (MCP Apps / ChatGPT Apps)

The server implements the MCP Apps extension (`io.modelcontextprotocol/ui`, spec 2026-01-26 —
the joint Anthropic/OpenAI standard for interactive UI in chat hosts) so a compliant host
(Claude, ChatGPT, VS Code, Goose) renders the document inline next to tool results instead of
making the user imagine it from markdown. Implementation lives in `UiResources.cs`; everything
else routes through it.

**The moving parts:**

- **Capability**: `initialize` declares `capabilities.extensions["io.modelcontextprotocol/ui"]`
  (mimeType `text/html;profile=mcp-app`) plus `resources: {}`.
- **Template**: `resources/list`/`resources/read` serve `ui://docxodus/viewer.html` — a fully
  self-contained HTML widget (no external fetches, so it renders under the spec's **default** CSP:
  `script-src 'self' 'unsafe-inline'`, no network; `_meta.ui.csp` declares empty domain lists).
- **Tool linkage**: `docxodus_open` and `docxodus_preview` carry
  `_meta.ui.resourceUri = "ui://docxodus/viewer.html"` in `tools/list`, plus ChatGPT Apps SDK
  compatibility aliases (`openai/outputTemplate`, `openai/widgetAccessible: true`,
  `openai/toolInvocation/*`). OpenAI's docs designate `_meta.ui.resourceUri` as the standard field
  and the `openai/*` keys as optional aliases, so one stamping serves both hosts.
- **Data flow**: `docxodus_open` mirrors `{sessionId, path}` as `structuredContent`; the widget
  instance attached to it reads the session id and fetches its first render by calling
  `docxodus_preview` itself (widget-initiated `tools/call` — MCP Apps default tool visibility is
  `["model", "app"]`). `docxodus_preview` returns the markup only in `_meta["docxodus/html"]`,
  keeping the model's context clean.
- **The viewer** detects its host at runtime: `window.openai` present → ChatGPT bridge
  (`toolOutput`/`toolResponseMetadata`/`callTool`, `openai:set_globals` event); otherwise MCP Apps
  JSON-RPC over `postMessage` (`ui/initialize` handshake, `ui/notifications/tool-input`/
  `tool-result` notifications, `tools/call` requests). Received document HTML is parsed with
  `DOMParser`; the converter's `<style>` blocks move into the widget head (safe — the converter
  prefixes classes `docx-`) and the body is injected. A Refresh button re-invokes
  `docxodus_preview`, which is how an agent-driven edit becomes visible mid-conversation.

**Transports**: stdio works as always (Claude Desktop/Code config unchanged). `--http PORT`
starts the minimal streamable-HTTP binding for hosts that require a hosted server (ChatGPT Apps
developer mode behind a tunnel). It is a development convenience, not a production deployment
story — no TLS, no auth, no SSE.

**Verification**: `smoke/apps_probe.py --server bin/Debug/net10.0/docxodus-mcp.dll --docx <file>`
covers both transports (capability/resource/meta shapes, open→preview→block-preview flow, the
no-markup-in-content invariant). The widget itself was validated in Chromium against a
spec-faithful fake host (handshake → notifications → widget `tools/call` → style-applied render →
Refresh); the harness pattern is documented in the PR that introduced this feature.

**Deliberate v1 limits**: one widget template for both whole-document and single-block renders;
no push — the widget refreshes by polling `docxodus_preview` on demand rather than the server
emitting `notifications/resources/updated`; `structuredContent` is stamped only on the two
widget-bearing tools (a host that wants live-updating previews after every `docxodus_edit` should
have the widget re-call `docxodus_preview` after the model announces an edit, or we add
`_meta.ui.resourceUri` to more tools later).

## Known gaps

Capabilities a full-featured document-editing agent surface might have, that Docxodus's engine
doesn't yet support — called out explicitly rather than faked, per this server's design goal of
never claiming a capability it doesn't have:

- **Unsafe revision topology fails closed — including for `accept_all`/`reject_all`.** The live
  registry resolves the supported content, property, table-cell, content-control, and numbering
  families. A recognized family with no safe resolver, or malformed/ambiguous native topology,
  remains visible with a diagnostic and blocks both selective and bulk resolution until the
  source document is repaired (a `w:id` shared by two live revisions blocks only selective
  resolution, as does a move name whose carriers carry different author/date stamps; any other
  revision-metadata defect — missing author, invalid date — blocks nothing: issue #1385) — `docxodus_track_changes` `repairs`/`repair` perform the
  bounded, explicit repairs the registry can prove (fresh ids for missing, non-numeric or
  duplicated `w:id`; reattaching a marker to its unique owner; restoring or, with caller-supplied
  authorship, wrapping orphan deleted text), see `docx_mutation_api.md`. This is a capability
  change: before #455, `accept_all`/
  `reject_all` were a whole-document `RevisionProcessor` transform that always succeeded, and
  there is deliberately no `force` mode. The refusing shapes are a missing or non-numeric
  `w:id`, one `w:id` shared by two live groups in one part, `w:customXmlMoveFromRange*`/
  `w:customXmlMoveToRange*` ranges, a mark under `m:ctrlPr` holding more than the control
  character's properties and its later deletion, `w:del` on a run's
  `w:rPr` or a paragraph's `w:numPr`, a `w:sdt` envelope whose range topology is not Word's
  two-pair shape, an unattached `w:numberingChange`, and malformed cell markers — full table in
  `docx_mutation_api.md`.
- **Generated-id previews are semantically, not necessarily byte-for-byte, replay-equivalent.**
  Create/comment/note/image paths can allocate fresh anchors or OOXML ids, and tracked revisions
  can stamp the execution clock. Preview and apply still take the identical dispatch path and
  predict the same structure/content/relationship effects, but a later apply may return different
  generated anchor ids and a different `packageHash`. The receipt warns whenever a successful step
  reports created anchors or another known execution-generated field. Deterministic mutation-only
  batches retain exact receipt/hash equivalence, and a preview retained with `retainPreview` and
  applied through `commitPreviewId` is exact for every batch, because the previewed bytes are
  restored rather than re-executed.

## Testing

`Docxodus.Tests/McpServerDispatcherTests.cs` exercises `Dispatcher.Call` directly (no stdio
transport in the loop — `Program.cs` is a thin JSON-RPC wrapper around it) against a blank
document from `DocxSession.CreateBlankDocxBytes()`, covering the full lifecycle, every grouped
tool's primary actions, the tracked-changes accept/reject round trip, and the mutations
batch/preview paths. Each test class instance is given its own scope root, so the dispatcher runs
against a realistically-confined store rather than an unbounded filesystem.
`tools/mcp-server` also has an `InternalsVisibleTo` grant to `Docxodus.Tests` (mirroring
`Docxodus.csproj`'s existing grants to `docxodus-pyhost` and `DocxodusWasm`) so the test project
can call the dispatcher's internals directly.

The storage layer's isolation rules are covered as their own group (`MCP120`–`MCP131`): relative
and in-scope-absolute locations resolve, out-of-scope absolutes and `..` traversal are rejected, a
sibling directory sharing a name prefix is not treated as inside, a **symlink escaping the root is
rejected**, read/write round-trips (creating intermediate directories), `docxodus_open` and
`docxodus_save` both refuse out-of-scope locations, two scopes under one root cannot reach each
other, and unsafe `DOCXODUS_STORAGE_SCOPE` values and unknown backends are rejected at
construction. The symlink case is worth keeping: it failed against the first implementation, which
resolved only the leaf component and so missed a link in the middle of the path.
