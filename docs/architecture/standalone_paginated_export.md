# Standalone paginated HTML and PDF export

Status: accepted design for epic #434 and issue #437, and the export dependency consumed by epic
#436 / issue #465.

This record fixes the initial public and wire contracts before #438--#444 land. Closed enums,
digest inputs, canonical byte encodings, required report fields, and default resource ceilings are
schema-v1 compatibility boundaries. A follow-on may populate an optional field already reserved by
v1, but a new property—even an optional one—or any changed boundary requires a versioned contract
and cross-language migration rather than a silent reinterpretation.

## Decision

Docxodus will keep pagination and artifact materialization in the browser/WASM package and add the
Node-only `@docxodus/export` companion package. The companion drives that same browser code in
Chromium; it does not implement a second converter, paginator, or print layout. Keeping it in a
separate package prevents Node-only browser/runtime dependencies from entering the existing
browser/WASM installation or its root export graph.

The public layers are:

| Layer | Responsibility | Must not do |
|---|---|---|
| `docxodus` | DOCX conversion, review/comment projection, pagination, PageMap, finalized offline HTML, structured render report | Import Node modules or launch a browser |
| `@docxodus/export` | Isolated Chromium lifecycle, local package-resource serving, readiness, PDF parsing/verification, temporary-file policy, Node byte/path APIs | Import the editor barrel or reimplement conversion/pagination |
| `docxodus` CLI | Parse paths and policy flags, call `@docxodus/export`, write a new output, format errors | Invent defaults that differ from the Node API |
| `DeliveryBundleService` | Request/source/revision policy, verification, relationships, atomic delivery publication | Discover Chromium or treat evaluation renderers as production |

The browser result is therefore the authoritative layout result. A batch render session returns
HTML, PDF, PageMap, and render report from one finalized page tree, with the same source digest,
document version, review/comment profiles, page count, and renderer fingerprint. The #465 adapter
uses that explicit batch contract and projects its immutable results into the delivery artifact
records. It must not emulate a render session with a hidden mutable cache across unrelated
single-artifact calls.

## Browser API

Issue #438 adds this browser/WASM surface:

```ts
type Sha256Hex = string; // exactly 64 lower-case hexadecimal SHA-256 digits
type ReviewProfile = "final" | "original" | "markup";
type MarkupPresentation = "docxodus" | "word";
type CommentProfile = "hidden" | "inline" | "endnotes" | "margin";

interface ExportOptions {
  documentVersion?: number;
  expectedSourceDigest?: Sha256Hex;
  reviewProfile: ReviewProfile;
  reviewProfileAlreadyApplied?: boolean;
  markupPresentation?: MarkupPresentation; // markup only; default "docxodus"
  markupVisibility?: { formatting?: boolean; insertionsAndDeletions?: boolean; comments?: boolean };
  commentProfile: CommentProfile;
  commentColumnPlacement?: "margin" | "balloons"; // default "margin"
  balloonOverflow?: "truncate" | "appendix"; // balloons only; default "truncate"
  markupMode?: "mixed" | "inline"; // balloons only; Word's balloon setting; default "mixed"
  title?: string;
  additionalCss?: string; // appended before pagination; default empty
  unsupportedContent?: "warn" | "strict";
  strictFonts?: boolean;
  timeoutMs?: number;
  limits?: Partial<ExportResourceLimits>;
  signal?: AbortSignal;
}

interface PaginatedHtmlOptions extends ExportOptions {
  /** Trusted browser runtime assets only; never a document-resource base URL. */
  wasmBasePath?: string;
  /** Browser-only resolver from #442; Node callers use fontDirectories instead. */
  fontResolver?: FontResolver;
}

interface PaginatedRenderMetadata {
  pageCount: number;
  pageMap: PageMap;
  renderReport: CompleteRenderReport;
  warnings: readonly RenderWarning[];
  rendererFingerprint: Sha256Hex;
}

interface PaginatedHtmlResult extends PaginatedRenderMetadata {
  html: string;
}

convertDocxToPaginatedHtml(
  document: File | Uint8Array,
  options: PaginatedHtmlOptions,
): Promise<PaginatedHtmlResult>;
```

`reviewProfile` and `commentProfile` are required. Node APIs use `ExportOptions`, not the
browser-only fields on `PaginatedHtmlOptions`. `wasmBasePath` may relocate only the closed,
hash-verified runtime graph, and a Node adapter rejects it and `fontResolver` instead of accepting
an alternate asset or callback boundary by accident.

The operation obtains the authoritative raw source-package digest from #493 preflight. The public
digest string is the lower-case `value` of a #493 `VerificationDigest` whose `algorithm` is exactly
`SHA-256`; any other algorithm, malformed value, or unexpected manifest discriminator fails
preflight. `documentVersion` is optional provenance; standalone
conversion uses 0 for its immutable input snapshot when omitted, while session/delivery callers
supply their exact version. A supplied value must be a non-negative JavaScript safe integer. The
returned PageMap is the existing portable v1 contract, measured from the final page tree and bound
to the source digest by the render report. A #465 request whose .NET `long` version is outside that
range returns typed `document_version_unrepresentable` artifact unavailability before a host frame
is built rather than rounding it. The JavaScript API uses the same error code for an unsafe numeric
value. `expectedSourceDigest`, when supplied, must equal #493's recomputed raw-package byte digest
using constant-time digest comparison where the host provides it. The default
unsupported-content policy is `warn`, which means a visible placeholder plus a structured warning;
`strict` fails instead. `title` defaults to the empty string for every API and CLI path; callers do
not get a filename-derived or locale-derived title. The resolved title enters the canonical
layout/materialization options even though it does not affect page geometry, because it changes the
exact standalone HTML bytes. `strictFonts` defaults to false and `timeoutMs` to 120,000. Resource
limits use the shared defaults below and may only be lowered.

Under `warn`, malformed unreferenced XML parts, package-level custom properties, and missing
package preview thumbnails retain their manifest warnings but do not prevent rendering: none
is read by the renderer. Content-type declarations and relationship files remain required.
This requires every relationship to the affected part to identify that same optional metadata;
a shared style or image target still fails. `strict` rejects these package defects. The package
manifest remains invalid, all resource ceilings still apply, and export never repairs or rewrites
the caller's source bytes to remove a finding. Cached document-property field text is rendered
as supplied in the document body.

`reviewProfileAlreadyApplied` defaults to false. It may be true only for `final` or `original` when
the caller deliberately supplies the exact policy-derived bytes. Preflight then proves that no
native tracked revision remains, records the flag in the report, and does not populate
`derivedProfileSource`; it never tries to infer whether those bytes represent an accepted or
rejected history. The #465 adapter supplies the separately verified source-selection proof. The
flag is invalid with `markup`, and the standalone CLI does not expose it as a casual conversion
switch.

When this operation derives `final` or `original` bytes, it reruns #493 manifest preflight against
that derived package with the same effective lower limits before conversion. The report binds both
source identities. Passing the caller source once and trusting an internally rewritten ZIP without
the same safety, digest, and manifest checks is not an accepted implementation.

On success, the duplicate convenience fields are exact invariants:
`pageCount === pageMap.pages.length === renderReport.pages.length`, `rendererFingerprint` equals
both the PageMap token and `renderReport.environment.rendererFingerprint`, and `warnings` is the
same ordered value as `renderReport.warnings`. Requested HTML/PDF members and every digest binding
must agree with the exact returned bytes. Implementations return caller-owned snapshots; later
mutation of a result cannot change adapter state or a previously computed report digest.

The browser API lays out in an attached, offscreen, same-origin iframe with real layout and a usable
`defaultView`; an unattached `createHTMLDocument()` is not a render surface. Before converted source
HTML is attached, the iframe is bootstrapped with a deny-script/connect/object/form/navigation
policy and a sandbox that retains same-origin DOM access but omits script execution. Active
elements, event handlers, refresh directives, unsafe URL schemes, and automatic document-resource
URLs are removed while parsing in a detached tree and before attachment. It remains laid out using a
fixed offscreen viewport (not `display: none`) and is destroyed after verification/serialization.
The Node adapter supplies the equivalent fresh Playwright page and request-denial policy.
Pagination must use the staging element's `ownerDocument` and its `defaultView` for element
creation, ranges, tree walking, computed style, animation frames, and observers. Replacing only
`document.createElement` would leave a cross-document layout bug. This is a supported isolation
boundary, not a hidden copy of the pagination algorithm. The API treats caller inputs as immutable.
It validates `Uint8Array.byteLength` or `File.size` against the compressed-input ceiling before
allocating a copy, then synchronously snapshots a `Uint8Array` or reads a `File` into one new owned
buffer and rechecks the resulting length before its cancellable worker transfer. The transferred
buffer may detach; the caller's object must not. Options, nested arrays/objects, destinations, and
runtime policy are likewise snapshotted before the first `await`; only the caller-owned
`AbortSignal`, injected `Browser`, and browser `FontResolver` remain live capabilities.

## Standalone HTML contract

The result is a complete `<!doctype html>` document containing the finalized page boxes, not the
staging tree. It has these invariants:

- the measurement staging tree, registries, scripts, transient readiness markers, selection, and
  viewer controls are absent; synthetic page numbers, `will-change`, containment hints, and other
  measurement-only inline styles are removed;
- document CSS is inline, supported package images are data URLs, and no CSS import, stylesheet,
  script, image, media, or font URL can initiate a network request;
- safe `https`, `http`, `mailto`, `tel`, and internal-fragment hyperlinks may remain as
  user-activated links and are recorded in the report; render isolation blocks navigation while
  materializing, but the final document does not falsely disable a supported user link;
- page boxes keep their named `@page` assignment, physical point dimensions, section index, and
  canonical source-fragment metadata;
- screen-only scale, gaps, shadows, background, and host margins are separated from print rules;
  print always uses scale 1, zero browser margins, backgrounds enabled, and one physical page per
  page box;
- visible text remains ordinary DOM text, so it is selectable and searchable; and
- reopening offline must reproduce the same logical page count and section/page geometry without
  rerunning WASM or pagination.

Standalone margin-profile export uses `PaginationOptions.commentOverflow: "appendix"` (#1490).
A column that fits stays beside its original page. When a column exceeds its page band, its complete
threads move to appended pages and the margin keeps a link to them. Repeated threads are appended
once, including comments selected by body, running-story and note markers. HTML and PDF share this
same complete page tree; a static PDF never relies on a scroll position to reveal a comment.

The appendix uses the last page's paper geometry and a separate presentation section without
running stories. Its existing rendered comment headers and paragraphs pass through ordinary
paragraph pagination, retaining paragraph and ancestor-thread source identities on continuations.
Appendix pages count toward export limits and NUMPAGES. Return links activate only after final
clones exist. A final margin-overflow check rejects a remaining clipped column. The read-only
viewer's outside panels retain scrolling, and balloon overflow keeps its independent policy.

The finalization order is normative: paginate pristine converted content; clone/materialize the
fixed page tree; remove staging, containment, viewer, selection, and other transient state; attach
the sanitized tree with final standalone styles; wait for final-tree stability; measure PageMap
from that sanitized tree; serialize; then reopen the bytes offline in a second isolated context and
verify page count and geometry. Cleanup never runs after PageMap measurement. If cleanup or final
styles change the page-tree signature, the bounded retry starts again from pristine converted
content; the exporter never returns geometry measured from a different DOM than it serializes.

The serialized document carries its own restrictive CSP, but its policy is distinct from the
temporary render sandbox: it prevents scripts, forms, objects, frames, automatic connections, and
automatic media/style loads while retaining the safe user-activated links above. Serialization
audits every URL-bearing HTML/SVG element, attribute, `srcset`, CSS token, nested supported SVG, and
data-URL media type. An unresolved or unsafe automatic resource is
a typed warning or error according to policy; it is never silently retained as an online
dependency. Fixed page boxes preserve page count and physical geometry across hosts; exact visual
and text-flow reproduction additionally requires the same fingerprinted font environment or
license-permitted embedded webfonts. Schema v1 does not claim that arbitrary system fonts are
portable. Fonts embedded in the DOCX itself travel with the document: the Node adapter
de-obfuscates them and offers them to the font resolver (see "Fonts embedded in the document"
below), so they are portable whenever their own embedding bits permit the requested output.

The offline reopen waits for the same final resource barrier, re-inventories every page and source
fragment, and compares the canonical PageMap (allowing only the documented point tolerance), not
merely the number and outer size of page boxes. PDF printing consumes that exact serialized HTML
snapshot in a second isolated context. No output-specific DOM mutation may occur after PageMap or
HTML digesting, so an HTML/PDF batch cannot claim common provenance for merely similar trees.

## Node API, batch session, and browser runtime

Issue #439 adds the Node-only surface:

```ts
interface FontLicenseAttestation {
  schemaVersion: 1;
  usage: "standalone-document-font-embedding";
  fileSha256: Sha256Hex;
  embeddingPermitted: true;
  permittedOutputs: readonly ("html" | "pdf")[];
  subsettingPermitted: boolean;
  basis: string;
  attester?: string;
}

interface RenderEnvironmentAttestation {
  schemaVersion: 1;
  usage: "docxodus-render-environment";
  chromiumProduct: string;
  chromiumBuild: string;
  executableSha256?: Sha256Hex;
  launchFlags: readonly string[];
  hostFonts: ReadonlyArray<{
    family: string;
    postscriptName: string;
    style: "normal" | "italic" | "oblique";
    weight: number;
    stretch: number;
    fileSha256: Sha256Hex;
    version: string;
  }>;
  basis: string;
}

interface NodeExportRuntime {
  browser?: Browser;                 // caller-owned; never closed by Docxodus
  browserExecutablePath?: string;    // Docxodus launches and owns this browser
  fontDirectories?: readonly string[];
  fontLicenseAttestations?: readonly FontLicenseAttestation[];
  environmentAttestation?: RenderEnvironmentAttestation;
}

type NodeExportOptions = ExportOptions & NodeExportRuntime;

interface PdfExportResult extends PaginatedRenderMetadata {
  pdf: Uint8Array;
}

convertDocxToPdf(
  document: Uint8Array,
  options: NodeExportOptions,
): Promise<PdfExportResult>;

convertDocxToStandaloneHtml(
  document: Uint8Array,
  options: NodeExportOptions,
): Promise<PaginatedHtmlResult>;

interface RenderBatchResult extends PaginatedRenderMetadata {
  html?: string;
  pdf?: Uint8Array;
}

renderDocxArtifacts(
  document: Uint8Array,
  options: NodeExportOptions & {
    outputs: readonly ("html" | "pdf")[];
  },
): Promise<RenderBatchResult>;

interface RenderFileDestinations {
  htmlPath?: string;
  pdfPath?: string;
  pageMapPath?: string;
  reportPath?: string;
}

interface RenderFileResult extends PaginatedRenderMetadata {
  written: RenderFileDestinations;
}

renderDocxFile(
  inputPath: string,
  destinations: RenderFileDestinations,
  options: NodeExportOptions,
): Promise<RenderFileResult>;
```

The Node `convertDocxToStandaloneHtml` and `convertDocxToPdf` functions are convenience projections
over `renderDocxArtifacts`; the browser `convertDocxToPaginatedHtml` remains the shared materializer
they drive. `outputs` controls only the optional HTML/PDF payload properties. PageMap and report are
always returned as verification metadata; the caller decides whether to persist them. `outputs`
contains no duplicates. An empty array is an intentional metadata-only render for PageMap/report
consumers; convenience calls require their one payload, and the result contains every requested
payload and no unrequested payload. The batch function is the integration surface for #465: one
invocation owns one authoritative finalized page tree and serialized snapshot. It may use separate
fresh contexts to reopen that immutable snapshot offline and print/verify PDF; those contexts never
repaginate or mutate the snapshot and do not create independent provenance. `renderDocxFile` infers
its byte outputs from the
destinations, requires at least one destination, and uses the same batch before creating each
requested file with an atomic no-replace commit. Separate destination files are not an all-or-none
transaction; callers requiring that property publish a fresh containing directory, as
`DeliveryBundleService` already does.

Every Node byte API rejects an over-limit `byteLength` before allocating, then synchronously copies
its `Uint8Array` at function entry, before package preflight,
browser selection, or any `await`, and uses only that owned snapshot for digesting, transport, and
rendering. `renderDocxFile` reads at most the effective compressed-input limit plus one sentinel byte
through a single opened regular-file handle; it never calls an unbounded whole-file read after a
size check. It compares handle and path identity before and after the read and rejects a source that
changes. Later caller-buffer, option, working-directory, or path changes therefore cannot split
source identity from rendered bytes.

Before the session starts, #493 preflight recomputes the source `rawPackageBytesDigest`. A caller
may provide an expected digest; mismatch is `source_digest_mismatch`, not a warning. The delivery adapter
groups requested render kinds by source digest, safe document version, review/comment profiles,
canonical layout-options digest, and runtime policy, invokes one batch per distinct key, and
projects the results. It renders the exact final, policy-baseline, or proven review bytes selected
by `DeliveryBundleService`; it never regenerates a supposedly equivalent profile source.

`RenderReport.bindings.artifactRequestIds` is an integration binding, not an input to layout. It is
an empty array for ordinary browser/Node calls. The framed delivery host supplies the sorted,
unique, bounded IDs for every delivery artifact projected from a cohort before canonical report
serialization. Adapters do not patch an already serialized report, and the IDs do not enter the
renderer fingerprint.

The #465 delivery PR (first drafted as #499, since closed) must replace that draft single-item
delivery seam with an explicit batch seam:

```csharp
public sealed record DeliveryRenderBatchContext(
    DeliveryReviewProfile ReviewProfile,
    DeliveryCommentProfile CommentProfile,
    VerificationDigest LayoutOptionsDigest,
    VerificationDigest RuntimePolicyDigest);

public sealed record DeliveryRenderBatch(
    string BatchId,
    DeliveryRenderBatchContext Context,
    IReadOnlyList<DeliveryRenderRequest> Requests);

public interface IDeliveryArtifactRenderer
{
    DeliveryRendererCapabilities Capabilities { get; }

    DeliveryRenderBatchContext DescribeBatch(
        DeliveryReviewProfile reviewProfile,
        DeliveryCommentProfile commentProfile);

    ValueTask<IReadOnlyDictionary<string, DeliveryRenderResult>> RenderBatchesAsync(
        IReadOnlyList<DeliveryRenderBatch> batches,
        CancellationToken cancellationToken = default);
}
```

`DeliveryBundleService` validates every plan first, groups render requests by exact source digest,
document version, review/comment profiles, layout-options digest, and configured runtime policy,
then invokes `RenderBatchesAsync` exactly once for the build with all groups in stable order. At
build start it calls the renderer's pure
`DescribeBatch` once for every requested review/comment pair. The returned group-specific layout
digest includes those profiles and every pagination option; the runtime-policy digest covers the
fixed browser/resource/font policy. Repeating `DescribeBatch` for the same pair on one renderer
must be identical. Both digests are algorithm-labelled SHA-256 values over versioned canonical
materials; `RuntimePolicyDigest` describes configured policy, while the post-render fingerprint
describes the actual resolved environment. The service uses the complete context in the group key and passes it unchanged;
the renderer rejects mismatched profiles or digests. Those digests also bind the report, so grouping
cannot depend on hidden mutable adapter state. The dictionary must contain exactly one result for
every requested artifact id and no extras. A genuine one-artifact render is a one-item batch; there
is no `RenderAsync` compatibility loop for a multi-artifact group. The production adapter implements
this contract directly, while test/evaluation renderers are updated to return one-item or
deterministic fixture batches. No adapter may claim shared PageMap/report provenance for results
produced by separate render sessions.

This bundle-level call is what lets the production adapter start one framed host without keeping a
hidden process/cache across independent renderer calls. Each `DeliveryRenderBatch` still maps to
one fresh primary render context and one page tree; bounded offline-reopen and PDF-print contexts
may consume only that batch's immutable serialized snapshot. A genuine one-artifact build is one one-item batch;
there is no `RenderAsync` or multi-item compatibility loop. Empty builds do not invoke the
renderer. The result dictionary contains exactly the union of request artifact IDs across all
batches and no extras.

`@docxodus/export` pins matching exact versions of `playwright-core` and
`@playwright/browser-chromium`. The companion package's normal installation supplies the tested
Chromium; the browser/WASM `docxodus` package does not. Environments that deliberately skip the
browser download must inject or name an executable. Runtime selection is deterministic and
ordered:

1. use the caller-owned injected Chromium browser;
2. launch the explicit `browserExecutablePath`;
3. launch the exact Chromium revision installed by `@playwright/browser-chromium`;
4. fail with `browser_launch_failure` and installation guidance.

The companion never downloads at conversion time. Reproducible/offline deployments install the
lockfile-pinned package and browser artifact during image construction (or from an internal npm
mirror), retain that browser directory with the application, and verify its product/build before
accepting work.

The companion also has an exact-version peer dependency on `docxodus`; the asset manifest package
version and every asset digest must match before Chromium starts. A semver-compatible but different
core/WASM build is not accepted as equivalent. Schema v1 requires Node.js 22.13 or newer; the
published `engines` field and CI matrix are authoritative for later supported Node versions.

There is no PATH-wide browser guessing. `DOCXODUS_CHROMIUM_PATH` is a CLI convenience that maps to
the same explicit API field. The release fidelity contract is the Chromium revision paired with
the pinned `playwright-core`; injected or explicit alternatives remain usable and fingerprinted,
but a differing runtime is outside the committed visual ratchet until separately baselined.

A Playwright `Browser` object does not expose the executable identity, original launch flags, or
host font state. An injected browser is therefore always `browserObserved` when no environment
attestation is supplied, and `callerAttested` when the attestation supplies those otherwise
unobservable facts; it is never `nodeVerified`. Docxodus may report directly observable browser
facts alongside either level, but does not fill missing fingerprint fields with guesses. A browser
launched by Docxodus can be `nodeVerified` only when Node verifies its executable/build and launch
configuration and every layout-relevant font comes from a verified explicit file. Use of an
unattested system font lowers the environment result to `browserObserved` and fails strict mode.

`browser` and `browserExecutablePath` are mutually exclusive. An explicit executable is snapshotted
as a stable, bounded, ordinary executable file and hashed before launch; symlinks, devices,
identity changes, relative executable paths, and security-weakening launch configurations fail.
The owned supported runtime does not opt out of Chromium's process sandbox. A host that denies that
sandbox — the AppArmor restriction on unprivileged user namespaces that Ubuntu 23.10 and later apply
by default, most commonly — is therefore a launch failure the runtime cannot resolve on the
operator's behalf, and `browser_launch_failure` names it as one: the message and remediation say the
host policy has to change rather than sending the operator to inspect the executable and its shared
libraries. An injected browser is caller-trusted and receives a fresh context, but it remains
outside the process-sandbox and background-network guarantee because those launch facts are not
observable.

Schema-v1 fidelity support is maintained on the pinned Linux x64 release image, matching the
existing visual ratchet environment. Windows x64, Linux arm64, and macOS x64/arm64 may use an explicit or injected
Chromium and are fully fingerprinted, but are `experimental` until each has a release CI job plus a
reviewed fidelity baseline. An unavailable or unproven required Chromium capability returns
`unsupported_runtime`; documentation never converts "Playwright can launch there" into a fidelity
claim.

Node reports include `fontObservation` and a canonical `fontObservationDigest` (#1525).
The observation reads Chromium’s platform-font usage for each final non-whitespace text node,
including SVG text, from the immutable offline snapshot. It records family and PostScript names,
custom-font status and glyph counts, together with the text digest, source/page identifiers and
original font request when those identities survive layout. Generated text without an original
request remains unattributed, including PAGE or STYLEREF replacements whose cached-result
run was removed. No raw text, host paths or font bytes enter this evidence.

The observation uses print media when PDF is requested, including HTML/PDF batches, and screen
media for HTML-only export. It describes that snapshot and medium; it cannot attest how HTML
will render on a future host. Browser-only exports explicitly report `browser_api_unavailable`;
a recognized unsupported Chromium protocol reports `protocol_unavailable`. Observation work shares
the export deadline and `renderDiagnostics` budget. When that observation budget is exhausted,
the export continues with `diagnostic_limit`, discards incomplete observations, and adds one
`font_observation_limit` warning. This fixed-size Node summary is outside the collection budget:
an otherwise full report has at most one additional diagnostic. Existing font resolution and
strict-font checks are unchanged. Cancellation, deadlines and other resource limits remain errors.

These are shaping observations, not visible-ink proof: Chromium can report fonts for clipped or
transparent text, and glyph counts do not map one-to-one to Unicode characters. CSS pseudo-element
text is outside the text-node scope. `fileIdentity: "unavailable"` is explicit because platform names
cannot attest a font file. Resolver records, `fontIdentity.resolutionDigest`, missing-font warnings
and `strictFonts` retain their existing meanings. The separate observation digest enters the Node
renderer fingerprint before PageMap/report rebinding; inspection never mutates the finalized DOM.

Each conversion gets a fresh primary BrowserContext, and every auxiliary verification/print context
is fresh and batch-scoped. `docxodus/export-browser` is a public, UI-free
subpath containing the materializer entry point. `docxodus/export-assets.json` is a versioned public
asset manifest that names and hashes the worker, pagination bundle, materializer module, and WASM
base files. The materializer and worker are self-contained browser bundles apart from manifest
entries; the manifest is a closed graph containing every emitted runtime asset and transitive
dynamic import/fetch with its media type and digest. A build fails if bundle analysis finds a
runtime dependency outside that graph, and a render fails if it requests one. `@docxodus/export`
resolves only those public exports; it never discovers private `dist` paths or imports the root
barrel, whose eager editor exports are not Node-compatible. The adapter serves those
manifest-verified assets from an allowlisted synthetic local origin. All
other HTTP(S), WebSocket, service-worker, download, popup, and navigation requests are denied. It creates an owner-marked
private temporary directory when filesystem staging is necessary and removes only that directory
after success or failure. Browser processes supplied by callers are never closed.

The Node host reads and hashes the whole runtime asset graph (about 26 MB) once per process and
serves only those verified bytes. The bootstrap module it generates attests the SHA-256 of the exact
`export-assets.json` it verified, through `attestHostVerifiedRuntimeAssets`. When the manifest the
page fetches has that digest, the page does not fetch and hash every runtime asset again. It still
checks the manifest and its own materializer bundle, and each document still gets a fresh context and
worker. Before this change (issue #852), the repeated hashing was about half a second of a one-page
export. A page with no attestation, which covers every browser-only deployment, verifies each asset
exactly as before.

The preferred Node origin is a Playwright-routed, unresolvable HTTPS origin with no listening
socket. Routes, WebSocket denial, service-worker blocking, permission denial, popup/download
handlers, and the exact asset/input allowlist are installed before the first page request. Allowed
requests are GET-only, query-free, digest/length/media-type checked, and bounded; the one input URL
is single-use. The report inventories every denied document request. This proves context-level
document isolation. The owned release runtime additionally strips proxy/update/crash-report
network configuration and uses the pinned offline launch policy; deployments needing a proof that
the Chromium process opened no socket enforce it with an OS network namespace or equivalent. An
injected or arbitrary explicit browser cannot claim that stronger process-level property.

Every fresh context, worker, route, and owned browser is closed on success, failure, cancellation,
or timeout; only the caller-owned `Browser` survives. Owned temporary roots are created with private
permissions and a random marker plus stable filesystem identity. Cleanup recursively removes a root
only while that identity and marker still match; an ambiguously replaced or modified root is
preserved and reported rather than risking deletion of foreign data. API byte/count limits are not
an operating-system sandbox: production deployments also bound Chromium/Node memory, CPU,
processes, file descriptors, and temporary storage with cgroups, job objects, containers, or their
platform equivalent.

The companion also exposes a framed-stdio `docxodus-export-host` for non-Node consumers. The .NET
delivery adapter starts one host for a bundle build and sends one logical request containing all
distinct render batches. Protocol v1 is a bounded sequence, not one enormous base64 JSON value: a
strict JSON control frame declares a digest/length-keyed table of unique source blobs and the stable
batch plan, followed by exact-length raw blob frames. The response uses the same scheme for
HTML/PDF/PageMap/report blobs and indexes results by batch id and artifact id. Every blob descriptor
binds its SHA-256, media type, byte length, and unique id; the receiver verifies each before use.
The host rejects blob bytes inside JSON, duplicate sources/ids/properties, missing/extra/out-of-order
frames or results, trailing bytes, and declared lengths beyond the aggregate budget before
allocation. One source used by several profile cohorts crosses the pipe once.

The host tears down at the build boundary. Each batch still owns a fresh primary context, but the
adapter never starts one Node process per key or artifact. Any batch failure makes the logical call
an error: verified partial blobs may be named only in the failed diagnostic envelope and are never
returned as nominal delivery artifacts. The protocol bounds batch/artifact/frame counts, unique
decoded input and aggregate decoded output, JSON depth/collections/strings, every raw frame, and
stderr; stdout is reserved exclusively for protocol frames. Export error code, phase, fixed `error` severity, pending resources,
part/anchor/resource, remediation, and safe detail cross this frame unchanged. The #465 delivery PR extends the #499-draft renderer diagnostic model to
retain those fields through .NET, CLI, MCP, validation evidence, and failure reports.

Paragraph borders with an explicit size are laid out and painted at their declared physical width
(`npm/src/paragraph-borders.ts`, issue #1116). The converter records the width of each explicitly
sized single or dashed side as `--docx-border-{side}-width` on the border wrapper
(`data-docx-exact-border`), because CSS floors border widths to whole CSS pixels. Before pagination
the export swaps those CSS borders for padding of the declared width, keeping the text edge in
place; after the page tree is final it draws the sides as SVG rectangles or dashed lines (keeping the
dash rhythm of the one-pixel CSS border) from each page box's origin, which the printer does not snap.
Those shapes sit over the page rather than inside the paragraph's ancestors, so they do not inherit
the clips the paragraph is drawn under. Each side is therefore trimmed to the vertical span of the
exact-height row cells around the paragraph (`exactRowClipSpan` in `exact-row-text.ts`), and a side
wholly outside it is not drawn: a border of content an exact row hides is hidden with it (issue
#1171). Only the row's height clips: Word draws left and right borders in the cell margin, beside
the text, so the cell's horizontal overflow clip does not trim them. A paragraph no exact row cuts
is painted exactly as before.

### Paragraphs outside authored fixed text boxes

A paragraph that the source text box already hides completely has no painted PageMap fragment.
The converter identifies positive fixed DrawingML boxes with explicit `a:noAutofit`, and VML
boxes without fit, shrink or linked-story directives. Explicit DrawingML overflow or ellipsis is
not eligible for internal clipping. Pagination records the original box and non-whitespace text
before moving source content; running stories use their pristine attached measurement. The final
map permits an unmapped paragraph only when it remains present, unchanged and wholly clipped by
that same box. Newly clipped or removed paragraphs still fail completeness. Linked stories,
auto-fit boxes, partial geometry and active percentage sizing cannot use this allowance.

A linked story has its own rule (issue #1558). Pagination flows it through its frames in order;
when the last frame cannot hold the rest, Word hides that rest, so pagination appends it to the
last frame (clipped there) and marks the frame `data-docx-textbox-overflow`. A paragraph wholly
outside that frame is admitted like the fixed-box case above and warned as `source_text_clipped`.
Because the first hidden paragraph is usually still partly visible, and so mapped, each such story
also produces one `linked_textbox_overflow` warning naming it. `unsupportedContent: "strict"`
rejects both. Frames placed off the paper are covered by the paper rule below.

A separate source-position marker admits a paragraph whose original ink is wholly off paper,
even when part of its fixed box intersects the paper. DrawingML fit resolves from the selected
shape's body properties through the theme's text, line and shape defaults; ambiguous contexts
and shrinking or growing boxes cannot use this proof. Supported page/margin coordinates, or
horizontal column/margin with vertical paragraph coordinates, retain their existing limits.
Before pagination, the engine binds the box identity, anchor metadata, transforms and text
geometry. Final placement must preserve those bounds; paragraph-relative placement also
preserves the source host geometry. At viewer zoom, both original and current ink must be off
paper, so glyph rounding cannot hide originally visible text. Both placement and final mapping
also refuse this proof if any sibling ink crosses the paper edge. This does not admit internal
clipping in implicit boxes or clipping by an ordinary flow band.

Direct main-body DrawingML boxes with shape AutoFit or page-relative percentage sizing
can also carry `data-docx-textbox-source-position="page-offset"` provenance. This admits only explicit
page-relative offsets beyond the right or bottom paper edge, with no alignment, rotation,
reflection, linking, wrapping or partial shape representation. Percentage dimensions are
resolved before the pristine snapshot; final placement must match the authored origin as
well as the existing text and geometry proof. Internal clipping keeps its fixed-box rules.
Running stories, table cells and grouped or nested boxes do not use this extension.

Fixed members of converter-owned DrawingML groups and canvases use the enclosing group as
their placement anchor while retaining their own internal clip. Their pristine bounds are
relative to that anchor, and its final origin must equal the explicit reference origin plus
source offset. Nested member offsets, paragraph hosts and blank-line geometry are bound too.
This path rejects transforms, partial members, linked stories, nested anchors and root resizing;
root resizing does not disable an independently valid fixed child's internal clip. A group
extent is never treated as a clipping rectangle. These checks establish authored coordinate
consistency; they do not establish Word's normalization of unusual group bounds.

Balloon layout keeps the original paper clip on its page-content holder. Placement proofs use
that holder's origin and measured scale to compare authored coordinates before and after shrink,
including viewer zoom. Visible PageMap fragments still use physical-sheet coordinates; the
proof does not recapture changed text, boxes or paragraph hosts after balloon layout.

Each newly admitted nonblank omission produces a `source_text_clipped` warning with its canonical
anchor ID. `unsupportedContent: "strict"` rejects it at `output_verification`. Source text remains
in the clipped HTML story, and its page citation is unavailable because it has no painted fragment.
The print snapshot still verifies every visible fragment, so shrinking a box after finalization
cannot silently hide another paragraph. This does not change the existing exact-row text-layer
preservation below.

### Floating tables

The converter states a floating table's place on its wrapper: an anchor per axis (`data-docx-table-h-anchor`,
`data-docx-table-v-anchor`) with an alignment or an offset in points, and the distance to keep above it. The paginator
sets the horizontal place with margins when it measures a section. For the vertical place, `flowToPages` rewrites the
order of its blocks when it reaches the table: text that fits above goes in front of it, a blank fills what is left, and
a page whose text is already in the table's place starts over with its tables first. The table stays an ordinary block, so
it splits at the page's end as any other does. The rules are in
[ooxml_corner_cases.md](../ooxml_corner_cases.md#floating-tables-the-table-stands-at-its-place-and-the-text-goes-around-it).

### Fixed tables beyond the paper (issue #1563)

Positive DXA widths in fixed or inferred-fixed tables retain their authored geometry. Centered
tables extend equally into both margins, including on continuation pages. Automatic, percentage
and explicit AutoFit widths retain their existing layout policy. A border extending beyond paper
does not itself indicate missing text. Nonwhitespace text or a source visual cut by the paper edge produces a
`source_table_content_clipped` warning with its source paragraph anchor; `unsupportedContent: "strict"`
rejects it at `output_verification`. Hidden runs and content already hidden by authored clips do not
produce this warning. Promoted pictures and textbox text retain their original table ownership;
the diagnostic follows their final placement while applying their authored clips. This diagnostic
by itself does not exempt a wholly missing source anchor from PageMap completeness; a cell entirely
off the paper is admitted by the rule below.

### Content the paper alone hides (issues #1733, #1734)

The paper clips every page, and Word prints a document whose content runs past it, leaving that
content out. PageMap completeness admits a source anchor with no visible fragment of this kind when
its layout box has area and lies wholly outside the paper, it is visible under every other clip
(measured with the paper's own bound lifted, so a body band that cuts content off still counts), and
an authored box carries it there: a fixed-width table, or a frame of a linked text-box story placed
from its source offsets on a page, margin, column or paragraph basis. The linked frame needs this
frame-level rule because its story is distributed over the frames after they are placed, so the
per-paragraph placement proof above cannot apply. Each admitted paragraph produces a
`source_text_clipped` warning naming the paragraph that holds the text (not the cell or table around
it); `unsupportedContent: "strict"` rejects it. Content the layout itself placed off the paper, an
ordinary flow box, a table whose width the layout chose, and an element with no box are missing.

A missing block makes `materializePageMap` throw, unless its caller passes `allowUnplaced` and at
least one block was found. The export passes it except under `unsupportedContent: "strict"`, and
reports the blocks from `getUnplacedAnchors()` in one `source_content_unplaced` warning: how many
there are, the first one's anchor, and up to twenty anchors in `detail`. The page map leaves them
out. Each of these two warnings says that the output is incomplete, and the CLI prints both.
A table row whose cells are all the rest of merged cells from above holds nothing and has no height,
so it is not missing.

### Text clipped by exact-height rows (issue #1140)

The converter clips the cells of an exact-height row (`w:hRule="exact"`) with `overflow: hidden`, as
Word clips them. Chromium's PDF writer (Skia's `SkPDFDevice::internalDrawGlyphRun`) writes a glyph
only when the glyph's bounds meet the *bounding rectangle* of the clip it is drawn under, so a line
the row cuts through used to reach the text layer as the letters whose ascenders reach the row
(`Overflow Birch continuation line.` extracted as `fl h l`). LibreOffice writes the whole line.

`npm/src/exact-row-text.ts` runs on the final page tree, after `alignBaselinesToWord`. It moves each
clip box that hides some of its text into an inline `<svg>` → `<foreignObject>` clipped by an SVG
`clipPath` that paints exactly the rectangle Chromium snaps the overflow clip to, plus zero-area
spikes in all four directions that stretch the clip's bounding rectangle past any page. Every glyph
then meets the bounds, so the hidden text is written once, whole, at its laid-out position; the
painted area is unchanged. (A CSS `clip-path` of the same shape works for the text layer but makes
the cell a stacking context, which moves its text to the end of the page's content stream.)

An enclosing header, footer, body or page band can otherwise cut the same hidden text into glyph
fragments (#1200). Bands enclosing rewritten cells use the same rectangle with zero-area spikes,
while retaining their original clipping axes and any exact-line inset. The shared rectangular-clip
reader gives PageMap and exact-line ink checks the visible bounds rather than the expanded overflow
bounds. Each band is changed once, so later cells cannot narrow a body band that permits text in
the side margins. A custom nonrectangular clip is preserved.

- **Geometry.** Chromium paints an SVG root at a whole pixel of its page box. The root is placed on
  the pixel at or before the clip box, with negative margins so the cell's layout is unchanged, and
  the `foreignObject` takes back the fraction. All lengths are written with six decimals, which hold
  a 1/64 px layout unit exactly; four decimals let a margin and a height stop cancelling and grew a
  row by one layout unit. The clip box keeps `overflow: clip` (the PageMap measurer intersects every
  overflow-clipping ancestor, so PageMap geometry is unchanged) with an `overflow-clip-margin` wide
  enough not to bound the glyphs.
- **Paint order.** The SVG root paints its content atomically, so the cell's text moves to the
  root's paint phase. Text in a positioned box (the relative offsets `alignBaselinesToWord` and
  exact line spacing put on runs) paints after all in-flow content of its stacking context, in tree
  order; other text paints with the in-flow content. The root takes `position: relative` when some
  non-blank text node in the clip box has a non-`static` ancestor below the clip box, and stays
  `static` otherwise. So the cell paints where its text painted before: a cell whose text all shares
  the phase of the text around it keeps its place in the content stream, but a cell whose text paints
  in the other phase than the page's does not. On a page of unpositioned text (at-least spacing), a
  cell with an exactly spaced, and so offset, first line paints after the rest of the page, as that
  line already did; its hidden line now follows it there. The tag tree keeps reading order
  regardless. Inside the root, a stacking context of its own, a cell with text in both phases gives
  its unpositioned text an offset-free relative box, so the cell's own text is written in tree order.
  In the tag tree the cell's paragraphs stay `P` elements inside the `TD`, in order; the grouping
  between them, a `Div` before, is now `NonStruct`.
- **Which cells.** Layout overflow is not hidden text: a line box includes the font's whole ascent
  and descent, and a paragraph its spacing, so a one-line row a little shorter than its line, or a
  paragraph's space after, overflows the clip box while every glyph shows. A clip box is rewritten
  only when the clip edge passes some text line's baseline (below the baseline every glyph keeps the
  part above it; a glyph drawn wholly below its baseline, such as an underscore, is not looked for),
  or when a whole character lies beyond a side edge. Over the 12 repository documents with exact
  rows that export (214 exact-row cells), no cell is rewritten; testing layout overflow instead
  rewrote 47 of them and recovered no text.
  A clip box holding an absolutely or fixed positioned element is left alone, because the
  `foreignObject` would become its containing block.
- **Clip id.** A Word bookmark's name becomes an HTML id verbatim and `url(#id)` resolves to the first
  element with that id, so the `clipPath` id is one `getElementById` does not already return.
- **Tests.** `npm-export/tests/export.test.mjs` checks stream and structure order for positioned and
  unpositioned pages and a cell mixing both, that only a cell hiding text is rewritten (not a
  one-line row shorter than its line, nor space after), and that a bookmark cannot capture the clip
  id. A geometry test compares the rewritten cell's baseline and PDF clip rectangle with its
  unrewritten neighbour's on Letter (top and middle aligned) and on
  page 2 of an A4 document with fractional margins, and lays the standalone HTML out with each
  rewrite undone to prove nothing moves. It depends on the pinned Chromium snapping SVG roots and
  overflow clips to the page box's pixel grid; a Chromium that changed either fails it.

**Trade-off.** The hidden glyphs used to be left out of the PDF; now they are drawn, outside the
clip. Their PDF clip and text matrices are identical to the unrewritten export, but a rasterizer can
tint the one pixel row the clip edge crosses where a hidden glyph's top touches that row: the clip's
anti-aliased coverage multiplies the glyph's, and hinting can move a glyph's edge by part of a pixel.
Measured over 19 cell shapes (Letter and A4 page 2, fractional margins, top/middle/bottom
alignment, nested table, `gridSpan`, `vMerge`, RTL, image, hyperlink, exact and at-least spacing),
the largest difference from the unrewritten export was:

| Renderer | 72 dpi | 96 dpi (100% zoom) | 150 dpi | 200 dpi | 300 dpi | 600 dpi |
|---|---|---|---|---|---|---|
| poppler (`pdftoppm`) | 103/255 | 145/255 | 134/255 | 47/255 | 7/255 | 0 |
| Ghostscript (4-bit text and graphics alpha) | 221/255 | 118/255 | 0 | 187/255 | 0 | 0 |

The differences sit on the pixel row at the clip edge (a few dozen pixels per row), except one
Ghostscript artifact at 200 dpi: a visible glyph that used to start its own text run now continues
a longer one, and Ghostscript rounds its pixel position differently although its PDF position is
identical. Turning poppler's anti-aliasing off does not remove the row (hinting still moves glyph
edges across it). Chromium's own screen raster clips exactly and shows no difference.

Making the PDF raster identical while keeping the text whole was investigated and is not possible in
general. Text painted fully transparent never reaches the PDF writer, so every hidden glyph that
reaches the text layer is also painted. A copy of the cell under a clip of zero area (spikes only)
does write the whole text and paints nothing (raster-identical to hiding the cell), but it has to
sit beside the visible cell, which still writes its fragments, so the text layer holds them twice. Lowering only the
hidden glyphs of the cut line (a negative `vertical-align`, keeping stream order) removed the row at
some resolutions (Letter: none left except 200 dpi), but it depends on reproducing Chromium's
baseline and clip snapping exactly, splitting runs around the lowered glyphs changed visible pixels
in other layouts, and it moves those glyphs' text-layer positions off their line. It was not shipped.

In the standalone HTML on screen, the SVG root snaps to the window's pixel grid rather than the page
box's. On a page box whose top is not on a whole CSS pixel (the second and later pages of a page
size with a fractional pixel height, such as A4) the rewritten cell's content and clip edge can sit
up to one pixel off (measured: up to 255/255 on the glyphs of that cell on A4 page 2). On the first
page the screen raster matched within 1/255, and the PDF is exact. Firefox draws the rewritten cell
clipped like the original, with its text a fraction of a pixel off (up to 64/255 on page 1).

A cell can hide a whole paragraph, not just part of a line. That paragraph renders nowhere, so the
PageMap has no fragment for it, and PageMap completeness does not count it as missing (issue #1168;
see `page_map.md`). The rewrite treats it like any other hidden text: it is drawn outside the clip,
so its text is in the PDF text layer, whole and in reading order after the cell's visible text.
LibreOffice leaves such a paragraph out of its text layer. The rewrite widens only the row's own
clip: where a header or footer band, or the body band, also clips the hidden text, that clip still
bounds what the PDF writer keeps, and the text can reach the text layer in fragments. A clip box of
no height (a row no taller than its borders and padding) shows nothing and is left alone; an inline
SVG root of no height cannot be printed.

Chromium printing uses `printBackground: true`, `preferCSSPageSize: true`, `tagged: true`,
`outline: false`, `displayHeaderFooter: false`, scale 1, and zero browser margins. Tags receive
structural smoke coverage but are not presented as PDF/UA conformance until reading order and
semantics are independently validated.
Chromium's inferred heading outline is likewise not enabled until it is proven against Word
heading/bookmark semantics. No global Letter/A4 format is supplied. A pinned
pure-JavaScript PDF parser in the companion package verifies page count and every effective
MediaBox/CropBox origin and dimension against finalized page metadata, accounting for inherited
page attributes, rotation, and `UserUnit`, before bytes are returned. Chromium prints in 300-DPI
device units and rounds the page canvas (a requested 878.5 pt page arrives 877.92 pt tall), so
`restorePageGeometry` first sets each quantized page's boxes to the finalized size and prepends a
translation that keeps the top-anchored content, link rectangles and destinations at their distance
from the top edge; the verifier then requires the finalized size within 0.01 pt (issue #1125). It rejects encryption,
malformed/incremental cross-reference ambiguity, and decompression beyond the PDF parser limits;
regular-expression
page counting is test scaffolding, not the production verifier. Chromium currently writes volatile
creation/modification metadata, so schema v1 guarantees deterministic layout and independently
hashes the exact returned bytes, but does not claim byte-identical PDFs across runs. Metadata is
reported with the actual PDF SHA-256 and `pdfByteDeterministic: false`; it is not patched with a
byte-level rewrite that could invalidate PDF structure. Repeatability gates compare PageMap,
physical boxes, extracted text, links, tags, and rasters while excluding declared volatile metadata.

## CLI

The package exposes one command with the same option vocabulary:

```console
docxodus convert contract.docx --to html --output contract.html \
  --document-version 12 --review-profile final --comments endnotes

docxodus convert contract.docx --to pdf --output contract.pdf \
  --document-version 12 --review-profile markup --markup-presentation word --comments margin \
  --expected-source-digest "$EXPECTED_SOURCE_DIGEST" \
  --unsupported-content strict --limit finalPages=5000 \
  --browser-executable /opt/chromium/chrome \
  --font-directory /opt/company-fonts --strict-fonts --timeout 60000 \
  --font-license-attestations company-font-licenses.json \
  --environment-attestation build-environment.json \
  --report contract.render.json --page-map contract.pages.json
```

`--font-directory` and `--limit <ExportResourceLimits-key>=<integer>` are repeatable; duplicate or
unknown limit keys are errors. `--title`, the digest, profile, comments, unsupported-content,
strict-font, timeout, and browser-executable flags map directly to the public API. Font-license and
environment attestations are canonical JSON files conforming to the public types above; unknown
fields, duplicate license attestations or host-face identities, or incomplete required facts fail
validation rather than being ignored. Multiple distinct host faces may legitimately share one font
file digest. JSON input is bounded before allocation and requires strict UTF-8, unique properties,
bounded depth/collections/strings, and closed schema discriminators. The CLI parses these files into
the corresponding Node API fields; it does not invent a second policy shape.

An explicit `--browser-executable` wins over no setting; specifying it together with a conflicting
`DOCXODUS_CHROMIUM_PATH` is an error rather than silent precedence. SIGINT/SIGTERM abort the active
operation, close owned resources, and leave no nominally complete output.

Input and output paths must differ. Before rendering, the path layer rejects syntactically duplicate
destinations, existing destinations, existing-path aliases by file identity, and known input/output
aliases after absolute normalization and real-parent resolution. Nonexistent names that collide
only under a volume's case-folding or Unicode-normalization rules may be detected only by the
no-replace commit; the preflight does not claim otherwise. The source is the bounded stable snapshot
described above. The CLI stages every requested output in its destination directory using a
cryptographically random, exclusive, private sibling; writes, rereads when needed, and fsyncs every
stage before any commit; then commits payloads, PageMap, and the report last in deterministic order.
It uses same-filesystem hard-link creation as the no-replace commit point; link creation is atomic
and fails when the target exists on supported POSIX and Windows filesystems. It fsyncs the parent
directory where the platform provides a durability primitive and removes the private name only
after the target link exists. A filesystem without safe link semantics returns `filesystem_failure`
instead of falling back to a check-then-rename race. JSON diagnostics go to the report; human
diagnostics go to stderr; PDF/HTML bytes never go through stdout implicitly. Each destination has
atomic no-replace visibility. If a later commit fails, the publisher rolls back every earlier
destination whose stable identity and content still prove ownership, fsyncs the affected parents,
and reports any destination it cannot safely remove. A process or machine crash can still expose a
prefix of links; callers requiring crash-atomic multi-file visibility publish a fresh containing
directory as `DeliveryBundleService` does.

The no-replace contract prevents accidental overwrite and path aliases; it is not a defense against
a malicious same-identity process replacing ancestor directories between path operations. Secure
callers use a private destination directory (or #465's fresh-directory publisher) and platform
access controls. A success return means every requested link exists and was synced where supported;
the report-last order prevents a visible success report from naming an artifact that this process
had not already committed.

## Review and comment profiles

Issue #444 owns their implementation, but the shared semantics are fixed here:

| Profile | Visible revision result |
|---|---|
| `final` | Inserted/destination content and final formatting; deleted/source content hidden |
| `original` | Deleted/source content and original formatting; inserted/destination content hidden |
| `markup` | Supported insertions, deletions, moves, and before/after formatting with author/date metadata |

The caller's source bytes are immutable. Unless `reviewProfileAlreadyApplied` is true, `final` and
`original` deterministically derive an isolated in-memory DOCX copy by accepting or rejecting native revisions before HTML conversion;
the report records the source and derived package identities. `markup` renders the unchanged
source. When #465 supplies an already policy-derived exact profile source, the renderer uses those
bytes directly and never applies the policy a second time.

`markupPresentation` chooses how `markup` draws revisions (issue #851). The default, `docxodus`,
is Docxodus's own review style: insertions green and deletions red with light fills, moves purple,
a pilcrow for a deleted paragraph mark, and a change bar beside each paragraph whose mark or
properties changed. `word` is close to what Word prints with All Markup:

- each author's insertions and deletions in that author's colour, underlined and struck through,
  with no fills (an eight-colour built-in palette in order of each author's first revision; the
  converter's `AuthorColors` overrides it per author);
- moves green with double underline and double strikethrough;
- Word's default shading for inserted, deleted and merged cells;
- no pilcrow, and no inline marker for formatting or section changes;
- one change bar in the left margin, 30pt left of the text column, beside every paragraph that
  holds a revision.

The first two palette colours and the bar offset were measured from Word-printed All Markup PDFs
(issue #1300); the rest of the palette and the shading values are this implementation's choice in
Word's style. `word` with any profile other than `markup` is
`invalid_argument`. The report's options name `markupPresentation` only when it is `word`, and
only then does it enter the layout digest, so every default report and digest is unchanged.

`markupVisibility` independently controls formatting-change annotations, text revisions, and
comments (#1523). All three flags default to `true`. For comment balloons without formatting
balloons, use `markupVisibility: { formatting: false }` with the Word markup presentation and
balloon placement. Current bold, paragraph indents, and other authored formatting remain visible.
A formatting-only document then uses the full text width and allocates no empty review area.

`insertionsAndDeletions: false` displays current text and structure: inserted/moved-to content
remains without revision decoration; deleted/moved-from content, rows, and cells disappear;
deleted paragraph marks join the surviving paragraphs. This prepares the converter's owned
display tree without accepting/rejecting revisions or producing a derived profile package.
The source digest remains the caller's original bytes. Formatting annotations remain independently
selectable. These two revision flags have no effect outside the `markup` profile.

`comments: false` suppresses comments in every profile; `true` honors `commentProfile`, including
`hidden`. When text revisions are hidden, a comment spanning surviving content retains its
visible range. A comment attached only to hidden content is omitted; unaffected orphan comments
keep the existing fallback behavior. Visibility does not change placement compatibility rules.

The report records only flags set to `false`, in a canonical `options.markupVisibility` object,
and includes that policy in layout identity. Omission, `{}`, and explicit all-`true` flags have
the same default report and digest. The CLI exposes `--hide-formatting-changes`,
`--hide-insertions-and-deletions`, and `--hide-comments`.

`commentColumnPlacement: "balloons"` prints Word's All Markup layout (issue #1300, design in
`all_markup_layout.md`): each page keeps its paper size and is shrunk beside a grey markup area whose
balloons hold the margin comments and, with the Word presentation, the formatting changes in Word's
wording; insertions and deletions stay inline. It takes any comment profile but `inline` (`endnotes`
keeps the comments in their list and prints formatting balloons only) and, with `markup`, needs
`markupPresentation: "word"`; otherwise it is `invalid_argument`. In `final` and
`original` the converter still runs in the Word presentation, for the comments' balloon data. Page
boxes keep the paper size, so PageMap pages and the print checks are unchanged; the balloons, like
the outside comment panel, are excluded from the PageMap. The report's options name
`commentColumnPlacement` only when it is `balloons`, and only then does it enter the layout digest.
The CLI flag is `--comment-column-placement`. A comment marked in the document that gets no balloon
fails the export (`output_verification_failure`). Balloons cut short to fit beside their page are
reported in a `comment_balloon_truncated` warning. Their text is printed nowhere else by default, as
with Word's Save as PDF; `balloonOverflow: "appendix"` (CLI `--balloon-overflow appendix`) numbers
each cut comment's box and prints the comments in full on pages added after the last, as Word's Print
to PDF does, so the PDF and the PageMap gain pages. It needs the balloon layout, and the report and
layout digest name it only when it is `appendix`. `markupMode` names Word's balloon setting:
`mixed` (the default) is Word's own default, Show Only Comments and Formatting in Balloons, and
`inline` (CLI `--markup-mode inline`) is Show All Revisions Inline, whose balloons hold comments only,
so a document whose only markup is formatting changes prints at full size. It also needs the balloon
layout, and the report and layout digest name it only when it is `inline`
([`all_markup_layout.md`](all_markup_layout.md), issue #1552).

Comments are orthogonal: `hidden`, `inline`, `endnotes`, or `margin`. A visible profile retains
range, body, author, and date in body, headers, footers, footnotes, and endnotes, and draws the
topology recorded in `commentsExtended` — threaded replies and resolved state (see "Revision and
comment rendering under the profiles" below). Since issue #1310 these five story kinds render their comments
(design in `comment_rendering.md`, "Comments outside the body"): a header or footer comment's
margin note or balloon prints on every page that story prints on, and the comments section lists it
once. An unsupported story would produce a structured warning naming it, and strict
unsupported-content policy would fail. This preservation contract does not claim Word presentation
parity for non-body anchors (see the linked design). HTML, PDF, CLI, and #465 use these exact
strings.

## Readiness and diagnostics

The complete public lifecycle phase vocabulary is:

```ts
type ExportPhase =
  | "input_validation"
  | "package_preflight"
  | "browser_launch"
  | "wasm_initialization"
  | "docx_conversion"
  | "font_loading"
  | "image_decoding"
  | "chart_svg_materialization"
  | "pagination"
  | "running_story_placement"
  | "page_tree_stability"
  | "pdf_print"
  | "output_verification"
  | "output_write"
  | "filesystem_commit"
  | "cleanup";
```

Issue #441 implements one monotonic deadline beginning at API entry. It covers owned input
snapshotting, preflight, font discovery, browser launch, rendering, printing, and output
verification (and staging/commit for the file API):

1. `input_validation`
2. `package_preflight`
3. `browser_launch`
4. `wasm_initialization`
5. `docx_conversion`
6. `font_loading`
7. `image_decoding`
8. `chart_svg_materialization`
9. `pagination`
10. `running_story_placement`
11. `page_tree_stability`
12. `pdf_print`
13. `output_verification`
14. `output_write` / `filesystem_commit` for path calls

Fonts await `document.fonts.ready`; images await `decode()`. Current charts are synchronously
generated inline SVG, so readiness validates their complete SVG tree and referenced resources;
future asynchronous producers must register promises with the same barrier. Pagination always
begins from pristine converted HTML. After pagination, the materializer creates and attaches the
sanitized fixed page tree described above before the final ResizeObserver, mutation-counter, and
geometry checks. Those signals must remain unchanged for two animation frames and at least a 100 ms
quiet interval. If any resource, cleanup, final-style, or layout signal changes the page-tree
signature, the materializer discards the mutated document, recreates it from pristine HTML, and
paginates again. It returns only after two bounded attempts produce the same sanitized page-tree
signature; only then does it measure a fresh PageMap, serialize, and perform the offline reopen
check. Otherwise it fails `pagination_failure`. This prevents cleanup or readiness from making
PageMap geometry stale.

A finished page whose body band still clips content is corrected rather than refused outright
(issue #848). Running-story placement reports each clipped page and by how many pixels it
overflows. The materializer withholds that overflow (plus one pixel) from the page's fitting budget
through `PaginationOptions.bodyBudgetReductionsPt`, discards the document, and paginates again from
pristine HTML, starting both stability attempts over so they see one layout. The clipped block then
moves, or splits by lines, onto the next page. After three correction rounds that still clip, some
block cannot fit any page. `unsupportedContent: "strict"` then fails `pagination_failure` with the
clipped page's details. Otherwise the document is laid out once more with the budgets of the round
that hid the least, and each page that still clips gets a `page_content_clipped` warning naming the
page and the block that reaches furthest past it. A correction that succeeds truncates its own
readiness entries, and it adds no warning or report field. Two causes are known. Tables:
the converter's table wrapper `div` let the table's own top margin collapse through it, and the
paginator never budgeted that margin (fixed in `collapsedBlockMarginsPx`). Exact line spacing below
the font's height: CSS centres the glyph box on the line, so the last line's descenders hang a few
pixels past the band (corrected by this pass).

Both the body-band check and the footnote-band check measure an element down to what it lays out
(`measureLaidOutBottoms` in `line-metrics.ts`, issues #1271 and #1493). That is its border box, except that an inline
box's own bottom padding and border are left out: CSS paints them below the text without making the
line taller, so the dotted rule under a formatting revision (`rev-format-change`), a comment
highlight's underline or a custom annotation's underline and padding could hang a pixel or two past
a band whose text fits. Counted as clipped, they failed a one-line footnote outright (in a body
band they would have asked for a needless correction round). Text, blocks, inline-blocks and
replaced elements (images, SVG) retain their content bounds, so genuinely clipped content still fails.
Inline wrappers measure direct text ranges and child content separately: a zero-line-height note
number can otherwise inherit a descendant's dotted border in its own rectangle. `display: contents`
is transparent to this walk; generated content without its own box conservatively retains the
nearest boxed ancestor's bound because DOM ranges cannot measure pseudo-elements. One traversal
builds all descendant bounds for each band at its current layout; nothing is cached across reflow.
The decoration itself is still cut at the band's edge: on a note's last line, which ends at the
text's own bottom, the formatting-revision rule disappears entirely from the PDF, and on a body
page's last line it may be partly cut, depending on the space left below it.

`browser_launch` appears twice in a Node export, and in different places. On the host it is
Chromium and its isolated context, before anything is converted. In the browser materializer it is
the isolated render realm — a script-free same-origin frame — which is created only once there is
converted HTML to lay out, so it records *after* `docx_conversion` and before `font_loading`. The
offline reopen check creates a second such realm and records it under `output_verification`.

The readiness log in the render report records both sides of the barrier. The browser materializer
records the phases it runs itself, from `input_validation` through `output_verification`; the Node
host prepends the phases it owns and the materializer cannot observe from inside the page —
`browser_launch`, the materializer bootstrap under `wasm_initialization`, the closed-runtime-graph
audit under `output_verification`, and `cleanup` — so the log reads in the order the work happened.
`output_write` and `filesystem_commit` are deliberately absent from it: a report cannot record the
outcome of writing its own bytes, and their digests are already fixed by then. They remain phases
for error and timeout reporting only. A failed report carries exactly one non-complete entry, so a
teardown failure behind an already-failed render is reported through the render's failure rather
than as a second one.

Font readiness proves availability, not identity. `FontFaceSet.check()` reports whether pending
downloads have settled rather than whether a family exists — Chromium answers true for a family it
has never heard of — so each requested family's first entry is measured through advance widths
against every generic fallback. A family that matches all of them is being silently substituted for
and is recorded `missing` with an aggregate `font_unavailable` warning; one that resolves
stays `unverified`, since rendering it proves neither which file supplied it nor its version.
Because an unresolvable family is a font-policy matter governed by `strictFonts` rather than
unsupported content, it always warns and never fails the render on its own. Image and inline-SVG
findings do route through `unsupportedContent`: they warn with an omitted resource record by
default and fail closed at their own phase under `strict`. The offline reopen check applies neither
policy — a resource that materialized and then failed from the serialized HTML is a defect in the
output, not in the source, and fails `output_verification`. A resource the policy already omitted
is excluded from that check: it was reported once against the source document, and the reopened
tree necessarily reproduces the same failure.

The production path performs synchronous WASM conversion inside the existing dedicated worker and
owns the render page/context. Its total deadline can therefore terminate the worker or close the
owned context. A Promise race on the browser main thread is not considered cancellation. The same
rule applies to the caller's `AbortSignal` and the .NET cancellation token: cancellation actively
terminates owned work and produces `operation_cancelled`, while the caller-owned browser itself is
not closed. Cleanup is always attempted with a separate bounded cleanup allowance so an expired
render deadline cannot skip it or turn a verified timeout into success. Timeout errors name the
active phase and bounded pending resources.

Owned-browser shutdown has a 40-second allowance: the pinned Playwright release gives Chromium
30 seconds to exit gracefully before killing its process group, followed by the ordinary
10-second cleanup allowance. Runtime-directory removal follows the owned-browser shutdown attempt. Context
and directory cleanup retain their separate 10-second bounds, and a real cleanup failure still
fails the export.

Warnings use stable codes, severity, phase, source/part when known, message, and remediation. The
render report records requested and resolved fonts, substitutions, missing fonts, image/chart/SVG
outcomes, unsupported placeholders, external links, page metadata, readiness timings, and any
policy decision. Missing or substituted fonts warn by default and fail under `strictFonts`.

The Node adapter deterministically and boundedly discovers TTF, OTF, WOFF, and WOFF2 files in each
ordered explicit font directory, rejects symlinks/devices/escaping or changing paths, reads
their family/face metadata, hashes them, and injects license-permitted files as local webfonts into
the isolated page. That works for owned and caller-owned browsers on all supported hosts. System
fonts may be used when no directory supplies a family, but an exact file/version must come from a
caller environment attestation or the render is marked `font_environment_unverified`; strict mode
rejects it. OOXML embedded fonts are a resolver source of their own, described below. For TTF/OTF, OS/2 `fsType` restricted-license bits forbid injection. WOFF/WOFF2 or
caller-supplied files whose embedding rights cannot be derived require an explicit caller licensing
attestation recorded in the report; absence is a policy error, not assumed permission. A license
record is scoped to its permitted HTML/PDF outputs and states whether subsetting is permitted.
When an OS/2 no-subsetting restriction applies, PDF export fails unless verification proves that
Chromium embedded the complete permitted font program; it never assumes Chromium's subset is legal.
License basis/attester strings and all font metadata are bounded and control-free. Font resolution
records include family stack, PostScript face, style, weight, stretch, glyph coverage, exact file
identity/version, substitution decision, and license evidence; these normalized records, not local
paths, enter the report and fingerprint.

`NodeExportRuntime.fontSources: ["local"]` adds a lazy index of standard user,
system and Word font folders; the CLI spelling is `--use-local-fonts`. It is off
by default. The index reads bounded SFNT metadata, and snapshots/hashes only
candidate files for requested families. Exact configured faces precede exact local
faces, then the existing substitution contract and named fallback families. The
local index never uses substring or filename matching. Identical local faces
deduplicate; disagreeing bytes for the same face are skipped, as are unsafe aliases,
unreadable files and unsuitable embedding rights. Warnings name the family and
reason without paths; strict mode fails. Preview-and-print local faces are not
embedded in reusable HTML, and no-subsetting faces cannot enter Chromium PDF.

Both discovery paths accept TTC/OTC collections. Shared tables are read at absolute
collection offsets and repacked as standalone SFNT faces with new offsets/checksums
and no stale DSIG. Source and expanded byte limits apply. Explicit attestations
bind the source collection hash; selected-face hashes bind the emitted programs.
Local report entries use `source: "local"`, and the existing font identity digest
includes that source, family, version, bytes and rights. The resolver's optional
`fallback: "generic"` policy prevents rejected named faces from reappearing through
CSS fallback, including after a browser decode failure. It changes neither the
reported missing status nor strict-font verification. Generic fallback remains
unverified. The framed host does not grant requests local-font filesystem authority.
If Chromium rejects selected local bytes, the coordinator retries with bounded
`rejectedFaceIds`. The host accepts only previously offered local identities,
discards them from selection, warns (or fails in strict mode), and tries the next
face or substitute. Caller cancellation, the render deadline and cleanup abort
the same host resolver signal across all attempts.

#### What a substitute keeps

The table (`npm/src/font-contract.ts`) lists each declared family's substitutes in order of
preference, and the resolver takes the first one it has. Word spaces lines by the font's own line box
(`hhea` ascender, descender and line gap), and a free substitute often has another one, also when its
letter widths match: Caladea's is 1.150 em, Cambria's 1.172 em. Where they differ, an entry states the
declared family's `lineMetrics`, and `font-runtime.ts` writes them into the substitute's `@font-face`
rule as `ascent-override`, `descent-override` and `line-gap-override`. Everything that measures the
face afterwards, in the page or on a canvas, then sees the declared font's line.

A substitute with other letter widths can also carry a `widthScale`, written as `size-adjust`. It is
the ratio of the two families' widths over lines of English text. That gives a paragraph about the
right number of lines, but it cannot make each line break in the same place, so such a pair stays
`metricCompatible: false` and warns. `size-adjust` scales the overrides too, so they are divided by it.

One face can stand in for several families in a document, each with its own line box, so the rules are
written per face and adjustment, and the face's bytes are repeated in the HTML for each. A PDF embeds
the face once. A generic fallback, which happens when no substitute is configured, keeps the metrics of
whatever font the browser picks.

#### Fonts embedded in the document

A DOCX can carry its own faces: `w:fontTable` links a family's `w:embedRegular`, `w:embedBold`,
`w:embedItalic` and `w:embedBoldItalic` to font parts, each normally obfuscated with its
`w:fontKey` GUID (the GUID's 16 bytes, in reverse order, XOR the first 32 bytes of the program).
The Node adapter reads them from the source package once per export
(`npm-export/src/fonts/document.ts`), reverses the obfuscation, and decodes each program with the
same face decoder as a configured file, so the OS/2 embedding bits, the no-subsetting rule, and
the per-file, file-count, aggregate-byte and character-map limits are the ones every other source
obeys. The slot, not the font's own style bits, decides the face: bold is weight 700, italic is
`italic`. A face is offered only for that document, and only under the family name the font
table gives it. A part with no `w:fontKey` is read as a plain program, as Word reads it.

Precedence is per family, in this order: an explicit font directory, a local (installed) font when
`--use-local-fonts` is on, the document's embedded faces, the substitution table, then the generic
fallback. Word itself prints an installed family in preference to the document's copy of it, even
when only the installed regular exists and the document embeds a bold (see
`docs/ooxml_corner_cases.md`, "Embedded fonts"), which is why a local family outranks an embedded
one. A missing, truncated, wrongly keyed, oversized or rights-restricted embedding is skipped with a
`document_font_skipped` warning and the family falls through to the next source; it never fails the
export, even under `strictFonts`, which then judges only the face the family actually resolved to.
As in directory discovery, every embedding read counts against `fontFiles` and every byte read
against `fontTotalBytes`, used or not, and exceeding either is a `resource_limit` error. The report records a used embedded face with `source: "document"`, its program's SHA-256
and its rights evidence, so the font identity digest and renderer fingerprint cover it, and a
document-sourced face counts as host-verified. A document with usable embedded faces gets a resolver
even when no font directory is configured; its other families are then reported `missing` by that
resolver rather than `unverified` by the browser.

The versioned browser `FontResolver` contract used by `fontResolver` has bounded request/result
records and an `AbortSignal`; Node constructs the same resolver from `fontDirectories`. A
configured root's order is policy and is preserved. Duplicate resolved roots or ambiguous faces
fail. The resolver cannot fetch URLs, and its returned font bytes are length/digest/media-type/
license checked before injection.

The Node resolver reaches the isolated page as a Playwright binding rather than as a serialized
value. That is not an implementation detail: the resolver reads font files from the host
filesystem, which the page must never be given access to, so the only thing that crosses the
boundary is one bounded request and one bounded response. The materializer therefore sees the same
`FontResolver` function shape whether the caller supplied one directly in the browser or the host
built one from directories. With no resolver configured the inventory falls back to measured
browser observation, and every resolution is recorded `unverified` from the `browser` source.

Availability in that fallback is measured, never asked of `FontFaceSet.check()`, which reports
whether pending downloads have settled rather than whether a family exists — Chromium answers true
for a family it has never heard of. `strictFonts` rejects any outcome that is not an exact,
digest-identified, license-evidenced face with complete glyph coverage, which is why a
browser-observed environment can never satisfy it.

### Revision and comment rendering under the profiles

`markup` draws every tracked-revision family: insertions, deletions, moves, run-level format
changes, tracked cell insert/delete/merge — as tinted, struck-through or dashed cells — custom
XML revision ranges (issue #538: each range boundary renders as a bracket marker in the family's
revision color, titled with the change and its author, because the revision has no text of its
own to strike or underline), and, since issue #539, the block-level property revisions:
paragraph, table, row, cell and section property changes each mark their block with a titled
goldenrod change bar or outline. No revision family warns anymore —
`revision_property_change_not_rendered` and its predecessor `revision_family_not_rendered` are
retired, and their specs now pin the drawing and the silence together so neither warning can
come back without the render evidence going with it.

The manifest still counts `runPropertyChanges` separately from `propertyChanges`. The split is
kept as inventory — it costs one counter in a pass the manifest already makes, and callers who
told the two families apart by it keep that visibility even though nothing warns on the
difference anymore.

`final` and `original` never needed the warnings. They apply the projection and then assert the
derived package retains no revisions at all, so a family that cannot be applied fails the
projection instead of passing through unseen. This is also what keeps the source package intact:
the projection derives a new package and the original bytes are never accepted, rejected, or
rewritten in place.

Any visible comment profile also draws the topology recorded in `commentsExtended` (issue
#540): a reply nests beneath its thread root — an inner replies list in the endnotes section,
a nested note travelling with the root in the margin, a body-carrying titled marker inline —
and a resolved comment is muted and badged in every mode, so a settled objection cannot read
as a live one in a PDF that gets signed or filed. The former `comment_thread_flattened` and
`comment_resolved_state_not_rendered` warnings are retired with the gaps they disclosed, and
their spec now pins the drawing and the silence together so neither can come back without the
render evidence going with it.

The remaining preflight warnings route through the `unsupportedContent` policy, so `strict`
turns the first one raised into a closed `resource_policy_failure` in `package_preflight`
rather than a warning a caller has to notice. As everywhere else in preflight, a strict export
reports the first policy breach and stops; `warn` is what enumerates every one of them in a
single pass.


## Error taxonomy and limits

Public failures are `DocxodusExportError` values with one of these codes:

- `invalid_argument`
- `invalid_document`
- `source_digest_mismatch`
- `document_version_unrepresentable`
- `conversion_failure`
- `browser_launch_failure`
- `resource_policy_failure`
- `readiness_timeout`
- `operation_cancelled`
- `pagination_failure`
- `pdf_write_failure`
- `output_write_failure`
- `output_verification_failure`
- `resource_limit`
- `unsupported_runtime`
- `filesystem_failure`

`invalid_argument` covers invalid options, attestations, destinations, and API types;
`invalid_document` is reserved for malformed, encrypted, or unsupported input packages. Digest and
version failures retain their distinct codes across the host. Each error includes fixed severity
`error`, failed phase, message, remediation, and optional bounded safe detail, pending resources,
part URI, anchor, and resource. Causes/stacks may be retained on the local Node object but are never
serialized automatically. Cleanup failure does not replace a primary failure; it is attached as a
bounded secondary diagnostic.

Retaining a cause is worth nothing if no surface reads it. The CLI therefore renders the whole
chain — `cause` links and `AggregateError` members alike, so the wrapped cleanup failure is visible
too — to stderr beneath the remediation, cycle-safe, depth-bounded, and given its own character
budget so a long `detail` cannot crowd it out. Writing a cause to an operator's terminal is not
serializing it: the chain never enters `detail`, `toJSON()`, or the render report, and the rendering
is stripped of every escape sequence and control code point except the newlines the diagnostic
itself needs.

The public limit shape is:

```ts
interface ExportResourceLimits {
  compressedDocxBytes: number;
  opcEntries: number;
  expandedOpcBytes: number;
  xmlPartBytes: number;
  opcUriCharacters: number;
  opcCompressionRatio: number;
  htmlOutputBytes: number;
  pdfOutputBytes: number;
  pageMapOutputBytes: number;
  renderReportOutputBytes: number;
  pdfParserExpandedBytes: number;
  finalPages: number;
  domNodes: number;
  automaticResources: number;
  automaticResourceBytes: number;
  renderDiagnostics: number;
  fontDirectoryEntries: number;
  fontFiles: number;
  fontFileBytes: number;
  fontTotalBytes: number;
  fontRequests: number;
  fontSampleCodePoints: number;
}

interface ExportHostLimits {
  batches: number;
  artifactRequests: number;
  protocolFrames: number;
  controlFrameBytes: number;
  uniqueSourceBytes: number;
  decodedResultBytes: number;
  controlJsonDepth: number;
  controlCollectionItems: number;
  controlStringCharacters: number;
  stderrBytes: number;
}
```

`ExportOptions.limits` accepts lower per-operation values. It cannot raise the shipped defaults;
the hard-ceiling column is the maximum a future schema-v1 deployment policy may select without a
contract-version change. `timeoutMs` is the deliberate exception: callers may raise the 120-second
default through the ten-minute hard ceiling. Every value is a positive safe integer.

| Resource | Default | Hard ceiling |
|---|---:|---:|
| Compressed DOCX input | 100 MiB | 100 MiB |
| OPC entries / expanded bytes / XML part | #493 defaults: 10,000 / 1 GiB / 32 MiB | same |
| OPC URI characters / compression ratio | #493 defaults: 2,048 / 1,000 | same |
| HTML or PDF output | 256 MiB each | 512 MiB each |
| PageMap or render-report output | 256 MiB each | 512 MiB each |
| PDF parser aggregate expansion | 1 GiB | 2 GiB |
| Final pages | 10,000 | 100,000 |
| DOM nodes | 1,000,000 | 2,000,000 |
| Automatic resources / aggregate bytes | 10,000 / 256 MiB | 100,000 / 512 MiB |
| Render diagnostics | 10,000 | 100,000 |
| Font directory entries / font files | 10,000 / 1,000 | 100,000 / 10,000 |
| Font file / aggregate bytes | 32 MiB / 128 MiB | 64 MiB / 512 MiB |
| Font requests / sampled code points | 4,096 / 65,536 | 16,384 / 262,144 |
| Total deadline | 120 seconds | 10 minutes |

The separately versioned `export-host-limits/v1` control contract defaults respectively to 64
batches, 256 artifact requests, 1,024 frames, an 8 MiB control frame, 512 MiB of unique source
bytes, 1 GiB of decoded result bytes, JSON depth 32, 4,096 collection items, 1 MiB of aggregate
control-string characters, and 1 MiB of stderr. Its hard ceilings are respectively 256, 1,024,
4,096, 32 MiB, 1 GiB, 2 GiB, 64, 16,384, 4 MiB, and 4 MiB. The protocol identifier and effective
limits are in the first control frame and mismatches fail before blobs are accepted. Per-blob limits
remain the effective export limits. Aggregate limits are sized so one otherwise valid worst-case
HTML+PDF+PageMap+report batch can traverse the host; additional cohorts share the remaining budget.

The checked-in export-limits v1 contract is the single source for the TypeScript options, WASM
boundary, Node preflight, and CLI validation. Its compressed-input value is 104,857,600 bytes,
matching the existing WASM safety boundary; #438 replaces the private duplicate constant with the
generated/shared contract. Node checks the limit before worker transfer, WASM checks the same value
defensively, and both report `resource_limit`. Raising that ceiling requires a versioned contract
change and memory/fidelity evidence, not a Node-only override.

The effective `opcEntries`, `expandedOpcBytes`, `xmlPartBytes`, `opcUriCharacters`, and
`opcCompressionRatio` values are passed into #493 manifest generation so a caller's lower ceiling
limits the inspection itself; generating with defaults and rejecting afterward is not enforcement.
#493 entry `size` and `compressedSize` values are canonical non-negative base-10 strings because
ZIP64 exceeds JavaScript's safe integer range. Export validates them and compares/sums with
`BigInt` (or equivalent checked decimal arithmetic), short-circuiting at the effective limit; it
never converts them to `number` or concatenates strings. The manifest is validated as a closed
schema, including digest algorithms, enum discriminators, duplicate properties, package kind,
main-document identity, findings, and nullable digests, before any field drives policy. This is the
required compatibility boundary with the hardened #493 contract.

Limit failures never return a nominally complete artifact. Supported package resources that fail
to decode are errors. Unsupported-but-representable content uses a visible placeholder plus warning
by default and fails under `unsupportedContent: "strict"`; omission is never a successful policy.
Automatic external resources are forbidden. User-activated external hyperlinks may remain and are
inventoried, but export never follows them.

Limits are checked before copying/decoding where possible and incrementally while constructing DOM,
resource inventories, PageMap, report, PDF parser state, and framed output; checking only after an
unbounded allocation is a defect. `pdf_write_failure` means Chromium failed to produce PDF bytes. Byte-returning library calls do no
destination write. The path/CLI layer uses `output_write_failure` for an
HTML/PDF/report/PageMap destination and `filesystem_failure` for stage or commit mechanics.

The browser, Node and framed-host batch APIs accept `additionalCss`, the converter's existing
stylesheet override, before layout. It must be a well-formed Unicode string. Nonempty CSS is
included verbatim in report v2's optional `options.additionalCss` and in the layout digest;
empty and omitted values preserve the default report shape and digest. It can affect pagination
and uses the same closed resource policy as generated styles. It is an API option; no CLI flag
is introduced. The core conversion API, bridges and Python already expose `AdditionalCss`.

## Render report schema

`RenderReport` is canonical JSON with schema
`https://docxodus.dev/schemas/render/render-report/v1`. The initial public shape is:

```ts
interface RenderWarning {
  code: string;
  severity: "warning";
  phase: ExportPhase;
  message: string;
  remediation: string;
  detail?: string;
  partUri?: string;
  anchorId?: string;
  resource?: string;
}

interface RenderReportBase {
  schema: "https://docxodus.dev/schemas/render/render-report/v1";
  schemaVersion: 1;
  source: { rawPackageBytesDigest: Sha256Hex; byteLength: number; documentVersion: number };
  derivedProfileSource?: { rawPackageBytesDigest: Sha256Hex; byteLength: number };
  options: {
    reviewProfile: ReviewProfile;
    reviewProfileAlreadyApplied: boolean;
    markupVisibility?: { formatting?: false; insertionsAndDeletions?: false; comments?: false };
    commentProfile: CommentProfile;
    title: string;
    outputs: readonly ("html" | "pdf")[];
    layoutDigest: Sha256Hex;
    runtimePolicyDigest: Sha256Hex;
    policy: {
      unsupportedContent: "warn" | "strict";
      strictFonts: boolean;
      timeoutMs: number;
      limits: Readonly<ExportResourceLimits>;
    };
  };
  readiness: ReadonlyArray<{
    phase: ExportPhase;
    status: "complete" | "failed" | "cancelled";
    elapsedMs: number;
    pending: readonly string[];
  }>;
  fontIdentity?: FontConfigurationIdentity;
  fonts: readonly FontResolution[];
  fontObservation?: FontObservation;
  fontObservationDigest?: Sha256Hex;
  resources: readonly ResourceOutcome[];
  unsupportedContent: readonly UnsupportedContentOutcome[];
  warnings: readonly RenderWarning[];
}

interface ExportRuntimeObservedFacts {
  runtimeKind: "browser" | "nodeChromium";
  playwrightVersion?: string;
  browserProduct?: string;
  browserBuild?: string;
  executableSha256?: Sha256Hex;
  launchFlags?: readonly string[];
  operatingSystem?: string;
  architecture?: string;
  locale: string;
  timezone: string;
  viewport: readonly [number, number];
  deviceScaleFactor: number;
  media: {
    colorScheme: "light" | "dark" | "no-preference";
    reducedMotion: "reduce" | "no-preference";
    forcedColors: "active" | "none";
    printMedia: true;
  };
  networkIsolation: "ownedProcessRestricted" | "contextRestricted";
}

interface ExportRuntimeAttestationEvidence {
  chromiumProduct: string;
  chromiumBuild: string;
  executableSha256: Sha256Hex;
  launchFlags: readonly string[];
  hostFontsDigest: Sha256Hex;
  basis: string;
}

interface CompleteRenderReport extends RenderReportBase {
  status: "complete";
  fontIdentity: FontConfigurationIdentity;
  environment: {
    rendererFingerprint: Sha256Hex;
    verification: "nodeVerified" | "browserObserved" | "callerAttested";
    fidelityTier: "releaseBaselined" | "experimental" | "unbaselined";
    observed: ExportRuntimeObservedFacts;
    attested?: ExportRuntimeAttestationEvidence;
    attestationDigest?: Sha256Hex;
  };
  pages: ReadonlyArray<{
    pageNumber: number;
    pageInSection: number;
    pageName: string;
    width: number;
    height: number;
    sectionIndex?: number;
  }>;
  bindings: {
    pageMapDigest: Sha256Hex;
    htmlDigest?: Sha256Hex;
    pdfDigest?: Sha256Hex;
    artifactRequestIds: readonly string[];
    pdfByteDeterministic?: false;
    volatilePdfMetadata?: Readonly<Record<string, string>>;
  };
}

interface FailedRenderReport extends RenderReportBase {
  status: "failed";
  failure: {
    code: DocxodusExportErrorCode;
    severity: "error";
    phase: ExportPhase;
    message: string;
    remediation: string;
    detail?: string;
    pending?: readonly string[];
    partUri?: string;
    anchorId?: string;
    resource?: string;
  };
  environment?: Partial<CompleteRenderReport["environment"]> & {
    verification: "nodeVerified" | "browserObserved" | "callerAttested";
  };
  partial?: {
    pages?: CompleteRenderReport["pages"];
    bindings?: Partial<CompleteRenderReport["bindings"]>;
  };
  unavailable: ReadonlyArray<{
    field: "environment.rendererFingerprint" | "bindings.pageMapDigest"
      | "bindings.htmlDigest" | "bindings.pdfDigest";
    reasonCode: "notReached" | "notRequested" | "failedVerification" | "discardedOnFailure";
    detail: string;
  }>;
}

type RenderReport = CompleteRenderReport | FailedRenderReport;
```

Page widths/heights and PageMap geometry are finite points. `callerAttested` requires a bounded
attestation whose observable runtime fields match and whose executable digest is present; otherwise
verification remains `browserObserved`. Verification strength is separate from `fidelityTier`: a
fully node-verified Windows render is still `experimental` until its ratchet is baselined. The
observed/attested facts or their canonical referenced evidence make the fingerprint reproducible;
a one-way hash alone is not presented as a recipe.

Resolved report options always contain `reviewProfileAlreadyApplied`, `title`, and `outputs`:
omission/defaulting exists only at API input. `outputs` is unique and in canonical `html`, `pdf`
order. The browser HTML call reports `["html"]`, each Node convenience call reports its one output,
and a metadata-only batch reports `[]`. Complete-report schema conditionals require `htmlDigest` and
`pdfDigest` exactly when their output is selected and permit PDF volatility fields only with PDF.
On failure, `unavailable` contains exactly one reason for every unavailable fingerprint/PageMap or
selected payload binding; unselected payloads are represented by `notRequested` and cannot appear
in `partial.bindings`. This makes a standalone report sufficient to validate its own bindings.

Schema conditionals require `derivedProfileSource` exactly when `final` or `original` was derived by
this operation, forbid it for `markup` and already-applied input, and require the derived digest to
differ from the source digest whenever revision processing changed bytes. `fontIdentity` is
required only on a complete report; the base declaration lets a safely reached failure retain it
without inventing one.

A complete report has only `complete` readiness entries and warning-severity diagnostics. A failed
report has the ordered completed entries followed by exactly one terminal `failed` or `cancelled`
entry and the matching error-severity failure envelope; cleanup diagnostics cannot change that
primary status.

Browser/WASM callers are not falsely restricted to Chromium: facts unavailable through the browser
privacy boundary are omitted, and such a report is `browserObserved` and `unbaselined` unless a
separately supported baseline says otherwise. Node export accepts Chromium only. `nodeVerified`
requires all optional Node/Chromium identity fields in `observed`; `callerAttested` requires the
closed attested evidence above and the digest of the complete versioned input attestation. An
attestation without `executableSha256` may still be inventoried, but cannot raise verification above
`browserObserved`.

#438 lands the writer and the complete closed JSON Schema above, including the resolved
`reviewProfileAlreadyApplied`, final font-resolution definitions, all font/sidecar limit keys, and
environment evidence needed by #442/#444. Those later issues populate the reserved fields; they do
not change the meaning, required fields, or closed enums under the same v1 IDs. The #501--#508 stack
must either bring that final shape forward before #501 merges or use an explicitly draft schema ID
until #508 freezes v1. Compatibility tests validate old-writer/new-schema and new-writer/frozen-v1
cases, and reject reports that only a later private schema accepts.

The report is a separate sidecar;
HTML and PDF do not embed it, avoiding a digest cycle while the report binds their bytes. Failed
attempts retain a report when execution reached reporting safely, including CLI runs with an
explicit `--report` destination, but never a `complete` artifact result. The discriminated failed
shape records why a fingerprint or artifact binding is unavailable when failure precedes layout;
it never fabricates a PageMap digest or renderer identity merely to satisfy the schema. Failures
that occur before a valid source/options base exists still use the versioned host error envelope but
do not forge a schema-valid report.

All canonical JSON in this contract uses RFC 8785 JCS over strict UTF-8 with no BOM, duplicate
properties, non-finite numbers, or unpaired surrogates. `pageMapDigest` is plain SHA-256 of the
frozen canonical PageMap bytes; HTML/PDF digests are plain SHA-256 of the exact returned
UTF-8/opaque bytes. Every digest of JSON policy/material is SHA-256 over its ASCII domain tag, one
zero byte, and then its JCS bytes. The exact schema-v1 tags are
`docxodus:layout-options:v1`, `docxodus:runtime-policy:v1`,
`docxodus:font-configuration:v1`, `docxodus:environment-attestation:v1`, and
`docxodus:renderer-fingerprint:v1`; there is no newline or length prefix. Source-package digests
retain #493's plain-byte definition. JavaScript and .NET share golden vectors covering empty
material, property order, Unicode, numeric point values, optional fields, and empty arrays before
#501 is accepted.

## Renderer fingerprint

The renderer fingerprint is a canonical SHA-256 identity over every layout-relevant input:

- Docxodus package/core/WASM and paginator contract versions;
- render-report and PageMap schema versions;
- Playwright-core version plus Chromium product/build, launch/headless flags, operating system,
  architecture, locale, timezone, viewport, device scale, and media settings;
- a canonical layout/materialization-options digest including the resolved title,
  review/comment profiles, `reviewProfileAlreadyApplied`, and every pagination option;
- the configured runtime-policy digest, including effective limits, asset/runtime selection,
  isolation policy, ordered font roots, and timeout;
- the font-configuration digest; and
- sorted requested-to-resolved font family, file identity, and version records.

The source package digest and document version are schema-bound beside the fingerprint. For a
Docxodus-launched browser with verified files and fonts, Node collects the authoritative facts and
passes the completed fingerprint into browser layout as the PageMap token. Browser-only and
unattested injected-browser callers receive a fingerprint over browser-observable facts plus the
explicit `browserObserved` verification level. Attested injected environments are
`callerAttested`, never `nodeVerified`; the report distinguishes observed fields from attested
fields. A caller uses the report's bounded observed/attested facts and font records—not the one-way
fingerprint itself—to provision the same runtime. Recomputing the fingerprint then verifies that
recipe. Any change in a bound input is visible even when output bytes happen to match.

## Supported fidelity

"Supported" means the automated gates below pass and no required resource is unavailable. It does
not mean arbitrary Word content is silently approximated.

| Capability | Release requirement |
|---|---|
| Page geometry | logical page count equals PDF count; each effective PDF MediaBox/CropBox origin and dimension, after inherited attributes, rotation, and `UserUnit`, is within 0.5 pt of its PageMap page |
| Selectable text | profile-visible text is searchable and extracted in predictable story order |
| Links | supported external and internal targets survive HTML/PDF inspection |
| Images | supported embedded raster images decode; failure is reported |
| SVG/charts | supported vector output remains vector and signals readiness; unsupported forms are reported |
| Running stories | headers, footers, footnotes, endnotes, page fields, section ownership, and continuations match the finalized page tree |
| Mixed sections | portrait/landscape, Letter/A4, explicit/section/continuous breaks, and supported columns retain order and physical geometry |
| Revisions/comments | exact shared profile semantics and warnings for unsupported families |
| Fonts | every requested family has an exact resolution or recorded substitution/missing decision |
| Visual fidelity | generated PDFs pass #443's committed corpus ratchet and environment contract |

Explicitly unsupported in schema v1 are active content, macros, OLE activation, embedded video,
external linked images/fonts/stylesheets, arbitrary HTML (`altChunk`), and any converter placeholder
family not promoted by a follow-on issue. EMF, unsupported WMF records, unsupported Office Math, form fields, and other
opaque content remain visible placeholders with warnings when requested; they are never counted as
faithful rendering. Native SVG image parts are not claimed until their current placeholder path is
replaced and covered by readiness/vector tests. Password-protected/encrypted or malformed packages
fail before rendering.

The shared converter normalizes single-page 8-bit RGB(A) TIFF with uncompressed/PackBits
strips to PNG and the bounded placeable WMF rectangle/ellipse subset to static SVG (#1484).
These generated resources pass through the same decode readiness and image diagnostics as
other supported images. The [converter image contract](docx_converter.md#images) lists exact
format coverage and bounds. Generated WMF SVG is admitted as an embedded image resource;
source SVG image parts still use the unsupported path.

Eligible text-only footnote paragraphs continue within the paragraph at deterministic Unicode-safe
boundaries, preserving inline structure, identities, ordering, and PageMap fragments. Structurally
indivisible note content retains the typed clipped-content failure rather than shipping a complete
result with missing text.

Body paragraph fragmentation retains unshifted revision change-bar hosts and their inline revision
metadata on each continuation (#1521). Any inline block, such as an inline text box, moves whole
with the line that holds it (#1735): no fragment boundary enters it, so its story keeps its own
layout. One with positioned, floating or transformed content, a picture or a line break still
keeps its paragraph whole. Fixed-base `wrapNone` drawings stay whole with their source
Range, including drawings after body text; their textbox text does not participate in body line
or widow measurements. Existing anchor placement resolves coordinates after pagination. The
converter marks as an edge picture every square, tight or through picture float placed from its
paragraph's top (a vertical offset of zero or more), whatever its horizontal position (#1736); an
offset one keeps its float to the nearer edge behind its clearance margin. A lowered picture carries
its offset in the float's top margin, and a rectangle's `shape-outside` inset leaves the text above
it unwrapped, so the picture paints that far below its fragment's top and its exclusion follows. Leading
converter-owned edge pictures preserve their float and clearance on the head, using the existing
float-height measurement and page-prefix exclusion paths. The shared layout gate receives the
same admitted carriers as the structural gate; notes, cells and textbox stories retain the prior
leading-only nonwrapping admission. Child images retain the normal inline image safety checks.
A single later edge picture in an ordinary body paragraph also retains its source Range position.
An empty float supplies its wrapping exclusion at the beginning of whichever fragment owns the
picture; every candidate rebuilds that exclusion before measurement. The picture paints at that
fragment's paragraph origin and keeps its existing height budget and page-specific fitting.
Candidates whose wrapping float is displaced by preceding content retry on a fresh page;
a persistent disagreement between the final picture and its exclusion refuses pagination.
Positioned inline ancestors, multiple pictures and other story owners retain their prior handling.
Line/character bases and paragraph-height alignment remain excluded. Source
completeness and clipping checks still apply to both the body and the promoted drawing.

For eligible uniform Latin paragraphs, `word-text.ts` fits lines from resolved font advances
in the declared section band before pagination measures block heights. Legacy compatibility modes
use natural spaces. Modern justified lines choose the least gap strain, with condensation twice
as costly as expansion and a 75% minimum ordinary-space advance. Independent Word captures pin the
mixed-prose transition at a 0.05pt boundary and cover both font sizes, repeated spaces, first-line
indents and final lines. See `TestFiles/JustificationFlow/word-observations.json` for the immutable
input/output hashes and native line inventories.

Fixed-pitch text with kerning disabled uses a nearest-twip cell advance for line selection
and word origins, before any authored character-width scale. This is a bounded implementation
inference from the [issue author's confirmed 65-character Word line](https://github.com/JSv4/Docxodus/issues/1564#issuecomment-6701328774),
not a general Word font-rounding rule. Distinct narrow/wide glyphs must match the space advance;
each measured string must also retain additive cell widths. Proportional text, enabled kerning
and non-additive fallback/shaping keep their unrounded measurements. Glyph outlines remain
unscaled except for authored character scaling; alignment and gap compression use the last
word's raw painted edge. Declared point/pixel widths (or resolved CSS widths) replace client widths only
when they differ by less than one browser layout unit; accumulated arithmetic has only a machine
precision allowance. A real one-twip overflow still wraps. Both replacement and unchanged-line
paths refuse raw unbreakable words wider than their available band.

The same line selector handles plain exact-spaced justified text in compatibility mode 15 or later
(#1524), while keeping HTML paint and the established baseline at 80% of each declared line height.
Only ordinary spaces change advance, per selected line; a naturally fitting final line keeps its
spaces. Each continuation retains the full exact pitch. Admission requires the font's ascent and
descent to fit that line's 80%/20% bands, so overlapping ink keeps the existing inline overflow path.
Hard breaks, tabs, bidi, pictures and columns retain their existing layout; mixed runs take the
HTML-painted line choices described below. Eligibility
is paragraph-local: neighboring rich text, tables, lists, links or different line-spacing rules
do not change an otherwise eligible paragraph's fitting, kerning or paint policy. Exact paragraphs
retain HTML paint; automatic paragraphs retain the vector painter. Comments, textboxes
and frames remain excluded, and table/list/note contents keep HTML paint, while ordinary running-story paragraphs still
qualify. The vector keeps the positioned paint phase of baseline-adjusted HTML runs, preserving
PDF text order around tables and other unprepared content. Graphics, wrapping frames and unsupported
picture flow anywhere in the document keep the vector painter off, because they can change the
available line intervals of neighboring paragraphs. Justified paragraphs still get Word's line
choices there: all their lines but the last fill the band, so a paragraph whose lines are narrower
stands beside a float and is left alone.
`TestFiles/ExactJustificationFlow/word-observations.json` pins the native legacy/modern boundary.

Auto-spacing retains the resolved font height's precision through the spacing multiple. The
shared font-height probe uses the same large-font scale as the vector painter, avoiding the
per-component rounding that a smaller probe retains. `TestFiles/BaselineFlow/word-observations.json`
records native Word baseline distances across fonts, sizes and spacing multiples; the browser
regression checks those distances within each uninterrupted page segment.

When the selected line contents already agree with the measured inline flow, that flow retains
its block geometry in either compatibility mode. The precision fitter replaces those boxes only
when its line choices differ or an authored character-width scale requires owned lines. Vector paint derives word positions from the same resolved advances
in both paths: matching line breaks do not establish that the browser's hinted word advances match
the font. Natural final lines, alignment and repeated ordinary spaces retain their own rules.
Justified paragraphs the precision fitter does not own keep HTML layout and paint but take the
same line choices (#1550): mixed runs, hyperlinks, list items (the marker, its tab and the
indents narrow only the first line, as measured from the first word's position), unscaled text
in fixed-grid table cells, and paragraphs that state no automatic multiple (Word's implicit single
spacing, or a minimum). The selector measures each word across its runs with each run's own
font. A line that fits at natural spacing is already the browser's choice and nothing changes.
When Word condenses a line, that line's text segments are wrapped in
`[data-docx-condensed-line]` spans whose negative `word-spacing` removes exactly the overflow the
browser measures for the line unwrapped (plus 1/16 px); the browser still justifies it, so glyphs,
run elements and source text are untouched. The change commits only if every resulting line
matches Word's inventory, and is otherwise undone.

Tracked changes, comment anchors, note references, raised text, letter spacing and capitals inside
the paragraph only change the advance of their own words, and an inline element's margins, borders and
padding count with the word they touch. Text before the last tab or inline box at
the paragraph's start (a typed number, for example) only narrows the first line, unless it holds a
space, which justification would stretch too. A word with a hyphen or a dash is split where the
browser can break it, found by laying the paragraphs out once without any width. Paragraphs in
several columns take the width of one column, and footnote paragraphs go through the same step on
every measured and final copy of their note, so all copies have the same lines.

Page and style-reference fields, tabs, pictures and breaks after the first word, character scaling,
word spacing, right-to-left and East Asian text retain the existing flow; left-aligned text and
compatibility modes below 15 without `w:wpJustification` never condense.

The converter retains resolved `w:w` percentages as `--docx-character-scale`, including an explicit
100% reset of inherited formatting. For plain automatically spaced body paragraphs, resolved fixed-width cells and running
headers/footers and eligible footnotes, the existing line fitter scales advances and spaces before choosing breaks.
Running stories prepare after their section width resolves; each final header/footer band
owns its picture-dependent word positioning, so body graphics cannot remove justification. Its line boxes and vector glyphs
apply the same horizontal scale without changing font size, vertical metrics or paragraph origins.
Preparation commits only after the complete line layout succeeds. Unsupported break controls,
overwide words, exact spacing, mixed runs, unresolved table widths, endnotes, pictures and columns retain
their existing policy; those additional owners are outside the original #1564 closure criteria.

Footnotes prepare in the attached measurement and final page bands, including packed notes and
continued fragments. A source paragraph must be a plain block before splitting; losing a reference,
link or differently styled run from its tail cannot make the tail newly eligible. A graphic or frame
anywhere in the note registry, including separator stories, retains the existing shared note flow.
Prepared clones carry their fitted width and original run/line-height styles. Same-width copies keep
their line boxes and fragment trims; a changed width reconstructs and fits the remaining text while
preserving continuation-owned margins and indentation. A previously fitted paragraph that cannot
retain its scale at the new width refuses export with `pagination_failure`. Unscaled and initially
unsupported paragraphs retain their prior layout. Body, header, footer and note bands each accumulate
their own fractional line-height rounding; unrelated body paragraphs cannot displace a running story.

Manual `w:fitText` widths use a measured inline region before pagination. The converter identifies
contiguous source runs with the same ID (an omitted ID is Word's zero), including differently
formatted runs, and preserves their group size so a missing or separately wrapped piece cannot
receive the entire target width. Content-control boundaries survive source simplification;
opposite-direction exclusions use the resolved run and paragraph properties. Plain Latin groups retain their original run elements inside an
inline carrier whose advance is the requested width; only the inner box scales horizontally.
Character spacing is ignored as Word specifies. The paginator recognizes this validated carrier as
one atom, so surrounding prose can continue across pages without bisecting or duplicating it.
Incomplete groups, conflicting widths, fields, complex descendants, non-Latin text and interacting character
percentage scales retain their existing rendering. The original single-word 100pt case and a 20pt
compression control follow the documented width contract; they do not establish Word's treatment
of oversized regions or its exact-fit rounding threshold.

Mixed Latin body paragraphs, in any alignment, use `prepareMixedLineHeights` before resolving
uniform natural heights, for automatic multiples of at least one and minimum line spacing.
Browser text ranges determine each visual line without changing its horizontal layout.
One empty metric box after each line's final word reserves its maximum ascent plus maximum descent;
minimum spacing adds its surplus above the baseline once per line, and automatic spacing adds its surplus below
the baseline. A generated list marker only raises its first line's ascent: desktop Word adds
neither its descent nor a multiple of it, so an automatic multiple applies to the text's own
height. A bullet mapped from Symbol or Wingdings carries the converter's empty
`data-docx-glyph-ascent` box, as tall as the replaced font's ascent, which counts as the
marker's ascent (#1567). Converter line breaks stay in their runs; the direction mark after a break sizes a line
only when the line holds nothing else, so an empty line made by `w:br` takes the break's font and
a break ending a line of text does not size it. The shared paginator uses
these boundaries for continuations, retaining minimum heights and trimming only trailing automatic
surplus. Width changes remove old metric boxes and reconstruct the lines from the retained source.
Custom positioning, fields, notes, tables, columns, float-dependent flow and exact/grid spacing
retain their existing policies. The original Word PDFs in
`TestFiles/LineSpacingWord` confirm surplus below for the mixed 16/9pt1.15 case and surplus above
for the 16pt minimum on 10pt text. Uniform enlarged minima use the final baseline probe to place
the text at the resolved height minus its natural descent, without changing pagination geometry.
This measured Word behavior differs from the Open XML documentation's centered-leading wording;
it is a compatibility observation, not a restatement of that specification. Mixed minimum transitions and continuations have public PDF regressions. Desktop Word 2024
prints of the #1565 fixtures confirm the marker, break and alignment rules; their measured steps
are in `docs/ooxml_corner_cases.md` and `npm/tests/export-line-content-height.spec.ts`.

The browser's font-unit boundary is not a complete Word fitting contract. In #1564 the author
[confirmed that Word fits the 65-character Liberation Mono prefix into 468pt](https://github.com/JSv4/Docxodus/issues/1564#issuecomment-6701328774),
although its raw advances total 468.076pt. Current export still wraps the final word. The separate
128-character browser control does not resolve this discrepancy; discriminating Word measurements
are needed before choosing a general rounding or tolerance rule.

Private line boxes preserve the original text and permit page splits only between complete lines;
they introduce no synthetic source characters. Vector paint then positions words with those font
advances, justifies non-final fragments, and retains natural spacing on a fitting final line.
Pictures, columns, nonbreaking controls and rich runs retain their existing layout paths. These
bounded observations do not claim identical native font outlines, hinting or arbitrary Word raster
parity; the original paired PDFs and historical fidelity scores remain evidence rather than being
rewritten around the new renderer.

Package preflight, raw source identity, revision/comment/media inventory, safety findings, and ZIP
resource ceilings reuse #493's `PackageManifestGenerator` contract through its WASM surface. The
export path does not add a second partial ZIP inspector. The export stack remains rebased on the
hardened #493 contract and proves its algorithm-labelled digests plus decimal-string ZIP64 sizes at
the #501 acceptance boundary; code written against the former numeric entry-size shape cannot land.

## Follow-on reconciliation

| Issue / PR | Contract contribution |
|---|---|
| #438 / #501 | isolated final page-tree materialization, offline serializer, complete v1 browser types/schema/docs/tests |
| #439 / #502 | `@docxodus/export`, CLI, local runtime serving, bundle/PDF bytes and typed failures |
| #440 / #503 | mixed-section effective PDF-box and sequencing proof |
| #489 / #504 | lossless mid-paragraph footnote continuation and complete note text/PageMap coverage |
| #441 / #505 | phased readiness barrier, quiet interval, cancellation, delayed-resource tests |
| #442 / #506 | font directories/resolver, license policy, resolution evidence, fingerprint integration |
| #443 / #507 | generated-PDF raster/text/link ratchet and reproducibility documentation |
| #444 / #508 | shared final/original/markup and hidden/inline/endnotes/margin profiles |
| #465 / delivery PR (drafted as #499, closed) | consume #439's exact batch session through the delivery seam |

These remain separate PRs, but their acceptance order preserves the contract rather than merely the
current branch stack. #501 freezes the complete schema-v1 shapes used through #508 (or uses an
explicit draft ID until that is true). #507 may add the ratchet earlier, but it is not the release
gate until #508 has landed and the release candidate reruns every advertised review/comment profile,
including `original` and already-applied final/original sources. No published v1 may advertise a
profile that returns `unsupported_runtime` in its supported release runtime.

The #465 delivery PR is accepted only after it exposes the bundle-level `RenderBatchesAsync` seam above, validates
both group-context digests, represents an unsafe .NET document version as the closed
`document_version_unrepresentable` reason, and preserves the structured diagnostic envelope. It may
not loop the legacy `RenderAsync` API or use cross-call cache state. The #501--#508 stack remains
rebased on hardened #493, and each PR validates the frozen writer/schema pair before the next PR
extends behavior.
