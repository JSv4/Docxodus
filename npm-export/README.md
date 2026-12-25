# @docxodus/export

Supported Node.js and command-line export of DOCX files to standalone paginated HTML and PDF.
The package launches pinned Chromium around the public `docxodus/export-browser` materializer; it
does not contain a second converter or pagination engine.

## Install

Install matching package versions. The companion installs its tested Chromium revision during
deployment and never downloads a browser while converting a document.

```console
npm install docxodus@9.9.0 @docxodus/export@9.9.0
```

Node.js 22.13 or newer is required. Environments that omit the bundled browser can pass an explicit
`browserExecutablePath`; the CLI also reads `DOCXODUS_CHROMIUM_PATH`. No PATH-wide browser guessing
occurs.

## Deployment requirements

The export never launches Chromium without its OS sandbox (`--no-sandbox` is refused by design),
which imposes two host requirements that most container and CI defaults violate:

1. **Run as a non-root user.** Chromium's sandbox refuses root outright, so a root-run container
   fails at the first conversion even where user namespaces are fully enabled. In Docker set a
   non-root `USER`; in Kubernetes use `securityContext.runAsNonRoot` / `runAsUser`.
2. **Permit unprivileged user namespaces.** Ubuntu 23.10 and later restrict them through AppArmor
   by default (`sysctl -w kernel.apparmor_restrict_unprivileged_userns=0` permits them; verify with
   `unshare --user --map-root-user true`). In containers, the seccomp profile must permit `clone`
   with `CLONE_NEWUSER`, and the user-namespace path must not be dropped via `--cap-drop`.

Verify a host **before** its first user-facing conversion with the exported preflight or the CLI:

```js
import { checkExportEnvironment } from "@docxodus/export";
const { ok, findings } = await checkExportEnvironment();
if (!ok) throw new Error(findings.map((f) => `${f.code}: ${f.remediation}`).join("\n"));
```

```console
npx docxodus doctor        # exit 0 when exports are expected to launch; findings otherwise
```

The probe checks the effective user, the user-namespace path (`unshare` no-op), and browser
executable resolution; it launches nothing and modifies nothing.

## Node API

```js
import { readFile, writeFile } from "node:fs/promises";
import { convertDocxToPdf } from "@docxodus/export";

const source = new Uint8Array(await readFile("contract.docx"));
const result = await convertDocxToPdf(source, {
  reviewProfile: "final",
  commentProfile: "endnotes",
  documentVersion: 12,
  timeoutMs: 120_000,
});

await writeFile("contract.pdf", result.pdf);
console.log(result.pageCount, result.pageMap, result.renderReport);
```

`renderDocxArtifacts()` produces HTML and PDF from one browser materialization. The file API adds
stable source reads and a staged no-replace publication transaction. All payloads are fsynced
before the first destination becomes visible; a later commit failure rolls back every destination
that is still owned and unmodified, and reports any path that could not safely be rolled back:

```js
import { renderDocxFile } from "@docxodus/export";

await renderDocxFile("contract.docx", {
  pdfPath: "contract.pdf",
  pageMapPath: "contract.pages.json",
  reportPath: "contract.render.json",
}, {
  reviewProfile: "markup",
  commentProfile: "margin",
});
```

The browser and Node export APIs accept `additionalCss` to append stylesheet text before pagination,
for example `additionalCss: "p > span { color: red !important; }"`. Nonempty CSS is recorded in
`renderReport.options.additionalCss` and changes the layout digest. Empty or omitted CSS retains
the default report and layout identity. The framed host accepts the same batch option. CSS can
change pagination; document resources still follow the exporter's closed resource policy.

Caller `Uint8Array` values are synchronously copied. A caller-supplied Playwright Chromium
`Browser` remains caller-owned; Docxodus closes only the fresh context it creates. Every runtime
asset is length/hash checked against the public manifest and served at a routed `.invalid` origin.
Any request outside that closed graph fails the operation.

PDF printing reopens the finalized snapshot in a second script-disabled isolated context, enables
backgrounds, uses CSS page sizes, applies zero browser margins, preserves DOM text/links/vector
content, and verifies the exact PageMap plus every page's effective inherited MediaBox/CropBox,
rotation, and `UserUnit` with a real PDF parser. Reports record the exact PDF SHA-256 and Chromium's
volatile metadata; PDF byte identity is intentionally not claimed across runs. Mixed
portrait/landscape and Letter/A4 sections retain their per-page CSS size; screen zoom/transforms
and their compensation margins are removed by the print contract and cannot change physical PDF
geometry or content placement.

## CLI

Profiles are explicit:

```console
docxodus convert contract.docx --to pdf --output contract.pdf \
  --review-profile final --comments endnotes \
  --timeout 120000 --report contract.render.json \
  --page-map contract.pages.json
```

`--review-profile markup --markup-presentation word` draws tracked changes the way Word prints
All Markup: per-author colours, underline and strikethrough only, no fills or pilcrows, and
left-margin change bars (the API option is `markupPresentation: "word"`). Additional flags include
`--document-version`, `--expected-source-digest`, `--title`,
`--unsupported-content`, `--strict-fonts`, `--browser-executable`, repeatable `--limit
name=integer`, repeatable `--font-directory`, `--font-license-attestations`, and
`--environment-attestation`. Artifact bytes are never written to stdout. Existing destinations,
input aliases, and duplicate destinations are rejected; the CLI never overwrites a file.

A block that no page can hold, or that the layout shows no part of, does not stop the export. The
report names it in a `page_content_clipped` or `source_content_unplaced` warning, the CLI prints
the warning, and the output is incomplete there. `--unsupported-content strict` refuses such a
document instead.

## Runtime boundaries

- Repeatable `--font-directory` (API: `fontDirectories`) supplies verified fonts: each file is
  discovered, licence-checked, hashed, and matched inside the sandboxed page through a resolver
  binding — font bytes cross the boundary, filesystem paths never do. The render report records
  every requested family's resolution (`resolved`, `substituted`, `missing`, `load_failed`) with
  file digests, and `strictFonts` turns unresolved or unverified families into failures. Without
  font directories the render falls back to browser-observed fonts, reported honestly as
  unverified. See "Reproducible font configuration" below.
- All three review profiles (`final`, `original`, `markup`) are supported; `final` and `original`
  derive their projection out-of-place and never mutate the source bytes.
- Generated PDFs are covered by the same visual-fidelity ratchet as the HTML renderer.
- Chromium keeps its process sandbox, so the render host must not run the export as root and has
  to permit unprivileged user namespaces — see "Deployment requirements" above, and
  `checkExportEnvironment()` / `docxodus doctor` for the boot-time preflight. A launch that fails
  this way is reported as its own condition (root-aware) rather than as a suspect executable.

Failures are `DocxodusExportError` objects with stable code, phase, remediation, safe detail, and a
structured failed report when materialization had begun. The CLI additionally writes the underlying
cause chain to stderr, which is where a Chromium launch diagnostic becomes readable.

## Reproducible font configuration

Layout depends on fonts, so a reproducible render pins them. The supported configuration is the
license-safe substitute set below (the shared contract in `docxodus`'s `font-contract` module). The
visual-parity gates run under its first rows; `npm/tests/visual-parity/README.md` says why:

| Declared family | Substitute | Debian package | Metric-compatible |
|---|---|---|---|
| Calibri | Carlito | fonts-crosextra-carlito | yes |
| Calibri Light | Carlito | fonts-crosextra-carlito | no — documented approximation |
| Cambria | Caladea | fonts-crosextra-caladea | yes |
| Times New Roman, Times | Liberation Serif | fonts-liberation2 | yes |
| Arial, Helvetica | Liberation Sans | fonts-liberation2 | yes |
| Courier New, Courier | Liberation Mono | fonts-liberation2 | yes |
| Aptos, Aptos Display, Aptos Narrow, Tahoma, Trebuchet MS | Liberation Sans, scaled | fonts-liberation2 | no |
| Aptos Serif / Aptos Mono | Liberation Serif, scaled / Liberation Mono | fonts-liberation2 | no |

These families have a closer free substitute, which is used when its directory is configured or
local fonts are on:

| Declared family | First choice | Otherwise |
|---|---|---|
| Arial Narrow | Liberation Sans Narrow (metric-compatible) | Liberation Sans, scaled |
| Georgia | Gelasio (metric-compatible) | Caladea, scaled |
| Segoe UI | Selawik (metric-compatible) | Carlito, scaled |
| Century Gothic | URW Gothic | Carlito, scaled |
| Verdana | DejaVu Sans | Liberation Sans, scaled |
| Palatino Linotype, Bookman Old Style, Century Schoolbook | P052, URW Bookman, C059 (metric-compatible) | the generic family |
| Book Antiqua | P052 | the generic family |

A substitute keeps the declared font's line height where the two differ. A *scaled* substitute is also
sized so that average English text is as wide as in the declared font. Single lines can still break
elsewhere, and a paragraph that gets a line more or less moves what follows it.

An alternate that the document's font table names for a missing font (`w:altName`) is tried after the
metric-compatible faces and before the other substitutes above.

Install the packages and hand the exporter their directories:

```console
apt-get install fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation2
docxodus convert contract.docx --to pdf --output contract.pdf \
  --font-directory /usr/share/fonts/truetype/crosextra \
  --font-directory /usr/share/fonts/truetype/liberation
```

The render report then records each family's resolution with the exact file SHA-256, and the
renderer fingerprint binds the Chromium identity to the font-resolution digest, so two hosts
running this configuration produce comparable fingerprints. TTF and OTF files are admitted on
their embedded licensing flags alone; WOFF and WOFF2 files additionally require an explicit
embedding attestation (`--font-license-attestations`). A font whose embedded license forbids
embedding is never used — the export fails rather than silently substituting.

For fonts installed on the current machine, opt in with `fontSources: ["local"]` in
the Node options or `--use-local-fonts` on `docxodus convert`. The default stays off.
An exact configured family wins, followed by an exact local family, the existing
substitution table, then generic fallback. Matching uses normalized complete family
names, not filename guesses or partial names.

Local discovery checks Linux's `~/.local/share/fonts`, `~/.fonts`,
`/usr/local/share/fonts` and `/usr/share/fonts`; macOS's user/system Fonts folders
and Word's `Contents/Resources/{DFonts,Fonts}` under `/Applications` and
`~/Applications`; and Windows's `%WINDIR%\Fonts`, per-user Windows Fonts folder,
and `%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts`. It reads bounded name/face
metadata first. Only matching candidates are fully read and hashed; unused local
files do not consume `fontFiles`. Directory-entry and byte limits still apply.

TTC/OTC faces are extracted in memory with standalone checksums, including mixed
TrueType/CFF collections. Explicit directory attestations bind the collection's
original SHA-256; reports bind each extracted face's bytes. Local discovery accepts
static TTF/OTF/TTC/OTC fonts and follows aliases only within known font roots.

Unreadable, restricted, ambiguous or unsafe local candidates are skipped with a
`local_font_skipped` warning naming the family and reason. `strictFonts` makes a
skipped candidate an error. Rejected named faces are removed from the browser's
fallback stack. Generic fallback remains unverified. Local preview-and-print
fonts are PDF-only; no-subsetting fonts are HTML-only; restricted or bitmap-only
embedding is never admitted. Nothing is installed or copied to another font
directory. Permitted bytes reach only the selected document output.

Fonts the DOCX embeds (`w:embedRegular`, `w:embedBold`, `w:embedItalic`,
`w:embedBoldItalic`) are de-obfuscated with their `w:fontKey` and used for that
document, after an explicit directory or installed local font of the same
family, as Word does, and before substitution. The same embedding-rights rules
and limits apply. A corrupt, wrongly keyed or restricted embedding is skipped
with a `document_font_skipped` warning; reports record used faces with
`source: "document"`.

Reports identify selected local faces as `source: "local"`, with family, version,
SHA-256 and license evidence. These fields enter the renderer fingerprint; paths
are omitted. `docxodus doctor` checks regular faces for common Word families using
the same PDF embedding policy and lists exact matches, substitutions and missing
families. The CLI suggests local search when conversion used fallback without it.

## Framed host

`docxodus-export-host` is the non-shell integration boundary used by delivery adapters. Protocol v1
is a bounded frame sequence:

1. A strict UTF-8 JSON control frame (four-byte unsigned big-endian byte length) declares unique
   sources as `{ id, byteLength, sha256, mediaType }` and batches as
   `{ id, sourceId, artifactRequestIds, options }`.
2. One exact-length raw DOCX frame follows for each source, in declaration order. Sources reused by
   several batches cross the pipe once. Digest, length, ids, counts, aggregate bytes, canonical
   ordering, unknown fields, duplicate JSON properties, and trailing input are verified before a
   browser starts.
3. A successful response begins with a bounded control frame containing keyed batch metadata and
   digest/length/media-type artifact descriptors, followed by raw HTML, PDF, PageMap, and report
   frames in descriptor order. Canonical JSON artifacts contain no newline or frame prefix.

Any batch or cleanup failure makes the logical request fatal; earlier successful payloads are not
returned as nominal artifacts. A safely retained failed report may follow only as a declared
diagnostic artifact. One host-owned Chromium browser is reused while every batch receives a fresh
isolated materialization context and a separate PDF context. Executable and font-directory
authority is process-owned: a deployment may set `DOCXODUS_CHROMIUM_PATH`, but a framed request
cannot select a local executable or filesystem directory.
