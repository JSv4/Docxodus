#!/usr/bin/env node
import { open, realpath, stat } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import {
  DEFAULT_EXPORT_RESOURCE_LIMITS,
  DocxodusExportError,
  renderDocxFile,
  type CommentProfile,
  type ExportResourceLimits,
  type FontLicenseAttestation,
  type NodeExportOptions,
  type RenderEnvironmentAttestation,
  type ReviewProfile,
} from "./index.js";
import { canonicalJsonBytes } from "./canonical.js";
import { checkExportEnvironment } from "./environment.js";
import { humanDiagnostic } from "./diagnostics.js";
import { writeDiagnosticNoReplace } from "./files.js";
import { decodeStrictUtf8, strictJsonParse } from "./strict-json.js";
import { inspectCommonFonts } from "./fonts/doctor.js";

const MAX_CONFIGURATION_BYTES = 1_048_576;

const HELP = `Usage:
  docxodus convert <input.docx> --to <html|pdf> --output <path>
    --review-profile <final|original|markup> --comments <hidden|inline|endnotes|margin>
  docxodus doctor [--browser-executable <path>]
    Preflight this host: non-root, unprivileged user namespaces, browser resolution.
    Exit 0 when exports are expected to launch; 1 with remediation guidance otherwise.

Options:
  --markup-presentation <docxodus|word>
                                     How --review-profile markup draws tracked changes
                                     (default docxodus; word = Word's All Markup style)
  --hide-formatting-changes           Hide formatting annotations; retain current formatting
  --hide-insertions-and-deletions     Display current text without revision annotations
  --hide-comments                    Hide comments independently of their placement
  --comment-column-placement <margin|balloons>
                                     Where margin comments go (default margin; balloons =
                                     Word's All Markup print layout, with formatting balloons)
  --balloon-overflow <truncate|appendix>
                                     With balloons, where the rest of a cut-short comment goes
                                     (default truncate: nowhere, as Word's Save as PDF; appendix:
                                     in full after the last page, as Word's Print to PDF)
  --markup-mode <mixed|inline>       With balloons, Word's balloon setting (default mixed: Show
                                     Only Comments and Formatting in Balloons; inline: Show All
                                     Revisions Inline, comments only)
  --document-version <integer>       Immutable source version (default: 0)
  --expected-source-digest <sha256>  Required source digest
  --unsupported-content <warn|strict>
  --strict-fonts
  --timeout <milliseconds>
  --browser-executable <path>        Or DOCXODUS_CHROMIUM_PATH
  --font-directory <path>            Repeatable; verified font sources
  --use-local-fonts                  Search installed fonts lazily (opt-in)
  --font-license-attestations <path>
  --environment-attestation <path>
  --limit <name=integer>              Repeatable; values may only lower defaults
  --title <text>
  --report <path>
  --page-map <path>
`;

function integer(value: string | undefined, label: string): number | undefined {
  if (value === undefined) return undefined;
  if (!/^(?:0|[1-9][0-9]*)$/.test(value)) {
    throw new Error(`${label} must be a non-negative integer.`);
  }
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) throw new Error(`${label} exceeds JavaScript's safe range.`);
  return parsed;
}

function oneOf<T extends string>(
  value: string | undefined,
  allowed: readonly T[],
  label: string,
): T {
  if (!value || !allowed.includes(value as T)) {
    throw new Error(`${label} must be one of: ${allowed.join(", ")}.`);
  }
  return value as T;
}

function parseLimits(values: string[] | undefined): Partial<ExportResourceLimits> | undefined {
  if (!values || values.length === 0) return undefined;
  const result: Partial<ExportResourceLimits> = {};
  const keys = new Set(Object.keys(DEFAULT_EXPORT_RESOURCE_LIMITS) as Array<keyof ExportResourceLimits>);
  for (const expression of values) {
    const match = /^([^=]+)=([1-9][0-9]*)$/.exec(expression);
    if (!match) throw new Error(`--limit must use name=positive-integer: ${expression}`);
    const key = match[1] as keyof ExportResourceLimits;
    if (!keys.has(key)) throw new Error(`Unknown --limit key: ${match[1]}`);
    if (result[key] !== undefined) throw new Error(`Duplicate --limit key: ${key}`);
    const value = Number(match[2]);
    if (!Number.isSafeInteger(value)) throw new Error(`--limit ${key} exceeds the safe integer range.`);
    result[key] = value;
  }
  return result;
}

async function readJson<T>(path: string | undefined, label: string): Promise<T | undefined> {
  if (!path) return undefined;
  const absolutePath = resolve(path);
  let handle: Awaited<ReturnType<typeof open>> | undefined;
  try {
    handle = await open(absolutePath, "r");
    const realPathBefore = await realpath(absolutePath);
    const before = await handle.stat({ bigint: true });
    if (!before.isFile()) throw new Error("the path is not a regular file");
    if (before.size > BigInt(MAX_CONFIGURATION_BYTES)) {
      throw new Error(`the file exceeds ${MAX_CONFIGURATION_BYTES} bytes`);
    }
    const length = Number(before.size);
    const bytes = Buffer.allocUnsafe(length);
    let offset = 0;
    while (offset < length) {
      const { bytesRead } = await handle.read(bytes, offset, length - offset, offset);
      if (bytesRead === 0) break;
      offset += bytesRead;
    }
    const probe = Buffer.allocUnsafe(1);
    const extra = await handle.read(probe, 0, 1, offset);
    const after = await handle.stat({ bigint: true });
    const pathAfter = await stat(absolutePath, { bigint: true });
    const realPathAfter = await realpath(absolutePath);
    if (offset !== length || extra.bytesRead !== 0
      || before.dev !== after.dev || before.ino !== after.ino
      || before.size !== after.size || before.mtimeNs !== after.mtimeNs
      || before.ctimeNs !== after.ctimeNs
      || after.dev !== pathAfter.dev || after.ino !== pathAfter.ino
      || after.size !== pathAfter.size || after.mtimeNs !== pathAfter.mtimeNs
      || after.ctimeNs !== pathAfter.ctimeNs
      || realPathBefore !== realPathAfter) {
      throw new Error("the file changed while it was being read");
    }
    return strictJsonParse(decodeStrictUtf8(bytes, label)) as T;
  } catch (cause) {
    throw new Error(`${label} is not readable JSON: ${cause instanceof Error ? cause.message : cause}`);
  } finally {
    await handle?.close().catch(() => undefined);
  }
}

export async function runCli(argv: readonly string[]): Promise<number> {
  let reportPath: string | undefined;
  let signalExitCode: number | undefined;
  const controller = new AbortController();
  const onInterrupt = (): void => {
    signalExitCode ??= 130;
    controller.abort();
  };
  const onTerminate = (): void => {
    signalExitCode ??= 143;
    controller.abort();
  };
  try {
    const parsed = parseArgs({
      args: [...argv],
      allowPositionals: true,
      strict: true,
      options: {
        to: { type: "string" },
        output: { type: "string", short: "o" },
        "review-profile": { type: "string" },
        "markup-presentation": { type: "string" },
        "hide-formatting-changes": { type: "boolean" },
        "hide-insertions-and-deletions": { type: "boolean" },
        "hide-comments": { type: "boolean" },
        "comment-column-placement": { type: "string" },
        "balloon-overflow": { type: "string" },
        "markup-mode": { type: "string" },
        comments: { type: "string" },
        "document-version": { type: "string" },
        "expected-source-digest": { type: "string" },
        "unsupported-content": { type: "string" },
        "strict-fonts": { type: "boolean", default: false },
        timeout: { type: "string" },
        "browser-executable": { type: "string" },
        "font-directory": { type: "string", multiple: true },
        "use-local-fonts": { type: "boolean", default: false },
        "font-license-attestations": { type: "string" },
        "environment-attestation": { type: "string" },
        limit: { type: "string", multiple: true },
        title: { type: "string" },
        report: { type: "string" },
        "page-map": { type: "string" },
        help: { type: "boolean", short: "h", default: false },
      },
    });
    if (parsed.values.help) {
      process.stderr.write(HELP);
      return 0;
    }
    if (parsed.positionals[0] === "doctor" && parsed.positionals.length === 1) {
      // Deployment preflight (issue #595): judge the host before its first conversion.
      const report = await checkExportEnvironment({
        browserExecutablePath: parsed.values["browser-executable"]
          ?? process.env.DOCXODUS_CHROMIUM_PATH ?? undefined,
      });
      for (const finding of report.findings) {
        process.stderr.write(
          `${finding.severity === "fatal" ? "FAIL" : "note"} ${finding.code}: `
          + `${finding.message}\n  ${finding.remediation}\n`,
        );
      }
      process.stderr.write(report.ok
        ? "ok: this host is expected to launch the sandboxed export browser.\n"
        : "not ok: fix the FAIL findings above before serving conversions.\n");
      const fonts = await inspectCommonFonts(parsed.values["font-directory"], {
        warn: warning => process.stderr.write(`note: ${warning.message}\n`),
      });
      for (const font of fonts) process.stderr.write(`font ${font.requestedFamily}: `
        + (font.status === "resolved" ? "present"
          : font.status === "substituted" ? `substituted by ${font.resolvedFamily}`
          : "missing; browser generic fallback") + "\n");
      return report.ok ? 0 : 1;
    }
    if (parsed.positionals.length !== 2 || parsed.positionals[0] !== "convert") {
      throw new Error("Expected `docxodus convert <input.docx>` or `docxodus doctor`.\n\n" + HELP);
    }
    const inputPath = parsed.positionals[1];
    const target = oneOf(parsed.values.to, ["html", "pdf"] as const, "--to");
    const outputPath = parsed.values.output;
    if (!outputPath) throw new Error("--output is required.");
    const reviewProfile = oneOf<ReviewProfile>(
      parsed.values["review-profile"],
      ["final", "original", "markup"],
      "--review-profile",
    );
    const commentProfile = oneOf<CommentProfile>(
      parsed.values.comments,
      ["hidden", "inline", "endnotes", "margin"],
      "--comments",
    );
    reportPath = parsed.values.report;
    const fontLicenseAttestations = await readJson<FontLicenseAttestation[]>(
      parsed.values["font-license-attestations"],
      "--font-license-attestations",
    );
    const environmentAttestation = await readJson<RenderEnvironmentAttestation>(
      parsed.values["environment-attestation"],
      "--environment-attestation",
    );
    const timeoutMs = integer(parsed.values.timeout, "--timeout");
    if (timeoutMs === 0) throw new Error("--timeout must be positive.");
    const configuredExecutable = process.env.DOCXODUS_CHROMIUM_PATH;
    if (parsed.values["browser-executable"] !== undefined
      && configuredExecutable !== undefined
      && resolve(parsed.values["browser-executable"]) !== resolve(configuredExecutable)) {
      throw new Error(
        "--browser-executable conflicts with DOCXODUS_CHROMIUM_PATH; provide one identical absolute runtime path.",
      );
    }
    const options: NodeExportOptions = {
      reviewProfile,
      ...(parsed.values["markup-presentation"] === undefined ? {} : {
        markupPresentation: oneOf(parsed.values["markup-presentation"], ["docxodus", "word"] as const,
          "--markup-presentation"),
      }),
      commentProfile,
      markupVisibility: {
        ...(parsed.values["hide-formatting-changes"] ? { formatting: false } : {}),
        ...(parsed.values["hide-insertions-and-deletions"] ? { insertionsAndDeletions: false } : {}),
        ...(parsed.values["hide-comments"] ? { comments: false } : {}),
      },
      ...(parsed.values["comment-column-placement"] === undefined ? {} : {
        commentColumnPlacement: oneOf(parsed.values["comment-column-placement"], ["margin", "balloons"] as const,
          "--comment-column-placement"),
      }),
      ...(parsed.values["balloon-overflow"] === undefined ? {} : {
        balloonOverflow: oneOf(parsed.values["balloon-overflow"], ["truncate", "appendix"] as const, "--balloon-overflow"),
      }),
      ...(parsed.values["markup-mode"] === undefined ? {} : {
        markupMode: oneOf(parsed.values["markup-mode"], ["mixed", "inline"] as const, "--markup-mode"),
      }),
      documentVersion: integer(parsed.values["document-version"], "--document-version"),
      expectedSourceDigest: parsed.values["expected-source-digest"],
      unsupportedContent: parsed.values["unsupported-content"] === undefined
        ? undefined
        : oneOf(parsed.values["unsupported-content"], ["warn", "strict"] as const,
          "--unsupported-content"),
      strictFonts: parsed.values["strict-fonts"],
      timeoutMs,
      browserExecutablePath: parsed.values["browser-executable"]
        ?? configuredExecutable,
      fontDirectories: parsed.values["font-directory"],
      fontSources: parsed.values["use-local-fonts"] ? ["local"] : [],
      fontLicenseAttestations,
      environmentAttestation,
      limits: parseLimits(parsed.values.limit),
      title: parsed.values.title,
      signal: controller.signal,
    };
    process.once("SIGINT", onInterrupt);
    process.once("SIGTERM", onTerminate);
    let result;
    try {
      result = await renderDocxFile(inputPath, {
        ...(target === "pdf" ? { pdfPath: outputPath } : { htmlPath: outputPath }),
        reportPath,
        pageMapPath: parsed.values["page-map"],
      }, options);
    } finally {
      process.removeListener("SIGINT", onInterrupt);
      process.removeListener("SIGTERM", onTerminate);
    }
    process.stderr.write(
      `Rendered ${result.pageCount} page${result.pageCount === 1 ? "" : "s"}; `
      + `fingerprint ${result.rendererFingerprint}.\n`,
    );
    if (!parsed.values["use-local-fonts"] && result.renderReport.fonts.some(font =>
      font.status === "substituted" || font.status === "missing" || font.status === "unverified")) {
      process.stderr.write("Font fallback was used. Try --use-local-fonts to search this machine for exact installed faces.\n");
    }
    for (const warning of result.renderReport.warnings) {
      if (warning.code === "page_content_clipped" || warning.code === "source_content_unplaced") {
        process.stderr.write(`Warning: ${warning.message}\n`);
      }
    }
    return 0;
  } catch (error) {
    if (reportPath && error instanceof DocxodusExportError && error.report) {
      try {
        await writeDiagnosticNoReplace(reportPath, canonicalJsonBytes(error.report));
      } catch (reportError) {
        process.stderr.write(`Failed to preserve render report: ${humanDiagnostic(reportError)}\n`);
      }
    }
    process.stderr.write(`${humanDiagnostic(error)}\n`);
    return signalExitCode ?? (error instanceof DocxodusExportError ? 1 : 2);
  }
}

// npm launches the CLI through node_modules/.bin, which is a symlink on POSIX.
// Imports from eval/stdin can instead put a non-file argument in argv[1].
const entryPath = process.argv[1]
  ? await realpath(process.argv[1]).catch(() => undefined)
  : undefined;
if (entryPath === fileURLToPath(import.meta.url)) {
  process.exitCode = await runCli(process.argv.slice(2));
}
