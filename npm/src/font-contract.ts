/**
 * Browser-portable font substitution policy shared by production export and
 * the visual-parity harness. Keep filesystem and fontconfig probes out of this
 * module so `docxodus/export-browser` remains safe to bundle for browsers.
 */

export const FONT_SUBSTITUTION_CONTRACT_VERSION = 1 as const;
export const FONT_RESOLVER_SCHEMA_VERSION = 1 as const;
export const FONT_RESOLVER_CONTRACT_ID = "https://docxodus.dev/contracts/font-resolver/v1" as const;

/** A font's own line box, in ems: what its `hhea` table gives as ascender, descender and line gap. */
export interface FontLineMetrics {
  ascent: number;
  descent: number;
  lineGap: number;
}

export interface FontSubstitutionEntry {
  /** Family declared by the source document. A family may be listed again with its next choice. */
  family: string;
  /** License-safe configured family selected when an exact family is absent. */
  substitute: string;
  /** Whether the substitute is designed to preserve the source family's metrics. */
  metricCompatible: boolean;
  /**
   * The declared family's line box, listed where the substitute's differs. Word spaces lines by the
   * font's own box, so text set in the substitute keeps the declared family's line height.
   */
  lineMetrics?: Readonly<FontLineMetrics>;
  /**
   * Scales a substitute with other letter widths so average text is as wide as the family's own.
   * It scales the face's own line box too, so it always comes with `lineMetrics`.
   */
  widthScale?: number;
}

/** NFC and whitespace normalization used before deterministic family matching. */
export function normalizeFontFamilyName(value: string): string {
  return value.normalize("NFC").trim().replace(/\s+/gu, " ");
}

/** Locale-independent case-insensitive lookup key for a normalized family. */
export function fontFamilyKey(value: string): string {
  return normalizeFontFamilyName(value).toLowerCase();
}

/** An `hhea` table's values, for a font with 2048 units to the em. */
/* @__NO_SIDE_EFFECTS__ */
function lineBox(ascent: number, descent: number, lineGap = 0): Readonly<FontLineMetrics> {
  return Object.freeze({ ascent: ascent / 2048, descent: descent / 2048, lineGap: lineGap / 2048 });
}

/* @__NO_SIDE_EFFECTS__ */
function substitution(
  family: string,
  substitute: string,
  metricCompatible: boolean,
  adjustment: Pick<FontSubstitutionEntry, "lineMetrics" | "widthScale"> = {},
): Readonly<FontSubstitutionEntry> {
  return Object.freeze({ family, substitute, metricCompatible, ...adjustment });
}

const ARIAL_NARROW = lineBox(1916, 434);
const CENTURY_GOTHIC = lineBox(2060, 451);
const GEORGIA = lineBox(1878, 449);
const SEGOE_UI = lineBox(2210, 514);
const VERDANA = lineBox(2059, 430);
const APTOS = lineBox(1923, 577);

/**
 * The substitutes for the families Office documents name, in order of preference per family.
 *
 * `metricCompatible` pairs share their letter widths: fontconfig's published metric-alias table,
 * and Selawik, which Microsoft released as Segoe UI's metric-compatible stand-in. Second choices
 * come from the Carlito, Caladea and Liberation set the documented configuration installs.
 * `widthScale` is the ratio of the two families' widths over lines of English text, and among
 * similar designs the face whose lines then differ least is listed. The annotations here let a
 * bundle that only pages or edits documents leave the table out.
 */
export const FONT_SUBSTITUTION_CONTRACT: ReadonlyArray<Readonly<FontSubstitutionEntry>> =
  /* @__PURE__ */ Object.freeze([
    substitution("Calibri", "Carlito", true),
    // No open metric clone of the Light cut exists. Determinism requires both
    // renderers to make the same documented approximation.
    substitution("Calibri Light", "Carlito", false),
    substitution("Cambria", "Caladea", true, { lineMetrics: lineBox(1946, 455) }),
    substitution("Times New Roman", "Liberation Serif", true),
    substitution("Arial", "Liberation Sans", true),
    substitution("Courier New", "Liberation Mono", true),
    substitution("Times", "Liberation Serif", true),
    substitution("Helvetica", "Liberation Sans", true),
    substitution("Courier", "Liberation Mono", true),
    substitution("Arial Narrow", "Liberation Sans Narrow", true, { lineMetrics: ARIAL_NARROW }),
    substitution("Arial Narrow", "Liberation Sans", false, { lineMetrics: ARIAL_NARROW, widthScale: 0.82 }),
    substitution("Georgia", "Gelasio", true, { lineMetrics: GEORGIA }),
    substitution("Georgia", "Caladea", false, { lineMetrics: GEORGIA, widthScale: 1.088 }),
    substitution("Segoe UI", "Selawik", true, { lineMetrics: SEGOE_UI }),
    substitution("Segoe UI", "Carlito", false, { lineMetrics: SEGOE_UI, widthScale: 1.082 }),
    substitution("Palatino Linotype", "P052", true),
    substitution("Book Antiqua", "P052", false),
    substitution("Bookman Old Style", "URW Bookman", true),
    substitution("Century Schoolbook", "C059", true),
    substitution("Century Gothic", "URW Gothic", false, { lineMetrics: CENTURY_GOTHIC }),
    substitution("Century Gothic", "Carlito", false, { lineMetrics: CENTURY_GOTHIC, widthScale: 1.178 }),
    // No open metric clone of the families below exists.
    substitution("Aptos", "Liberation Sans", false, { lineMetrics: APTOS, widthScale: 0.968 }),
    substitution("Aptos Display", "Liberation Sans", false, { lineMetrics: APTOS, widthScale: 0.907 }),
    substitution("Aptos Narrow", "Liberation Sans", false, { lineMetrics: APTOS, widthScale: 0.89 }),
    substitution("Aptos Serif", "Liberation Serif", false, { lineMetrics: APTOS, widthScale: 1.11 }),
    substitution("Aptos Mono", "Liberation Mono", false, { lineMetrics: APTOS }),
    substitution("Verdana", "DejaVu Sans", false, { lineMetrics: VERDANA }),
    substitution("Verdana", "Liberation Sans", false, { lineMetrics: VERDANA, widthScale: 1.149 }),
    substitution("Tahoma", "Liberation Sans", false, { lineMetrics: lineBox(2049, 423), widthScale: 1.004 }),
    substitution("Trebuchet MS", "Liberation Sans", false, { lineMetrics: lineBox(1923, 455), widthScale: 1.023 }),
  ]);

/** Canonical path-free material both resolver sides hash for contract drift detection. */
export const FONT_SUBSTITUTION_CONTRACT_MATERIAL = /* @__PURE__ */ Object.freeze({
  schemaVersion: FONT_SUBSTITUTION_CONTRACT_VERSION,
  entries: FONT_SUBSTITUTION_CONTRACT,
});

export type FontFaceStyle = "normal" | "italic" | "oblique";
export type FontFamilyKind = "named" | "generic";
export type FontFileFormat = "ttf" | "otf" | "woff" | "woff2";
export type FontMediaType = "font/ttf" | "font/otf" | "font/woff" | "font/woff2";
export type FontResolutionStatus =
  | "resolved"
  | "substituted"
  | "missing"
  | "load_failed"
  | "unverified";
export type FontResolutionSource = "browser" | "configured" | "attested" | "local" | "document";
export type FontFaceMatch = "exact" | "synthesized";
export type FontGlyphCoverage = "complete" | "partial" | "unverified";
export type FontEmbeddingKind = "installable" | "previewPrint" | "editable" | "attested";

/** A deterministic, text-free description of one computed CSS face request. */
export interface FontRequest {
  id: string;
  familyStack: readonly string[];
  /** One syntax classification per family; quoted generic words remain named families. */
  familyKinds: readonly FontFamilyKind[];
  style: FontFaceStyle;
  weight: number;
  /** CSS font-stretch as a percentage, where 100 is normal width. */
  stretch: number;
  /** Sorted, distinct Unicode scalar values sampled from nodes using this face. */
  sampleCodePoints: readonly number[];
}

export interface FontResolverRequest {
  /** Previously returned local faces that the browser could not decode. */
  rejectedFaceIds?: readonly string[];
  schemaVersion: typeof FONT_RESOLVER_SCHEMA_VERSION;
  requests: readonly FontRequest[];
}

export interface FontLicenseEvidence {
  kind: FontEmbeddingKind;
  /** Canonical digest of path-free OS/2 or caller-attested evidence. */
  identity: string;
  noSubsetting: boolean;
}

/** Immutable configured bytes and metadata returned to the browser coordinator. */
export interface FontResolverFace {
  id: string;
  /**
   * Machine-local bytes selected by the opt-in Node runtime (`local`), or a face embedded in the
   * DOCX being rendered (`document`). Omitted for configured sources.
   */
  source?: "local" | "document";
  resolvedFamily: string;
  postscriptName?: string;
  version: string;
  style: FontFaceStyle;
  weight: number;
  stretch: number;
  format: FontFileFormat;
  mediaType: FontMediaType;
  byteLength: number;
  sha256: string;
  /** Canonical RFC 4648 padded base64. The browser constructs the data URL. */
  bytesBase64: string;
  licenseEvidence: FontLicenseEvidence;
}

export interface FontResolverOutcome {
  requestId: string;
  status: Exclude<FontResolutionStatus, "load_failed">;
  faceId?: string;
  requestedFamily?: string;
  resolvedFamily?: string;
  metricCompatible?: boolean;
  faceMatch?: FontFaceMatch;
  glyphCoverage?: FontGlyphCoverage;
  missingCodePoints?: readonly number[];
}

export interface FontResolverResponse {
  /** Keep rejected named fonts out of the browser fallback stack. */
  fallback?: "generic";
  schemaVersion: typeof FONT_RESOLVER_SCHEMA_VERSION;
  resolverContract: typeof FONT_RESOLVER_CONTRACT_ID;
  substitutionContractVersion: typeof FONT_SUBSTITUTION_CONTRACT_VERSION;
  substitutionContractDigest: string;
  outcomes: readonly FontResolverOutcome[];
  faces: readonly FontResolverFace[];
}

/**
 * Trusted caller policy authority for face selection, license evidence, and
 * declared glyph coverage. Docxodus validates its schema, byte digest, and
 * browser loadability, but cannot independently prove those policy claims.
 */
export type FontResolver = (
  request: FontResolverRequest,
  signal: AbortSignal,
) => Promise<FontResolverResponse>;

/** Request provenance carried by text runs through pagination and vector painting. */
export const FONT_REQUEST_ATTRIBUTE = "data-docx-font-request";

/** Browser shaping evidence; names and glyph counts do not attest a font file or visible ink. */
export type FontObservation =
  | { status: "unavailable"; reason: "browser_api_unavailable" | "protocol_unavailable" | "diagnostic_limit" | "not_requested" }
  | {
      status: "observed";
      method: "chromium-cdp";
      media: "screen" | "print";
      fileIdentity: "unavailable";
      uses: Array<{
        requestId?: string;
        anchorId?: string;
        fragmentId?: string;
        pageNumber?: number;
        textDigest: string;
        textCodePointCount: number;
        faces: Array<{ family: string; postscriptName?: string; isCustomFont: boolean; glyphCount: number }>;
      }>;
    };

/** Path- and byte-free evidence retained in render reports and fingerprints. */
export interface FontResolution {
  requestId: string;
  requestedFamily: string;
  requestedFamilies: readonly string[];
  requestedFamilyKinds: readonly FontFamilyKind[];
  requestedStyle: FontFaceStyle;
  requestedWeight: number;
  requestedStretch: number;
  sampleCodePointCount: number;
  sampleDigest: string;
  resolvedFamily?: string;
  resolvedFace?: string;
  status: FontResolutionStatus;
  source: FontResolutionSource;
  format?: FontFileFormat;
  fileSha256?: string;
  version?: string;
  faceMatch?: FontFaceMatch;
  metricCompatible?: boolean;
  glyphCoverage?: FontGlyphCoverage;
  missingCodePointCount?: number;
  /** Whether Chromium can paint some fallback despite an authoritative resolver miss. */
  browserFallbackAvailable?: boolean;
  licenseEvidence?: FontLicenseEvidence;
  /** The Font Loading API's own reason, present only when `status` is `load_failed`. */
  loadFailureDetail?: string;
  /**
   * An exact, digest-identified, license-evidenced face with complete glyph coverage that
   * actually loaded — the single question `strictFonts` gates on. Computed once at the source
   * that has every raw signal in scope, so a direct reader of the render report never has to
   * separately remember that `fileSha256`/`faceMatch`/`glyphCoverage` describe the *selected*
   * face and say nothing on their own about whether it loaded (see `status`).
   */
  verified: boolean;
}

export interface FontConfigurationIdentity {
  resolverContract: typeof FONT_RESOLVER_CONTRACT_ID;
  substitutionContractVersion: typeof FONT_SUBSTITUTION_CONTRACT_VERSION;
  substitutionContractDigest: string;
  resolutionDigest: string;
  /**
   * Present only when a resolver was configured: a digest of the resolver's own response,
   * excluding browser-observed load outcomes. Lets the cross-attempt drift check compare what
   * the resolver actually answered, rather than `resolutionDigest`, which also reflects
   * whether each face happened to decode in the browser this particular attempt.
   */
  resolverDigest?: string;
}
