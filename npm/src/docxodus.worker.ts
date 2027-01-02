/**
 * Docxodus Web Worker
 *
 * This worker runs the WASM runtime in a separate thread, keeping the main
 * thread free for UI updates and user interactions.
 *
 * Communication is via postMessage with structured request/response types.
 * Caller-owned Uint8Array inputs are first cloned to preserve their exact view and avoid
 * detachment; that private clone is then transferred to the worker.
 */

import type {
  WorkerRequest,
  WorkerResponse,
  WorkerInitRequest,
  WorkerConvertRequest,
  WorkerGeneratePackageManifestRequest,
  WorkerErrorCode,
  WorkerVerifyDeliverableRequest,
  WorkerProveRedlineReversibilityRequest,
  WorkerProjectReviewProfileRequest,
  WorkerCreateDocxRequest,
  WorkerCompareRequest,
  WorkerCompareToHtmlRequest,
  WorkerGetSemanticChangesRequest,
  WorkerCreateExternalAnnotationSetRequest,
  WorkerValidateExternalAnnotationsRequest,
  WorkerProjectAnnotationsOntoHtmlRequest,
  WorkerConvertWithExternalAnnotationsRequest,
  WorkerExportToOpenContractRequest,
  ExternalAnnotationSet,
  ExternalAnnotationValidationResult,
  OpenContractDocExport,
  WorkerGetRevisionsRequest,
  WorkerGetCommentsRequest,
  WorkerGetDocumentMetadataRequest,
  WorkerSessionOpenRequest,
  WorkerSessionSetRevisionIdentitiesRequest,
  WorkerSessionGetRevisionAuthorNameStatusRequest,
  DocxSessionSettings,
  RevisionAuthorNameInfo,
  WorkerSessionGetAnchorLocationsRequest,
  AnchorLocationsResult,
  WorkerSessionGetPackageManifestRequest,
  WorkerSessionGetSemanticChangesRequest,
  WorkerSessionVerifyDeliverableRequest,
  WorkerSessionCloseRequest,
  WorkerSessionAddAnnotationRequest,
  WorkerSessionRemoveAnnotationRequest,
  WorkerSessionUpdateAnnotationRequest,
  WorkerSessionMoveAnnotationRequest,
  DocxodusWasmExports,
  ConversionOptions,
  CompareOptions,
  RevisionListEntry,
  CommentListEntry,
  RevisionType,
  DocumentMetadata,
  SectionMetadata,
  CommentRenderMode,
  EditResult,
  PackageManifest,
  DeliverableVerificationResult,
  RedlineReversibilityProof,
  SemanticChangeSet,
} from "./types.js";
import { AnnotationLabelMode } from "./types.js";
import { requireRevisionIdentitySupport } from "./session.js";
import { hiddenRevisionKinds, needsCompleteConversion } from "./conversion-options.js";
import {
  readExternalAnnotationSet,
  readExternalAnnotationValidation,
  readOpenContractExport,
  readProjectedHtml,
} from "./external-annotation-wire.js";

// Worker-local state
let wasmExports: DocxodusWasmExports | null = null;
let initPromise: Promise<void> | null = null;

/**
 * Live session handles opened inside this worker.
 * Key = handle number returned by DocxSessionBridge.OpenSession.
 */
const sessionHandles = new Set<number>();

/**
 * Initialize the WASM runtime in the worker.
 */
async function initializeWasm(basePath: string): Promise<void> {
  if (wasmExports) {
    return; // Already initialized
  }

  if (initPromise) {
    return initPromise; // Initialization in progress
  }

  initPromise = (async () => {
    try {
      // Normalize base path
      const normalizedPath = basePath.endsWith("/") ? basePath : basePath + "/";

      // Import dotnet.js from the WASM directory
      // In a worker, we need to use importScripts or dynamic import
      const dotnetModule = await import(
        /* webpackIgnore: true */ `${normalizedPath}_framework/dotnet.js`
      );

      const { getAssemblyExports, getConfig } = await dotnetModule.dotnet
        .withDiagnosticTracing(false)
        .create();

      const config = getConfig();
      const exports = await getAssemblyExports(config.mainAssemblyName);

      // Map exports to the expected structure (same as index.ts)
      wasmExports = {
        DocumentConverter: (exports as any).DocxodusWasm.DocumentConverter,
        DocumentComparer: (exports as any).DocxodusWasm.DocumentComparer,
        DocxDiffBridge: (exports as any).DocxodusWasm.DocxDiffBridge,
        DocxSessionBridge: (exports as any).DocxodusWasm.DocxSessionBridge,
      };
    } catch (error) {
      initPromise = null;
      throw error;
    }
  })();

  return initPromise;
}

/**
 * Ensure WASM is initialized, throwing if not.
 */
function ensureInitialized(): DocxodusWasmExports {
  if (!wasmExports) {
    throw new Error("Worker not initialized. Call init first.");
  }
  return wasmExports;
}

/**
 * Check if a result string is an error response.
 */
function isErrorResponse(result: string): boolean {
  try {
    const parsed: unknown = JSON.parse(result);
    return parsed !== null
      && typeof parsed === "object"
      && !Array.isArray(parsed)
      && "Error" in parsed;
  } catch {
    return false;
  }
}

function handleGeneratePackageManifest(
  request: WorkerGeneratePackageManifestRequest
): { manifest?: PackageManifest; manifestJson?: string; error?: string } {
  try {
    const json = request.limits
      ? ensureInitialized().DocumentConverter.GeneratePackageManifestWithOptions(
        request.documentBytes,
        request.limits.opcEntries,
        request.limits.expandedOpcBytes,
        request.limits.xmlPartBytes,
        request.limits.opcCompressionRatio,
        request.limits.opcUriCharacters,
      )
      : ensureInitialized().DocumentConverter.GeneratePackageManifest(
        request.documentBytes
      );
    const representation = request.representation ?? "both";
    return {
      manifest: representation === "json" ? undefined : JSON.parse(json) as PackageManifest,
      manifestJson: representation === "object" ? undefined : json,
    };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleProjectReviewProfile(
  request: WorkerProjectReviewProfileRequest,
): { documentBytes?: Uint8Array; error?: string; errorCode?: WorkerErrorCode } {
  try {
    const result = request.profile === "final"
      ? ensureInitialized().DocxDiffBridge.AcceptRevisions(request.documentBytes)
      : ensureInitialized().DocxDiffBridge.RejectRevisions(request.documentBytes);
    if (!result || result.byteLength === 0) {
      return { error: `Failed to derive the ${request.profile} review profile` };
    }
    if (request.maximumOutputBytes !== undefined
      && result.byteLength > request.maximumOutputBytes) {
      return {
        error: `Derived ${request.profile} package exceeds compressedDocxBytes ` +
          `(${result.byteLength} > ${request.maximumOutputBytes})`,
        errorCode: "resource_limit",
      };
    }
    return { documentBytes: result };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleProveRedlineReversibility(
  request: WorkerProveRedlineReversibilityRequest
): { proof?: RedlineReversibilityProof; error?: string } {
  try {
    const json = ensureInitialized().DocumentConverter.ProveRedlineReversibility(
      request.baselineBytes,
      request.intendedFinalBytes,
      request.redlineBytes
    );
    return { proof: JSON.parse(json) as RedlineReversibilityProof };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleVerifyDeliverable(
  request: WorkerVerifyDeliverableRequest
): { verification?: DeliverableVerificationResult; error?: string } {
  try {
    const converter = ensureInitialized().DocumentConverter;
    let json: string;
    if (request.requestJson !== undefined) {
      if (!converter.VerifyDeliverableWithRequest || !converter.VerifyDeliverableWithBaselineAndRequest) {
        throw new Error("This WASM bundle predates full verification requests; rebuild docxodus.");
      }
      json = request.baselineBytes === undefined
        ? converter.VerifyDeliverableWithRequest(request.documentBytes, request.requestJson)
        : converter.VerifyDeliverableWithBaselineAndRequest(
            request.baselineBytes, request.documentBytes, request.requestJson);
    } else {
      json = request.baselineBytes === undefined
        ? converter.VerifyDeliverable(request.documentBytes)
        : converter.VerifyDeliverableWithBaseline(
            request.baselineBytes,
            request.documentBytes
          );
    }
    return {
      verification: JSON.parse(json) as DeliverableVerificationResult,
    };
  } catch (error) {
    return { error: String(error) };
  }
}

/** Compare two byte payloads without blocking the browser's main thread. */
function handleGetSemanticChanges(
  request: WorkerGetSemanticChangesRequest
): { semanticChanges?: SemanticChangeSet; error?: string } {
  try {
    const json = ensureInitialized().DocxDiffBridge.GetSemanticChangesJson(
      request.leftBytes,
      request.rightBytes,
      request.settings ? JSON.stringify(request.settings) : ""
    );
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { semanticChanges: JSON.parse(json) as SemanticChangeSet };
  } catch (error) {
    return { error: String(error) };
  }
}

// ─── External annotations (issue #775) ───────────────────────────────
// The read/annotate family touches no DOM, so a viewer that renders through the worker can
// annotate through it too instead of booting a second runtime on the main thread. Each handler
// is the same engine call the main-thread entry point makes, read through the shared wire
// module so the worker hands back identical typed objects.

function handleCreateExternalAnnotationSet(
  request: WorkerCreateExternalAnnotationSetRequest
): { annotationSet?: ExternalAnnotationSet; error?: string } {
  try {
    const json = ensureInitialized().DocumentConverter.CreateExternalAnnotationSet(
      request.documentBytes,
      request.documentId
    );
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { annotationSet: readExternalAnnotationSet(JSON.parse(json)) };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleValidateExternalAnnotations(
  request: WorkerValidateExternalAnnotationsRequest
): { validation?: ExternalAnnotationValidationResult; error?: string } {
  try {
    const json = ensureInitialized().DocumentConverter.ValidateExternalAnnotations(
      request.documentBytes,
      JSON.stringify(request.annotationSet)
    );
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { validation: readExternalAnnotationValidation(JSON.parse(json)) };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleProjectAnnotationsOntoHtml(
  request: WorkerProjectAnnotationsOntoHtmlRequest
): { html?: string; error?: string } {
  try {
    const json = ensureInitialized().DocumentConverter.ProjectAnnotationsOntoHtml(
      request.html,
      JSON.stringify(request.annotationSet),
      request.projectionOptions?.cssClassPrefix ?? "ext-annot-",
      request.projectionOptions?.labelMode ?? AnnotationLabelMode.Above
    );
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { html: readProjectedHtml(JSON.parse(json)) };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleConvertWithExternalAnnotations(
  request: WorkerConvertWithExternalAnnotationsRequest
): { html?: string; error?: string } {
  try {
    const options = request.conversionOptions;
    const json = ensureInitialized().DocumentConverter.ConvertDocxToHtmlWithExternalAnnotations(
      request.documentBytes,
      JSON.stringify(request.annotationSet),
      options?.pageTitle ?? "Document",
      options?.cssPrefix ?? "docx-",
      options?.fabricateClasses ?? true,
      options?.additionalCss ?? "",
      request.projectionOptions?.cssClassPrefix ?? "ext-annot-",
      request.projectionOptions?.labelMode ?? AnnotationLabelMode.Above
    );
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { html: readProjectedHtml(JSON.parse(json)) };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleExportToOpenContract(
  request: WorkerExportToOpenContractRequest
): { export?: OpenContractDocExport; error?: string } {
  try {
    const json = ensureInitialized().DocumentConverter.ExportToOpenContract(request.documentBytes);
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { export: readOpenContractExport(JSON.parse(json)) };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Parse an error response.
 */
function parseError(result: string): { error: string } {
  try {
    const parsed = JSON.parse(result);
    return { error: parsed.Error || parsed.error || "Unknown error" };
  } catch {
    return { error: result };
  }
}

/**
 * Handle convertDocxToHtml request.
 */
function handleConvert(
  request: WorkerConvertRequest
): { html?: string; error?: string; errorCode?: WorkerErrorCode } {
  const exports = ensureInitialized();
  const options = request.options;

  try {
    let result: string;

    if (needsCompleteConversion(options)) {
      result = exports.DocumentConverter.ConvertDocxToHtmlComplete(
        request.documentBytes,
        options?.pageTitle ?? "Document",
        options?.cssPrefix ?? "docx-",
        options?.fabricateClasses ?? true,
        options?.additionalCss ?? "",
        options?.commentRenderMode ?? -1,
        options?.commentCssClassPrefix ?? "comment-",
        options?.paginationMode ?? 0,
        options?.paginationScale ?? 1.0,
        options?.paginationCssClassPrefix ?? "page-",
        options?.renderAnnotations ?? false,
        options?.annotationLabelMode ?? 0,
        options?.annotationCssClassPrefix ?? "annot-",
        options?.renderFootnotesAndEndnotes ?? false,
        options?.renderHeadersAndFooters ?? false,
        options?.renderTrackedChanges ?? false,
        options?.showDeletedContent ?? true,
        options?.renderMoveOperations ?? true,
        options?.renderUnsupportedContentPlaceholders ?? false,
        options?.documentLanguage ?? null,
        options?.stampAnchors ?? false,
        options?.revisionPresentation ?? 0,
        options?.semanticLists ?? false,
        hiddenRevisionKinds(options),
        options?.stampPageNumberFields ?? false,
        options?.renderHeaderFooterRegistry ?? false,
        options?.normalizeBulletMarkers ?? false
      );
    } else if (
      options?.paginationMode !== undefined &&
      options.paginationMode !== 0
    ) {
      result = exports.DocumentConverter.ConvertDocxToHtmlWithPagination(
        request.documentBytes,
        options.pageTitle ?? "Document",
        options.cssPrefix ?? "docx-",
        options.fabricateClasses ?? true,
        options.additionalCss ?? "",
        options.commentRenderMode ?? -1,
        options.commentCssClassPrefix ?? "comment-",
        options.paginationMode,
        options.paginationScale ?? 1.0,
        options.paginationCssClassPrefix ?? "page-"
      );
    } else if (options) {
      result = exports.DocumentConverter.ConvertDocxToHtmlWithOptions(
        request.documentBytes,
        options.pageTitle ?? "Document",
        options.cssPrefix ?? "docx-",
        options.fabricateClasses ?? true,
        options.additionalCss ?? "",
        options.commentRenderMode ?? -1,
        options.commentCssClassPrefix ?? "comment-"
      );
    } else {
      result = exports.DocumentConverter.ConvertDocxToHtml(
        request.documentBytes
      );
    }

    if (isErrorResponse(result)) {
      return parseError(result);
    }

    if (request.maximumOutputBytes !== undefined) {
      let byteLength = 0;
      for (let index = 0; index < result.length; index++) {
        const unit = result.charCodeAt(index);
        if (unit < 0x80) byteLength++;
        else if (unit < 0x800) byteLength += 2;
        else if (unit >= 0xd800 && unit <= 0xdbff
          && result.charCodeAt(index + 1) >= 0xdc00
          && result.charCodeAt(index + 1) <= 0xdfff) {
          byteLength += 4;
          index++;
        } else byteLength += 3;
        if (byteLength > request.maximumOutputBytes) {
          return {
            error: `Converted HTML exceeds htmlOutputBytes ` +
              `(${byteLength} > ${request.maximumOutputBytes})`,
            errorCode: "resource_limit",
          };
        }
      }
    }

    return { html: result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle compareDocuments request.
 */
function handleCompare(
  request: WorkerCompareRequest
): { documentBytes?: Uint8Array; error?: string } {
  const exports = ensureInitialized();
  const options = request.options;

  try {
    let result: Uint8Array;

    if (options?.caseInsensitive) {
      result = exports.DocumentComparer.CompareDocumentsWithOptions(
        request.originalBytes,
        request.modifiedBytes,
        options?.authorName ?? null,
        options.caseInsensitive
      );
    } else {
      result = exports.DocumentComparer.CompareDocuments(
        request.originalBytes,
        request.modifiedBytes,
        options?.authorName ?? null
      );
    }

    if (result.length === 0) {
      return { error: "Comparison returned empty result" };
    }

    return { documentBytes: result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle compareDocumentsToHtml request.
 */
function handleCompareToHtml(
  request: WorkerCompareToHtmlRequest
): { html?: string; error?: string } {
  const exports = ensureInitialized();
  const options = request.options;

  try {
    const renderTrackedChanges = options?.renderTrackedChanges ?? true;

    const result = exports.DocumentComparer.CompareDocumentsToHtmlWithOptions(
      request.originalBytes,
      request.modifiedBytes,
      options?.authorName ?? null,
      renderTrackedChanges
    );

    if (isErrorResponse(result)) {
      return parseError(result);
    }

    return { html: result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle getRevisions request.
 */
function handleGetRevisions(
  request: WorkerGetRevisionsRequest
): { revisions?: RevisionListEntry[]; error?: string } {
  const exports = ensureInitialized();
  try {
    const result = exports.DocumentComparer.GetRevisionsJson(request.documentBytes);

    if (isErrorResponse(result)) {
      return parseError(result);
    }

    // The payload is the session's own revision wire shape, so it needs no remapping.
    const revisions = JSON.parse(result) as RevisionListEntry[];

    return { revisions };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle getComments request.
 */
function handleGetComments(
  request: WorkerGetCommentsRequest
): { comments?: CommentListEntry[]; error?: string } {
  const exports = ensureInitialized();
  try {
    const result = exports.DocumentComparer.GetCommentsJson(request.documentBytes);
    if (isErrorResponse(result)) {
      return parseError(result);
    }
    // The payload is the session's own comment wire shape, so it needs no remapping.
    return { comments: JSON.parse(result) as CommentListEntry[] };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle getDocumentMetadata request.
 */
function handleGetDocumentMetadata(
  request: WorkerGetDocumentMetadataRequest
): { metadata?: DocumentMetadata; error?: string } {
  const exports = ensureInitialized();

  try {
    const result = exports.DocumentConverter.GetDocumentMetadata(
      request.documentBytes
    );

    if (isErrorResponse(result)) {
      return parseError(result);
    }

    const parsed = JSON.parse(result);

    // Convert from PascalCase to camelCase
    const convertSection = (s: any): SectionMetadata => ({
      sectionIndex: s.SectionIndex ?? s.sectionIndex,
      pageWidthPt: s.PageWidthPt ?? s.pageWidthPt,
      pageHeightPt: s.PageHeightPt ?? s.pageHeightPt,
      marginTopPt: s.MarginTopPt ?? s.marginTopPt,
      marginRightPt: s.MarginRightPt ?? s.marginRightPt,
      marginBottomPt: s.MarginBottomPt ?? s.marginBottomPt,
      marginLeftPt: s.MarginLeftPt ?? s.marginLeftPt,
      contentWidthPt: s.ContentWidthPt ?? s.contentWidthPt,
      contentHeightPt: s.ContentHeightPt ?? s.contentHeightPt,
      headerPt: s.HeaderPt ?? s.headerPt,
      footerPt: s.FooterPt ?? s.footerPt,
      paragraphCount: s.ParagraphCount ?? s.paragraphCount,
      tableCount: s.TableCount ?? s.tableCount,
      hasHeader: s.HasHeader ?? s.hasHeader,
      hasFooter: s.HasFooter ?? s.hasFooter,
      hasFirstPageHeader: s.HasFirstPageHeader ?? s.hasFirstPageHeader,
      hasFirstPageFooter: s.HasFirstPageFooter ?? s.hasFirstPageFooter,
      hasEvenPageHeader: s.HasEvenPageHeader ?? s.hasEvenPageHeader,
      hasEvenPageFooter: s.HasEvenPageFooter ?? s.hasEvenPageFooter,
      startParagraphIndex: s.StartParagraphIndex ?? s.startParagraphIndex,
      endParagraphIndex: s.EndParagraphIndex ?? s.endParagraphIndex,
      startTableIndex: s.StartTableIndex ?? s.startTableIndex,
      endTableIndex: s.EndTableIndex ?? s.endTableIndex,
    });

    const metadata: DocumentMetadata = {
      sections: (parsed.Sections || parsed.sections || []).map(convertSection),
      totalParagraphs: parsed.TotalParagraphs ?? parsed.totalParagraphs,
      totalTables: parsed.TotalTables ?? parsed.totalTables,
      hasFootnotes: parsed.HasFootnotes ?? parsed.hasFootnotes,
      hasEndnotes: parsed.HasEndnotes ?? parsed.hasEndnotes,
      hasTrackedChanges: parsed.HasTrackedChanges ?? parsed.hasTrackedChanges,
      hasComments: parsed.HasComments ?? parsed.hasComments,
      estimatedPageCount: parsed.EstimatedPageCount ?? parsed.estimatedPageCount,
      estimatedPageCountSource: parsed.EstimatedPageCountSource ?? parsed.estimatedPageCountSource ?? "heuristic",
    };

    return { metadata };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle sessionOpen request.
 */
function handleSessionOpen(
  request: WorkerSessionOpenRequest
): { handle?: number; error?: string } {
  const exports = ensureInitialized();
  try {
    const settings = request.settingsJson ? JSON.parse(request.settingsJson) as DocxSessionSettings | null : null;
    requireRevisionIdentitySupport(exports.DocxSessionBridge, settings?.revisionIdentities);
    const handle = exports.DocxSessionBridge.OpenSession(
      request.documentBytes,
      request.settingsJson ?? ""
    );
    sessionHandles.add(handle);
    return { handle };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleSessionSetRevisionIdentities(
  request: WorkerSessionSetRevisionIdentitiesRequest,
): { error?: string } {
  try {
    const bridge = ensureInitialized().DocxSessionBridge;
    requireRevisionIdentitySupport(bridge, request.identities);
    if (typeof bridge.SetRevisionIdentities === "function")
      bridge.SetRevisionIdentities(request.handle, JSON.stringify(request.identities));
    return {};
  } catch (error) {
    return { error: String(error) };
  }
}

function handleSessionGetRevisionAuthorNameStatus(
  request: WorkerSessionGetRevisionAuthorNameStatusRequest,
): { authorNameInfo?: RevisionAuthorNameInfo; error?: string } {
  try {
    const json = ensureInitialized().DocxSessionBridge.GetRevisionAuthorNameStatus(request.handle, request.author ?? "");
    return { authorNameInfo: JSON.parse(json) as RevisionAuthorNameInfo };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleSessionGetAnchorLocations(
  request: WorkerSessionGetAnchorLocationsRequest
): { anchorLocations?: AnchorLocationsResult; error?: string } {
  try {
    const json = ensureInitialized().DocxSessionBridge.GetAnchorLocations(request.handle, JSON.stringify(request.anchorIds ?? null));
    const result = JSON.parse(json) as AnchorLocationsResult & { error?: string };
    return result.error ? { error: result.error } : { anchorLocations: result };
  } catch (error) {
    return { error: String(error) };
  }
}

/** Generate a manifest from the current logical checkpoint of a live worker session. */
function handleSessionGetPackageManifest(
  request: WorkerSessionGetPackageManifestRequest
): { manifest?: PackageManifest; error?: string } {
  try {
    const json = ensureInitialized().DocxSessionBridge.GetPackageManifest(request.handle);
    return { manifest: JSON.parse(json) as PackageManifest };
  } catch (error) {
    return { error: String(error) };
  }
}

/** Compare a live worker session's logical checkpoint with its opening package. */
function handleSessionGetSemanticChanges(
  request: WorkerSessionGetSemanticChangesRequest
): { semanticChanges?: SemanticChangeSet; error?: string } {
  try {
    const json = ensureInitialized().DocxSessionBridge.GetSemanticChanges(request.handle);
    if (isErrorResponse(json)) return { error: parseError(json).error };
    return { semanticChanges: JSON.parse(json) as SemanticChangeSet };
  } catch (error) {
    return { error: String(error) };
  }
}

function handleSessionVerifyDeliverable(
  request: WorkerSessionVerifyDeliverableRequest
): { verification?: DeliverableVerificationResult; error?: string } {
  try {
    const bridge = ensureInitialized().DocxSessionBridge;
    let json: string;
    if (request.requestJson !== undefined) {
      if (!bridge.VerifyDeliverableWithRequest) {
        throw new Error("This WASM bundle predates full verification requests; rebuild docxodus.");
      }
      json = bridge.VerifyDeliverableWithRequest(request.handle, request.requestJson);
    } else {
      json = bridge.VerifyDeliverable(request.handle);
    }
    return {
      verification: JSON.parse(json) as DeliverableVerificationResult,
    };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle sessionClose request.
 */
function handleSessionClose(
  request: WorkerSessionCloseRequest
): { error?: string } {
  const exports = ensureInitialized();
  try {
    exports.DocxSessionBridge.CloseSession(request.handle);
    sessionHandles.delete(request.handle);
    return {};
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle sessionAddAnnotation request.
 */
function handleSessionAddAnnotation(
  request: WorkerSessionAddAnnotationRequest
): { result?: EditResult; error?: string } {
  const exports = ensureInitialized();
  try {
    const json = exports.DocxSessionBridge.AddAnnotation(
      request.handle,
      request.anchorId,
      request.spanJson,
      request.annotationJson
    );
    const result = JSON.parse(json) as EditResult;
    return { result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle sessionRemoveAnnotation request.
 */
function handleSessionRemoveAnnotation(
  request: WorkerSessionRemoveAnnotationRequest
): { result?: EditResult; error?: string } {
  const exports = ensureInitialized();
  try {
    const json = exports.DocxSessionBridge.SessionRemoveAnnotation(
      request.handle,
      request.annotationId
    );
    const result = JSON.parse(json) as EditResult;
    return { result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle sessionUpdateAnnotation request.
 */
function handleSessionUpdateAnnotation(
  request: WorkerSessionUpdateAnnotationRequest
): { result?: EditResult; error?: string } {
  const exports = ensureInitialized();
  try {
    const json = exports.DocxSessionBridge.UpdateAnnotation(
      request.handle,
      request.annotationId,
      request.updateJson
    );
    const result = JSON.parse(json) as EditResult;
    return { result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle sessionMoveAnnotation request.
 */
function handleSessionMoveAnnotation(
  request: WorkerSessionMoveAnnotationRequest
): { result?: EditResult; error?: string } {
  const exports = ensureInitialized();
  try {
    const json = exports.DocxSessionBridge.MoveAnnotation(
      request.handle,
      request.annotationId,
      request.newAnchorId,
      request.newSpanJson
    );
    const result = JSON.parse(json) as EditResult;
    return { result };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle prepare request — warm the comparison code path so the next
 * compareDocuments triggers no further WASM assembly fetches.
 */
function handlePrepare(): { error?: string } {
  const exports = ensureInitialized();
  try {
    const result = exports.DocumentComparer.Warmup();
    if (isErrorResponse(result)) {
      return parseError(result);
    }
    return {};
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle getVersion request.
 */
function handleGetVersion(): {
  version?: { library: string; dotnetVersion: string; platform: string };
  error?: string;
} {
  const exports = ensureInitialized();

  try {
    const result = exports.DocumentConverter.GetVersion();
    const parsed = JSON.parse(result);

    return {
      version: {
        library: parsed.Library || parsed.library,
        dotnetVersion: parsed.DotnetVersion || parsed.dotnetVersion,
        platform: parsed.Platform || parsed.platform,
      },
    };
  } catch (error) {
    return { error: String(error) };
  }
}

/**
 * Handle createDocx request.
 */
function handleCreateDocx(request: WorkerCreateDocxRequest): { documentBytes?: Uint8Array; error?: string } {
  const exports = ensureInitialized();

  try {
    return { documentBytes: exports.DocxSessionBridge.CreateDocx(request.contentJson, request.optionsJson) };
  } catch (error) {
    return { error: error instanceof Error ? error.message : String(error) };
  }
}

/**
 * Main message handler.
 *
 * Registered via addEventListener rather than the `self.onmessage =` property
 * form: the .NET WASM runtime's worker-environment detection (ENVIRONMENT_IS_WORKER
 * in dotnet.js's asset loader) treats a truthy `globalThis.onmessage` as a signal
 * that special handling is needed, and a bug in that check (dotnet/runtime#114918,
 * a regression from .NET 8) leaves the asset-loading promises unresolved forever —
 * dotnet.create() hangs with no error. addEventListener does not set the
 * `onmessage` property, so it sidesteps the bug entirely.
 */
self.addEventListener("message", async (event: MessageEvent<WorkerRequest>) => {
  const request = event.data;

  try {
    let response: WorkerResponse;

    switch (request.type) {
      case "init": {
        const initRequest = request as WorkerInitRequest;
        try {
          await initializeWasm(initRequest.wasmBasePath);
          response = {
            id: request.id,
            type: "init",
            success: true,
          };
        } catch (error) {
          response = {
            id: request.id,
            type: "init",
            success: false,
            error: String(error),
            errorCode: "internal_error",
          };
        }
        break;
      }

      case "generatePackageManifest": {
        const result = handleGeneratePackageManifest(
          request as WorkerGeneratePackageManifestRequest
        );
        response = {
          id: request.id,
          type: "generatePackageManifest",
          success: !result.error,
          manifest: result.manifest,
          manifestJson: result.manifestJson,
          error: result.error,
        };
        break;
      }

      case "verifyDeliverable": {
        const result = handleVerifyDeliverable(
          request as WorkerVerifyDeliverableRequest
        );
        response = {
          id: request.id,
          type: "verifyDeliverable",
          success: !result.error,
          verification: result.verification,
          error: result.error,
        };
        break;
      }

      case "proveRedlineReversibility": {
        const result = handleProveRedlineReversibility(
          request as WorkerProveRedlineReversibilityRequest
        );
        response = {
          id: request.id,
          type: "proveRedlineReversibility",
          success: !result.error,
          proof: result.proof,
          error: result.error,
        };
        break;
      }

      case "projectReviewProfile": {
        const result = handleProjectReviewProfile(
          request as WorkerProjectReviewProfileRequest,
        );
        response = {
          id: request.id,
          type: "projectReviewProfile",
          success: !result.error,
          documentBytes: result.documentBytes,
          error: result.error,
          errorCode: result.errorCode,
        };
        if (result.documentBytes) {
          self.postMessage(response, { transfer: [result.documentBytes.buffer as ArrayBuffer] });
          return;
        }
        break;
      }

      case "convertDocxToHtml": {
        const convertRequest = request as WorkerConvertRequest;
        const result = handleConvert(convertRequest);
        response = {
          id: request.id,
          type: "convertDocxToHtml",
          success: !result.error,
          html: result.html,
          error: result.error,
          errorCode: result.errorCode,
        };
        break;
      }

      case "compareDocuments": {
        const compareRequest = request as WorkerCompareRequest;
        const result = handleCompare(compareRequest);
        response = {
          id: request.id,
          type: "compareDocuments",
          success: !result.error,
          documentBytes: result.documentBytes,
          error: result.error,
        };
        // Transfer the bytes back (zero-copy)
        if (result.documentBytes) {
          self.postMessage(response, { transfer: [result.documentBytes.buffer as ArrayBuffer] });
          return;
        }
        break;
      }

      case "compareDocumentsToHtml": {
        const compareToHtmlRequest = request as WorkerCompareToHtmlRequest;
        const result = handleCompareToHtml(compareToHtmlRequest);
        response = {
          id: request.id,
          type: "compareDocumentsToHtml",
          success: !result.error,
          html: result.html,
          error: result.error,
        };
        break;
      }

      case "getSemanticChanges": {
        const result = handleGetSemanticChanges(
          request as WorkerGetSemanticChangesRequest
        );
        response = {
          id: request.id,
          type: "getSemanticChanges",
          success: !result.error,
          semanticChanges: result.semanticChanges,
          error: result.error,
        };
        break;
      }

      case "createExternalAnnotationSet": {
        const result = handleCreateExternalAnnotationSet(
          request as WorkerCreateExternalAnnotationSetRequest
        );
        response = {
          id: request.id,
          type: "createExternalAnnotationSet",
          success: !result.error,
          annotationSet: result.annotationSet,
          error: result.error,
        };
        break;
      }

      case "validateExternalAnnotations": {
        const result = handleValidateExternalAnnotations(
          request as WorkerValidateExternalAnnotationsRequest
        );
        response = {
          id: request.id,
          type: "validateExternalAnnotations",
          success: !result.error,
          validation: result.validation,
          error: result.error,
        };
        break;
      }

      case "projectAnnotationsOntoHtml": {
        const result = handleProjectAnnotationsOntoHtml(
          request as WorkerProjectAnnotationsOntoHtmlRequest
        );
        response = {
          id: request.id,
          type: "projectAnnotationsOntoHtml",
          success: !result.error,
          html: result.html,
          error: result.error,
        };
        break;
      }

      case "convertDocxToHtmlWithExternalAnnotations": {
        const result = handleConvertWithExternalAnnotations(
          request as WorkerConvertWithExternalAnnotationsRequest
        );
        response = {
          id: request.id,
          type: "convertDocxToHtmlWithExternalAnnotations",
          success: !result.error,
          html: result.html,
          error: result.error,
        };
        break;
      }

      case "exportToOpenContract": {
        const result = handleExportToOpenContract(
          request as WorkerExportToOpenContractRequest
        );
        response = {
          id: request.id,
          type: "exportToOpenContract",
          success: !result.error,
          export: result.export,
          error: result.error,
        };
        break;
      }

      case "getRevisions": {
        const getRevisionsRequest = request as WorkerGetRevisionsRequest;
        const result = handleGetRevisions(getRevisionsRequest);
        response = {
          id: request.id,
          type: "getRevisions",
          success: !result.error,
          revisions: result.revisions,
          error: result.error,
        };
        break;
      }

      case "getComments": {
        const result = handleGetComments(request as WorkerGetCommentsRequest);
        response = {
          id: request.id,
          type: "getComments",
          success: !result.error,
          comments: result.comments,
          error: result.error,
        };
        break;
      }

      case "getDocumentMetadata": {
        const getMetadataRequest = request as WorkerGetDocumentMetadataRequest;
        const result = handleGetDocumentMetadata(getMetadataRequest);
        response = {
          id: request.id,
          type: "getDocumentMetadata",
          success: !result.error,
          metadata: result.metadata,
          error: result.error,
        };
        break;
      }

      case "createDocx": {
        const result = handleCreateDocx(request as WorkerCreateDocxRequest);
        response = {
          id: request.id,
          type: "createDocx",
          success: !result.error,
          documentBytes: result.documentBytes,
          error: result.error,
        };
        // Transfer the bytes back (zero-copy)
        if (result.documentBytes) {
          self.postMessage(response, { transfer: [result.documentBytes.buffer as ArrayBuffer] });
          return;
        }
        break;
      }

      case "getVersion": {
        const result = handleGetVersion();
        response = {
          id: request.id,
          type: "getVersion",
          success: !result.error,
          version: result.version,
          error: result.error,
        };
        break;
      }

      case "prepare": {
        const result = handlePrepare();
        response = {
          id: request.id,
          type: "prepare",
          success: !result.error,
          error: result.error,
        };
        break;
      }

      case "sessionOpen": {
        const sessionOpenRequest = request as WorkerSessionOpenRequest;
        const result = handleSessionOpen(sessionOpenRequest);
        response = {
          id: request.id,
          type: "sessionOpen",
          success: !result.error,
          handle: result.handle,
          error: result.error,
        };
        break;
      }

      case "sessionSetRevisionIdentities": {
        const result = handleSessionSetRevisionIdentities(request as WorkerSessionSetRevisionIdentitiesRequest);
        response = {
          id: request.id,
          type: "sessionSetRevisionIdentities",
          success: !result.error,
          error: result.error,
        };
        break;
      }

      case "sessionGetRevisionAuthorNameStatus": {
        const result = handleSessionGetRevisionAuthorNameStatus(request as WorkerSessionGetRevisionAuthorNameStatusRequest);
        response = {
          id: request.id,
          type: "sessionGetRevisionAuthorNameStatus",
          success: !result.error,
          authorNameInfo: result.authorNameInfo,
          error: result.error,
        };
        break;
      }

      case "sessionGetAnchorLocations": {
        const result = handleSessionGetAnchorLocations(request as WorkerSessionGetAnchorLocationsRequest);
        response = { id: request.id, type: "sessionGetAnchorLocations", success: !result.error,
          anchorLocations: result.anchorLocations, error: result.error };
        break;
      }

      case "sessionGetPackageManifest": {
        const result = handleSessionGetPackageManifest(
          request as WorkerSessionGetPackageManifestRequest
        );
        response = {
          id: request.id,
          type: "sessionGetPackageManifest",
          success: !result.error,
          manifest: result.manifest,
          error: result.error,
        };
        break;
      }

      case "sessionGetSemanticChanges": {
        const result = handleSessionGetSemanticChanges(
          request as WorkerSessionGetSemanticChangesRequest
        );
        response = {
          id: request.id,
          type: "sessionGetSemanticChanges",
          success: !result.error,
          semanticChanges: result.semanticChanges,
          error: result.error,
        };
        break;
      }

      case "sessionVerifyDeliverable": {
        const result = handleSessionVerifyDeliverable(
          request as WorkerSessionVerifyDeliverableRequest
        );
        response = {
          id: request.id,
          type: "sessionVerifyDeliverable",
          success: !result.error,
          verification: result.verification,
          error: result.error,
        };
        break;
      }

      case "sessionClose": {
        const sessionCloseRequest = request as WorkerSessionCloseRequest;
        const result = handleSessionClose(sessionCloseRequest);
        response = {
          id: request.id,
          type: "sessionClose",
          success: !result.error,
          error: result.error,
        };
        break;
      }

      case "sessionAddAnnotation": {
        const addAnnotRequest = request as WorkerSessionAddAnnotationRequest;
        const result = handleSessionAddAnnotation(addAnnotRequest);
        response = {
          id: request.id,
          type: "sessionAddAnnotation",
          success: !result.error,
          result: result.result,
          error: result.error,
        };
        break;
      }

      case "sessionRemoveAnnotation": {
        const removeAnnotRequest = request as WorkerSessionRemoveAnnotationRequest;
        const result = handleSessionRemoveAnnotation(removeAnnotRequest);
        response = {
          id: request.id,
          type: "sessionRemoveAnnotation",
          success: !result.error,
          result: result.result,
          error: result.error,
        };
        break;
      }

      case "sessionUpdateAnnotation": {
        const updateAnnotRequest = request as WorkerSessionUpdateAnnotationRequest;
        const result = handleSessionUpdateAnnotation(updateAnnotRequest);
        response = {
          id: request.id,
          type: "sessionUpdateAnnotation",
          success: !result.error,
          result: result.result,
          error: result.error,
        };
        break;
      }

      case "sessionMoveAnnotation": {
        const moveAnnotRequest = request as WorkerSessionMoveAnnotationRequest;
        const result = handleSessionMoveAnnotation(moveAnnotRequest);
        response = {
          id: request.id,
          type: "sessionMoveAnnotation",
          success: !result.error,
          result: result.result,
          error: result.error,
        };
        break;
      }

      default: {
        // This should never happen due to type narrowing, but handle gracefully
        const unknownRequest = request as { id: string; type: string };
        self.postMessage({
          id: unknownRequest.id,
          type: unknownRequest.type,
          success: false,
          error: `Unknown request type: ${unknownRequest.type}`,
        });
        return;
      }
    }

    self.postMessage(response);
  } catch (error) {
    // Catch-all for unexpected errors
    self.postMessage({
      id: request.id,
      type: request.type,
      success: false,
      error: String(error),
      errorCode: "internal_error",
    } as WorkerResponse);
  }
});

// Signal that the worker is ready
self.postMessage({ type: "ready" });
