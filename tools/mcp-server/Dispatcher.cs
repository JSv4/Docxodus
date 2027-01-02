#nullable enable

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Docxodus;
using Docxodus.Internal;
using Docxodus.Verification;

namespace Docxodus.McpServer;

/// <summary>
/// Tool name (+ <c>action</c> discriminator, for the grouped-intent tools) → Docxodus API
/// routing. Every method here parses the <c>arguments</c> object of an MCP <c>tools/call</c>
/// request and returns the JSON fragment to embed as the tool result's text content — mirrors
/// <c>tools/python-host/Dispatcher.cs</c>'s op-routing style, just keyed by (tool, action)
/// instead of a flat op-name string, because the tool surface here groups many Docxodus ops
/// under one MCP tool per functional category (see docs/architecture/docx_agent_server.md).
///
/// Argument problems, unknown sessions, and underlying exceptions all become
/// <see cref="McpToolException"/> here — <c>Program.cs</c> catches them uniformly and reports
/// them as an MCP tool result with <c>isError: true</c> rather than a JSON-RPC protocol error,
/// per the MCP convention that business-level tool failures belong in the result, not the
/// envelope.
/// </summary>
internal static partial class Dispatcher
{
    public static string Call(SessionStore store, string tool, JsonElement args)
    {
        // Transaction identities belong only to an applying batch. Rejecting the property at
        // this central seam also covers future direct tools instead of silently ignoring it.
        if (tool != "docxodus_mutations"
            && args.ValueKind == JsonValueKind.Object
            && args.TryGetProperty("transactionId", out _))
            throw new McpToolException(
                "transactionId is only valid on a mutating docxodus_mutations batch");

        if (tool == "docxodus_open") return Open(store, args);
        if (tool == "docxodus_close") return Close(store, args);
        // Sessionless: compare reads and writes stored documents only, so it neither needs nor
        // serializes against an open session — the output is opened like any other file.
        if (tool == "docxodus_compare") return Compare(store, args);
        // Sessionless: receipt verification reads a portable JSON receipt (and optionally
        // stored artifact files) — no document session is involved.
        if (tool == "docxodus_verify_receipt") return VerifyReceipt(store, args);
        // Static capability discovery has no document state to serialize against.
        if (tool == "docxodus_images" && OptStr(args, "action") == "capabilities")
            return Images(store, args);

        // Session-bound calls are synchronous from lookup through serialized response creation.
        // This includes reads and saves, because their relative order with a mutation/replay is
        // observable, and makes HTTP's request-level concurrency safe without transport locks.
        var sessionId = Str(args, "sessionId");
        return store.Dispatch(sessionId, () =>
        {
            // A direct mutating call is described to the session's delivery evidence recorder
            // before it runs (issue #748), so its version step is attributed to this request
            // rather than recorded as an unlabeled mutation. Batches describe their own steps;
            // undo/redo are lineage the core records itself.
            if (DescribedMutation(tool, args) is { } described)
                return WithDeliveryEvidence(store, args, described, () => Invoke(store, tool, args));
            return Invoke(store, tool, args);
        });
    }

    private static string Invoke(SessionStore store, string tool, JsonElement args) =>
        tool switch
        {
            "docxodus_save" => Save(store, args),
            "docxodus_get_content" => GetContent(store, args),
            "docxodus_history" => HistoryTool.Execute(store, Session(store, args), args),
            "docxodus_preview" => Preview(store, args),
            "docxodus_pagination" => Pagination(store, args),
            "docxodus_search" => Search(store, args),
            "docxodus_edit" => Edit(store, args),
            "docxodus_format" => Format(store, args),
            "docxodus_create" => Create(store, args),
            "docxodus_list" => ListTool(store, args),
            "docxodus_comment" => Comment(store, args),
            "docxodus_links" => Links(store, args),
            "docxodus_images" => Images(store, args),
            "docxodus_content_controls" => ContentControls(store, args),
            "docxodus_annotate" => Annotate(store, args),
            "docxodus_track_changes" => TrackChanges(store, args),
            "docxodus_mutations" => Mutations(store, args),
            "docxodus_deliver" => DeliveryTool.Execute(store, Session(store, args), args),
            "docxodus_table" => Table(store, args),
            _ => throw new McpToolException($"unknown tool: {tool}"),
        };

    private static readonly string[] AnnotationMutations = { "add", "update", "remove", "move" };

    /// <summary>The evidence description of a direct call that is a known document mutation, else null.</summary>
    private static string? DescribedMutation(string tool, JsonElement args)
    {
        var action = OptStr(args, "action");
        if (action is null) return null;
        bool mutation = tool == "docxodus_annotate"
            ? AnnotationMutations.Contains(action)
            : tool != "docxodus_mutations" && ValidateMutationBatchAction(tool, action) is null;
        if (!mutation) return null;
        return "[{\"tool\":" + JsonRpcIo.JsonString(tool) + ",\"action\":" + JsonRpcIo.JsonString(action)
            + ",\"args\":" + WithoutSessionId(args) + "}]";
    }

    private static string WithDeliveryEvidence(
        SessionStore store, JsonElement args, string described, Func<string> run)
    {
        var handle = Session(store, args).Handle;
        if (!DocxSessionOps.BeginDeliveryEvidence(handle, described, MutationBatchMode.Atomic, null))
            return run();
        string response;
        try
        {
            response = run();
        }
        catch
        {
            DocxSessionOps.AbandonDeliveryEvidence(handle);
            throw;
        }
        DocxSessionOps.CompleteDeliveryEvidenceDirect(handle, response);
        return response;
    }

    /// <summary>The request as the receipt records it: the session id is transport routing, not part of the request.</summary>
    private static string WithoutSessionId(JsonElement args)
    {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            foreach (var property in args.EnumerateObject())
            {
                if (property.NameEquals("sessionId")) continue;
                property.WriteTo(writer);
            }
            writer.WriteEndObject();
        }
        return System.Text.Encoding.UTF8.GetString(buffer.ToArray());
    }

    // ─── Lifecycle ──────────────────────────────────────────────────────

    private static string Open(SessionStore store, JsonElement args)
    {
        // Resolve THROUGH the store: this is where an out-of-scope location is rejected, and the
        // canonical form it returns is what the session records for a later write-back.
        var location = store.Documents.Resolve(Str(args, "path"));
        bool create = BoolOpt(args, "create", false);
        bool overwrite = BoolOpt(args, "overwrite", false);
        if (!create)
        {
            foreach (var name in new[] { "content", "documentOptions", "overwrite" })
                if (args.TryGetProperty(name, out var given) && given.ValueKind is not (JsonValueKind.Null or JsonValueKind.False))
                    throw new McpToolException($"\"{name}\" is for a new document; pass create: true with it");
            if (!store.Documents.Exists(location))
                throw new McpToolException($"could not read '{location}': there is no document there. To start a new one, pass create: true");
        }
        var bytes = create ? NewDocument(store, location, args, overwrite) : store.Documents.Read(location);

        var tracked = DocxSessionJson.ParseTrackedChangeMode(OptStr(args, "trackedChanges"));
        // Defaults come from the settings object, not repeated literals, so this surface cannot
        // drift from the .NET default the way the hardcoded undoDepth of 50 had.
        var settingDefaults = new DocxSessionSettings();
        var settings = new DocxSessionSettings
        {
            TrackedChanges = tracked,
            RevisionAuthor = OptStr(args, "revisionAuthor"),
            RevisionIdentities = args.TryGetProperty("revisionIdentities", out var identities)
                ? DocxSessionJson.ParseRevisionIdentities(identities.GetRawText()) : null,
            UndoDepth = IntOpt(args, "undoDepth", settingDefaults.UndoDepth),
            UndoMemoryBudgetBytes = LongOpt(
                args, "undoMemoryBudgetBytes", settingDefaults.UndoMemoryBudgetBytes),
            PersistAnchorIds = BoolOpt(args, "persistAnchorIds", false),
            // A long-lived server can opt out of retaining every session's opening package;
            // semantic_changes and the markdown diff then refuse with the setting's name.
            CaptureInitialProjection = BoolOpt(
                args, "captureInitialProjection", settingDefaults.CaptureInitialProjection),
            CaptureDeliveryEvidence = BoolOpt(
                args, "captureDeliveryEvidence", settingDefaults.CaptureDeliveryEvidence),
        };

        var session = store.Open(bytes, location, settings, refuseOverwrite: create && !overwrite);
        return $"{{\"sessionId\":{JsonRpcIo.JsonString(session.Id)},\"path\":{JsonRpcIo.JsonString(location)}"
            + (create ? ",\"created\":true}" : "}");
    }

    /// <summary>The bytes of a new document: blank, or holding the content asked for. Nothing is written
    /// until <c>docxodus_save</c>, which checks again that it replaces no file.</summary>
    private static byte[] NewDocument(SessionStore store, string location, JsonElement args, bool overwrite)
    {
        if (!overwrite && store.Documents.Exists(location))
            throw new McpToolException($"'{location}' already exists, so there is no new document to create there. "
                + "Open it without create to edit it, use another path, or pass overwrite: true to replace it when you save.");
        var content = RawOrNull(args, "content");
        var options = RawOrNull(args, "documentOptions");
        try
        {
            return content is null && options is null
                ? DocxSessionOps.CreateBlankDocx() : DocxSessionOps.CreateDocx(content, options);
        }
        catch (ArgumentException ex)
        {
            throw new McpToolException(ex.Message);
        }
    }

    /// <summary>A structured argument of any kind, as JSON; null when it is absent or null.</summary>
    private static string? RawOrNull(JsonElement args, string name) =>
        args.TryGetProperty(name, out var value) && value.ValueKind != JsonValueKind.Null ? value.GetRawText() : null;

    private static string Save(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        // An explicit destination is re-resolved (so it is scope-checked like any other location);
        // the recorded one already is.
        var destination = OptStr(args, "path") is { } requested
            ? store.Documents.Resolve(requested)
            : session.Location
              ?? throw new McpToolException("session was not opened from a location; pass \"path\" explicitly");

        // Tri-state: absent → the session's open-time PersistAnchorIds; explicit true/false
        // overrides it for this save only (true = anchor-stable checkpoint, false = clean
        // deliverable from a session that was opened anchor-stable).
        var bytes = OptBool(args, "persistAnchorIds") is { } persist
            ? DocxSessionOps.Save(session.Handle, persist)
            : DocxSessionOps.Save(session.Handle);
        if (session.OwnFiles is { } own) WriteOwn(store.Documents, own, destination, bytes);
        else store.Documents.Write(destination, bytes);
        return $"{{\"path\":{JsonRpcIo.JsonString(destination)},\"bytesWritten\":{bytes.Length}}}";
    }

    /// <summary>Save a new document where there is no file, or over one this session saved itself and no
    /// one has changed since.</summary>
    private static void WriteOwn(IDocumentStore documents, Dictionary<string, string?> own, string destination, byte[] bytes)
    {
        static string Digest(byte[] content) => Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(content));
        if (own.TryGetValue(destination, out var written) && documents.Exists(destination))
        {
            if (written is not null && Digest(documents.Read(destination)) != written)
                throw new McpToolException($"'{destination}' has changed since this session saved it, and a new document "
                    + "never replaces a file unasked. Save to another path, or open that file to edit it.");
            own[destination] = null;
            documents.Write(destination, bytes);
        }
        else
        {
            documents.WriteNew(destination, bytes);
        }
        own[destination] = Digest(bytes);
    }

    /// <summary>
    /// The full verification request (issue #747) in the shared wire shape, with one MCP
    /// addition: a companion artifact may name a <c>path</c> instead of <c>bytesB64</c>. Paths
    /// resolve through the configured document store, so an artifact outside its scope is
    /// refused there, and the bytes are read only after the request's own artifact-count limit
    /// (default or caller-supplied) admits the entry.
    /// </summary>
    private static string? VerificationRequestJson(SessionStore store, JsonElement args)
    {
        if (!args.TryGetProperty("verification", out var request) || request.ValueKind == JsonValueKind.Null)
            return null;
        if (request.ValueKind != JsonValueKind.Object)
            throw new McpToolException("verification must be an object");
        if (!request.TryGetProperty("companionArtifacts", out var artifacts)
            || artifacts.ValueKind != JsonValueKind.Array)
            return request.GetRawText();

        var limit = new Verification.DeliverableVerificationOptions().MaxCompanionArtifacts;
        if (request.TryGetProperty("options", out var options)
            && options.ValueKind == JsonValueKind.Object
            && options.TryGetProperty("maxCompanionArtifacts", out var configured)
            && configured.TryGetInt32(out var configuredLimit))
            limit = configuredLimit;
        if (artifacts.GetArrayLength() > limit)
            throw new McpToolException(
                $"verification.companionArtifacts has {artifacts.GetArrayLength()} entries, more than maxCompanionArtifacts ({limit})");

        var rewritten = new List<Dictionary<string, JsonElement>>();
        foreach (var artifact in artifacts.EnumerateArray())
        {
            if (artifact.ValueKind != JsonValueKind.Object)
                throw new McpToolException("verification.companionArtifacts entries must be objects");
            var fields = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(artifact.GetRawText())!;
            if (fields.Remove("path", out var pathValue))
            {
                if (fields.ContainsKey("bytesB64"))
                    throw new McpToolException("a companion artifact takes either path or bytesB64, not both");
                var path = pathValue.GetString();
                if (string.IsNullOrWhiteSpace(path))
                    throw new McpToolException("companion artifact path must be a non-empty string");
                fields["bytesB64"] = JsonSerializer.SerializeToElement(
                    Convert.ToBase64String(store.Documents.Read(store.Documents.Resolve(path))));
            }
            rewritten.Add(fields);
        }
        var envelope = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(request.GetRawText())!;
        envelope["companionArtifacts"] = JsonSerializer.SerializeToElement(rewritten);
        return JsonSerializer.Serialize(envelope);
    }

    private static string Close(SessionStore store, JsonElement args)
    {
        store.Close(Str(args, "sessionId"));
        return "{\"closed\":true}";
    }

    // ─── Content ────────────────────────────────────────────────────────

    private static string GetContent(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        var format = Str(args, "format");
        var anchorId = OptStr(args, "anchorId");
        var citation = DocxSessionJson.ParsePageCitationRequest(args);

        switch (format)
        {
            case "verification":
                // Verification, like manifest and semantic_changes, always covers the complete
                // logical package. Reject the property itself so null/non-string values cannot
                // silently turn an invalid scoped request into a whole-document response.
                if (args.TryGetProperty("anchorId", out _))
                    throw new McpToolException(
                        "verification is document-wide and does not accept anchorId");
                return VerificationRequestJson(store, args) is { } verificationRequest
                    ? DocxSessionOps.VerifyDeliverable(session.Handle, verificationRequest)
                    : DocxSessionOps.VerifyDeliverable(session.Handle);

            case "manifest":
                // Manifest is intentionally package-wide. Reject the property itself rather than
                // only a successfully parsed string: OptStr maps null and non-string JSON values
                // to null, which otherwise lets a forbidden anchorId slip through silently.
                if (args.TryGetProperty("anchorId", out _))
                    throw new FormatException(
                        "anchorId is not supported when format is manifest; manifests describe the complete package");
                return VerificationOps.GetPackageManifest(session.Handle);

            case "markdown":
                return anchorId is null
                    ? DocxSessionOps.Project(session.Handle)
                    : DocxSessionOps.ProjectAnchor(session.Handle, anchorId,
                        ProjectionDepth.SubtreeAndFollowingSiblings, citation);

            case "text":
            {
                var projectionJson = anchorId is null
                    ? DocxSessionOps.Project(session.Handle)
                    : DocxSessionOps.ProjectAnchor(session.Handle, anchorId,
                        ProjectionDepth.SubtreeAndFollowingSiblings, citation);
                using var doc = JsonDocument.Parse(projectionJson);
                var markdown = doc.RootElement.GetProperty("markdown").GetString() ?? string.Empty;
                return $"{{\"text\":{JsonRpcIo.JsonString(StripMarkdownSyntax(markdown))}}}";
            }

            case "html":
                return $"{{\"html\":{JsonRpcIo.JsonString(
                    anchorId is null
                        ? DocxSessionOps.RenderHtml(session.Handle, "docx-", false, false, 1.0,
                            renderTrackedChanges: true)
                        : DocxSessionOps.RenderBlockHtml(session.Handle, anchorId, "docx-", false,
                            renderTrackedChanges: true))}}}";

            case "blocks":
            {
                var projectionJson = DocxSessionOps.Project(session.Handle);
                using var doc = JsonDocument.Parse(projectionJson);
                var ids = new List<string>();
                foreach (var prop in doc.RootElement.GetProperty("anchorIndex").EnumerateObject())
                    ids.Add(prop.Name);
                return $"{{\"blocks\":{DocxSessionOps.GetBlockMetadatas(session.Handle, ids)}}}";
            }

            case "info":
            {
                var editSummary = DocxSessionOps.GetEditSummary(session.Handle);
                string sectionInfo = "null";
                if (anchorId is not null)
                {
                    sectionInfo = DocxSessionOps.GetSectionInfo(session.Handle, anchorId);
                }
                else
                {
                    var projectionJson = DocxSessionOps.Project(session.Handle);
                    using var doc = JsonDocument.Parse(projectionJson);
                    foreach (var prop in doc.RootElement.GetProperty("anchorIndex").EnumerateObject())
                    {
                        var kind = prop.Value.GetProperty("kind").GetString();
                        var scope = prop.Value.GetProperty("scope").GetString();
                        if (scope != "body" || kind is not ("p" or "h" or "li")) continue;
                        sectionInfo = DocxSessionOps.GetSectionInfo(session.Handle, prop.Name);
                        break;
                    }
                }
                return $"{{\"version\":{DocxSessionOps.GetVersion(session.Handle)},\"editSummary\":{editSummary},\"sectionInfo\":{sectionInfo}}}";
            }

            case "version":
                return DocxSessionOps.GetVersionJson(session.Handle);

            case "anchor_locations":
                if (args.TryGetProperty("anchorId", out _))
                    throw new McpToolException("anchor_locations takes anchorIds, not anchorId");
                return DocxSessionOps.GetAnchorLocations(session.Handle,
                    DocxSessionJson.ParseAnchorLocationIds(args.TryGetProperty("anchorIds", out var locationIds) ? locationIds : null));

            case "semantic_changes":
                // This read is package-wide. Reject the property itself, including null and
                // non-string values, rather than letting OptStr turn an invalid scoped request
                // into an apparently successful whole-document response.
                if (args.TryGetProperty("anchorId", out _))
                    throw new McpToolException("semantic_changes is document-wide and does not accept anchorId");
                return DocxSessionOps.GetSemanticChanges(session.Handle);

            case "check_preconditions":
                return DocxSessionOps.CheckPreconditions(
                    session.Handle, ParsePreconditions(args, OptStr(args, "anchorId")));

            case "styles":
                return $"{{\"styles\":{DocxSessionOps.ListStyles(session.Handle)}}}";

            case "outline":
                return $"{{\"outline\":{DocxSessionOps.ListOutline(session.Handle)}}}";

            case "formatting":
                if (anchorId is null)
                    throw new McpToolException("formatting requires anchorId");
                return $"{{\"formatting\":{DocxSessionOps.GetFormatting(session.Handle, anchorId)}}}";

            case "spans":
                if (anchorId is null)
                    throw new McpToolException("spans requires anchorId");
                return $"{{\"spans\":{DocxSessionOps.ListInlineSpans(session.Handle, anchorId)}}}";

            default:
                throw new McpToolException($"unknown format: {format}");
        }
    }

    /// <summary>Render for the inline preview widget (MCP Apps / ChatGPT). Same converter
    /// profile as get_content's html format; the html field is lifted out of the model-visible
    /// result by <see cref="UiResources.WrapToolResult"/>, so its size here is harmless.</summary>
    private static string Preview(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        var anchorId = OptStr(args, "anchorId");
        var citationRequest = DocxSessionJson.ParsePageCitationRequest(args);
        var citationJson = anchorId is not null && citationRequest is not null
            ? DocxSessionOps.GetPageCitation(session.Handle, anchorId, citationRequest)
            : null;
        var hasPhysicalCitation = false;
        if (citationJson is not null)
        {
            using var citationDoc = JsonDocument.Parse(citationJson);
            hasPhysicalCitation = citationDoc.RootElement.GetProperty("availability").GetString()
                == "available";
        }
        // A cited preview carries paginated converter staging so the browser widget can project
        // the exact registered page geometry without inventing layout. Ordinary preview remains
        // the established lightweight continuous/block render.
        var html = hasPhysicalCitation
            ? DocxSessionOps.RenderHtml(session.Handle, "docx-", false, true, 1.0)
            : anchorId is null
                ? DocxSessionOps.RenderHtml(session.Handle, "docx-", false, false, 1.0)
                : DocxSessionOps.RenderBlockHtml(session.Handle, anchorId, "docx-", false);
        return $"{{\"sessionId\":{JsonRpcIo.JsonString(session.Id)}"
            + (anchorId is null ? "" : $",\"anchorId\":{JsonRpcIo.JsonString(anchorId)}")
            + (citationJson is null ? "" : $",\"citation\":{citationJson}")
            + (hasPhysicalCitation
                ? ",\"pageNavigation\":\"available_registered_map\""
                : ",\"pageNavigation\":\"unavailable_continuous_preview\"")
            + $",\"html\":{JsonRpcIo.JsonString(html)}}}";
    }

    private static string Pagination(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return Str(args, "action") switch
        {
            "register" => DocxSessionOps.RegisterPageMap(
                session.Handle,
                DocxSessionJson.ParsePageMap(Object(args, "pageMap")),
                OptStr(args, "expectedRendererFingerprint")),
            "status" => DocxSessionOps.GetPageMapStatus(
                session.Handle, DocxSessionJson.ParsePageCitationRequest(args)),
            "cite" => DocxSessionOps.GetPageCitation(
                session.Handle, Str(args, "anchorId"),
                DocxSessionJson.ParsePageCitationRequest(args)
                    ?? throw new McpToolException("cite requires citation {documentVersion, rendererFingerprint}")),
            _ => throw new McpToolException("unknown pagination action"),
        };
    }

    /// <summary>
    /// Best-effort plain-text approximation of a markdown projection: unescapes the projector's
    /// backslash-escaped punctuation, then strips ATX heading markers, emphasis/strike/code
    /// delimiters, and link syntax. Not a full markdown parser — good enough for an agent that
    /// wants prose without markup, not for round-tripping. Use format "markdown" for anything
    /// that needs to survive a write-back.
    /// </summary>
    private static string StripMarkdownSyntax(string markdown)
    {
        var s = Regex.Replace(markdown, @"\\([-*_`~\\\[\]()#+.!])", "$1");
        s = Regex.Replace(s, @"(?m)^(\s*)#{1,6}\s+", "$1");
        s = Regex.Replace(s, @"(?m)^(\s*)[-*]\s+", "$1");
        s = Regex.Replace(s, @"(?m)^(\s*)\d+\.\s+", "$1");
        s = Regex.Replace(s, @"\*\*(.+?)\*\*", "$1");
        s = Regex.Replace(s, @"~~(.+?)~~", "$1");
        s = Regex.Replace(s, @"`(.+?)`", "$1");
        s = Regex.Replace(s, @"\*(.+?)\*", "$1");
        s = Regex.Replace(s, @"\[([^\]]+)\]\([^)]+\)", "$1");
        return s;
    }

    // ─── Search ─────────────────────────────────────────────────────────

    private static string Search(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        var mode = Str(args, "mode");
        var query = Str(args, "query");
        var caseSensitive = BoolOpt(args, "caseSensitive", false);
        var maxResults = OptInt(args, "maxResults");
        var citation = DocxSessionJson.ParsePageCitationRequest(args);
        var grep = new GrepRequest
        {
            RegexOptions = caseSensitive ? RegexOptions.None : RegexOptions.IgnoreCase,
            Scope = ParseSearchScope(OptStr(args, "scope")),
            ContextChars = OptInt(args, "contextChars"),
            CitationRequest = citation,
            MaxResults = maxResults,
        };

        string matchesJson = mode switch
        {
            "text" => DocxSessionOps.Grep(session.Handle, Regex.Escape(query), grep),
            "regex" => DocxSessionOps.Grep(session.Handle, query, grep),
            "kind" => DocxSessionOps.FindByKind(session.Handle, query, null, citation, maxResults),
            "annotation" => DocxSessionOps.FindByAnnotation(session.Handle, query, citation, maxResults),
            "bookmark" => DocxSessionOps.FindByBookmark(session.Handle, query, citation, maxResults),
            _ => throw new McpToolException($"unknown search mode: {mode}"),
        };
        return $"{{\"matches\":{matchesJson}}}";
    }

    /// <summary>Translate the MCP search vocabulary onto the engine's flag set. Omitted scope
    /// intentionally remains body-only: widening the historical default would make an existing
    /// query start returning repeated running-story text from every header/footer part.</summary>
    private static ProjectionScopes ParseSearchScope(string? scope) => scope switch
    {
        null or "body" => ProjectionScopes.Body,
        "headers" => ProjectionScopes.Headers,
        "footers" => ProjectionScopes.Footers,
        "header_footer" => ProjectionScopes.Headers | ProjectionScopes.Footers,
        "all" => ProjectionScopes.All,
        _ => throw new McpToolException($"unknown search scope: {scope}"),
    };

    // ─── Edit ───────────────────────────────────────────────────────────

    private static string Edit(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunEditAction(session, Str(args, "action"), args);
    }

    /// <summary>Shared by <see cref="Edit"/> and <see cref="Mutations"/> (batched steps route
    /// through the same per-tool functions so there's exactly one place each action's argument
    /// parsing lives).</summary>
    private static string RunEditAction(DocSession session, string action, JsonElement args)
    {
        var preconditions = ParsePreconditions(args, MutationTarget(args));
        if (action == "undo")
            return preconditions is null
                ? BoolResult(DocxSessionOps.Undo(session.Handle))
                : DocxSessionOps.UndoChecked(session.Handle, preconditions);
        if (action == "redo")
            return preconditions is null
                ? BoolResult(DocxSessionOps.Redo(session.Handle))
                : DocxSessionOps.RedoChecked(session.Handle, preconditions);
        return Guarded(session, preconditions, () => action switch
        {
        "insert_paragraph" => DocxSessionOps.InsertParagraph(
            session.Handle, Str(args, "anchorId"), ParsePos(args), Str(args, "markdown")),
        "replace_text" => DocxSessionOps.ReplaceText(session.Handle, Str(args, "anchorId"), Str(args, "markdown")),
        "replace_text_at_span_with_format" => DocxSessionOps.ReplaceTextAtSpanWithFormat(
            session.Handle, Str(args, "anchorId"), Int(args, "spanStart"), Int(args, "spanLength"),
            Str(args, "replace"), ParseFormatOp(args), preconditions,
            DocxSessionJson.ParseDeletedTextSide(OptStr(args, "deletedTextSide"))),
        "replace_text_range" => DocxSessionOps.ReplaceTextRange(
            session.Handle, Str(args, "anchorId"), Str(args, "find"), Str(args, "replace"),
            DocxSessionJson.ParseReplaceOptions(ObjectArguments.Read(args, "docxodus_edit", "replace_text_range")),
            preconditions),
        "delete_block" => DocxSessionOps.DeleteBlock(session.Handle, Str(args, "anchorId")),
        "move_block" => DocxSessionOps.MoveBlock(
            session.Handle, Str(args, "sourceAnchorId"), Str(args, "targetAnchorId"), ParsePos(args)),
        "move_block_range" => DocxSessionOps.MoveBlockRange(
            session.Handle, Str(args, "firstAnchorId"), Str(args, "lastAnchorId"), Str(args, "targetAnchorId"),
            ParsePos(args)),
        "delete_range" => DocxSessionOps.DeleteRange(
            session.Handle, Str(args, "fromAnchorId"), Str(args, "toAnchorIdExclusive")),
        "delete_section" => DocxSessionOps.DeleteSection(session.Handle, Str(args, "headingAnchorId")),
        "update_fields" => DocxSessionOps.UpdateFields(session.Handle, args.GetRawText()),
        "split_paragraph" => DocxSessionOps.SplitParagraph(
            session.Handle, Str(args, "anchorId"), Int(args, "characterOffset"),
            deletedTextSide: DocxSessionJson.ParseDeletedTextSide(OptStr(args, "deletedTextSide"))),
        "merge_paragraphs" => DocxSessionOps.MergeParagraphs(
            session.Handle, Str(args, "anchorId"), Str(args, "secondAnchorId")),
        _ => throw new McpToolException($"unknown docxodus_edit action: {action}"),
        });
    }

    private static bool IsMutatingEditAction(string action) => action is not ("undo" or "redo");

    private static string BoolResult(bool value) => value ? "{\"success\":true}" : "{\"success\":false}";

    // ─── Format ─────────────────────────────────────────────────────────

    private static string Format(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunFormatAction(session, Str(args, "action"), args);
    }

    private static string RunFormatAction(DocSession session, string action, JsonElement args)
    {
        if (action == "get_tab_stops")
            return DocxSessionOps.GetTabStops(session.Handle, Str(args, "anchorId"));
        return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () => action switch
        {
        "apply_format" => DocxSessionOps.ApplyFormat(
            session.Handle, Str(args, "anchorId"), ParseSpan(args, "span"), ParseFormatOp(args)),
        "apply_format_by_substring" => DocxSessionOps.ApplyFormatBySubstring(
            session.Handle, Str(args, "anchorId"), Str(args, "substring"), ParseFormatOp(args)),
        "set_paragraph_style" => DocxSessionOps.SetParagraphStyle(
            session.Handle, Str(args, "anchorId"), Str(args, "styleId")),
        "set_paragraph_format" => DocxSessionOps.SetParagraphFormat(
            session.Handle, Str(args, "anchorId"), ParseParagraphFormatOp(args)),
        "set_list_level" => DocxSessionOps.SetListLevel(
            session.Handle, Str(args, "anchorId"), Int(args, "levelDelta")),
        "remove_list_membership" => DocxSessionOps.RemoveListMembership(session.Handle, Str(args, "anchorId")),
        "apply_list_format" => DocxSessionOps.ApplyListFormat(
            session.Handle, Str(args, "anchorId"), DocxSessionJson.ParseOptionalListFormat(OptStr(args, "listFormat"))),
        "set_tab_stops" => DocxSessionOps.SetTabStops(session.Handle, Str(args, "anchorId"), RawArray(args, "stops")),
        "set_default_tab_stop" => DocxSessionOps.SetDefaultTabStop(session.Handle, Int(args, "twips")),
        _ => throw new McpToolException($"unknown docxodus_format action: {action}"),
        });
    }

    // An omitted format reaches the facade as null, and DocxSessionOps applies its default (the
    // empty op) — issue #1024.
    private static FormatOp? ParseFormatOp(JsonElement args) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty("format", out var f) && f.ValueKind == JsonValueKind.Object
            ? DocxSessionJson.ParseFormatOp(f.GetRawText())
            : null;

    private static ParagraphFormatOp? ParseParagraphFormatOp(JsonElement args) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty("paragraphFormat", out var f) && f.ValueKind == JsonValueKind.Object
            ? DocxSessionJson.ParseParagraphFormatOp(f.GetRawText())
            : null;

    // ─── Create ─────────────────────────────────────────────────────────

    private static string Create(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunCreateAction(session, Str(args, "action"), args);
    }

    private static string RunCreateAction(DocSession session, string action, JsonElement args)
    {
        // A read beside the note-inserting actions, so it runs outside the mutation guard and is
        // neither a batch step nor recorded as delivery evidence.
        if (action == "list_notes")
            return $"{{\"notes\":{DocxSessionOps.ListNotes(session.Handle, RequiredBool(args, "endnotes"))}}}";
        return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () => action switch
        {
        "insert_content" => DocxSessionOps.InsertContent(
            session.Handle, OptionalStringValue(args, "anchorId"),
            DocxSessionJson.ParseOptionalPos(OptionalStringValue(args, "position")),
            RawOrNull(args, "content") ?? throw new McpToolException("missing required argument \"content\"")),
        "insert_paragraph" => DocxSessionOps.InsertParagraph(
            session.Handle, Str(args, "anchorId"), ParsePos(args), Str(args, "markdown")),
        "insert_heading" => DocxSessionOps.InsertParagraph(
            session.Handle, Str(args, "anchorId"), ParsePos(args),
            new string('#', Math.Clamp(Int(args, "level"), 1, 6)) + " " + Str(args, "text")),
        "insert_table" => DocxSessionOps.InsertTable(
            session.Handle, Str(args, "anchorId"), ParsePos(args), Int(args, "rows"), Int(args, "columns"),
            ObjectArguments.ReadJson(args, "docxodus_create", "insert_table")),
        "insert_horizontal_rule" => DocxSessionOps.InsertHorizontalRule(
            session.Handle, Str(args, "anchorId"), ParsePos(args), RuleEdgeJson(args)),
        "insert_footnote" => DocxSessionOps.InsertFootnote(
            session.Handle, Str(args, "anchorId"), Int(args, "characterOffset"), Str(args, "markdown")),
        "insert_endnote" => DocxSessionOps.InsertEndnote(
            session.Handle, Str(args, "anchorId"), Int(args, "characterOffset"), Str(args, "markdown")),
        "insert_page_number_field" => DocxSessionOps.InsertPageNumberField(
            session.Handle, Str(args, "anchorId"),
            DocxSessionJson.ParseOptionalPageNumberField(OptStr(args, "field")),
            DocxSessionJson.ParseNumberFormatOrNull(OptStr(args, "numberFormat"))),
        // Reference fields (issue #607). The switches are typed options here too: an agent asks
        // for "levels 1-3, hyperlinked", never for \o "1-3" \h.
        "insert_table_of_contents" => DocxSessionOps.InsertTableOfContents(
            session.Handle, Str(args, "anchorId"), DocxSessionJson.ParseOptionalPos(OptStr(args, "position")),
            DocxSessionJson.ParseTableOfContentsOptions(ObjectArguments.Read(args, "docxodus_create", "insert_table_of_contents"))),
        "insert_table_of_figures" => DocxSessionOps.InsertTableOfFigures(
            session.Handle, Str(args, "anchorId"), DocxSessionJson.ParseOptionalPos(OptStr(args, "position")),
            DocxSessionJson.ParseTableOfFiguresOptions(ObjectArguments.Read(args, "docxodus_create", "insert_table_of_figures"))),
        "insert_table_of_authorities" => DocxSessionOps.InsertTableOfAuthorities(
            session.Handle, Str(args, "anchorId"), DocxSessionJson.ParseOptionalPos(OptStr(args, "position")),
            DocxSessionJson.ParseTableOfAuthoritiesOptions(ObjectArguments.Read(args, "docxodus_create", "insert_table_of_authorities"))),
        "set_header_text" => DocxSessionOps.SetHeaderText(
            session.Handle, Str(args, "bodyAnchorId"),
            DocxSessionJson.ParseHeaderFooterKind(Str(args, "kind")), Str(args, "markdown")),
        "set_footer_text" => DocxSessionOps.SetFooterText(
            session.Handle, Str(args, "bodyAnchorId"),
            DocxSessionJson.ParseHeaderFooterKind(Str(args, "kind")), Str(args, "markdown")),
        "ensure_header_footer_visible" => DocxSessionOps.EnsureHeaderFooterVisible(
            session.Handle, Str(args, "bodyAnchorId"),
            DocxSessionJson.ParseHeaderFooterKind(Str(args, "kind"))),
        // Section layout (issue #1026): the op objects are taken whole, under the canonical name.
        "set_page_setup" => DocxSessionOps.SetPageSetup(
            session.Handle, Str(args, "anchorId"), (OptionalObject(args, "op") is { } setup ? DocxSessionJson.ParsePageSetupOp(setup) : null)),
        "set_page_numbering" => DocxSessionOps.SetPageNumbering(
            session.Handle, Str(args, "anchorId"), (OptionalObject(args, "op") is { } numbering ? DocxSessionJson.ParsePageNumberingOp(numbering) : null)),
        "clear_page_numbering" => DocxSessionOps.ClearPageNumbering(session.Handle, Str(args, "anchorId")),
        "set_header_footer_kind_enabled" => DocxSessionOps.SetHeaderFooterKindEnabled(
            session.Handle, Str(args, "anchorId"), Str(args, "kind"), RequiredBool(args, "enabled")),
        _ => throw new McpToolException($"unknown docxodus_create action: {action}"),
        });
    }

    /// <summary>The rule's border edge as the facade takes it: "" (no edge, the default rule) when
    /// the caller set no field.</summary>
    private static string RuleEdgeJson(JsonElement args)
    {
        var rule = ObjectArguments.Read(args, "docxodus_create", "insert_horizontal_rule");
        return rule.EnumerateObject().Any() ? rule.GetRawText() : "";
    }

    // ─── List ───────────────────────────────────────────────────────────

    private static string ListTool(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunListAction(session, Str(args, "action"), args);
    }

    private static string RunListAction(DocSession session, string action, JsonElement args)
    {
        if (action == "get_membership")
            return DocxSessionOps.GetListMembership(session.Handle, Str(args, "anchorId"));
        if (action == "get_levels")
            return DocxSessionOps.GetListLevels(session.Handle, Str(args, "anchorId"));
        return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () => action switch
        {
        "apply_format" => DocxSessionOps.ApplyListFormat(
            session.Handle, Str(args, "anchorId"), DocxSessionJson.ParseOptionalListFormat(OptStr(args, "listFormat"))),
        "apply_format_range" => DocxSessionOps.ApplyListFormatRange(
            session.Handle, Str(args, "firstAnchorId"), Str(args, "lastAnchorId"),
            DocxSessionJson.ParseOptionalListFormat(OptStr(args, "listFormat"))),
        "set_level" => DocxSessionOps.SetListLevel(session.Handle, Str(args, "anchorId"), Int(args, "levelDelta")),
        "set_start" => DocxSessionOps.SetListStartOverride(
            session.Handle, Str(args, "anchorId"), Int(args, "startValue")),
        "clear_start" => DocxSessionOps.ClearListStartOverride(session.Handle, Str(args, "anchorId")),
        "remove" => DocxSessionOps.RemoveListMembership(session.Handle, Str(args, "anchorId")),
        "set_levels" => DocxSessionOps.SetListLevels(session.Handle, Str(args, "anchorId"), ListLevelSpecs(args)),
        "continue" => DocxSessionOps.ContinueNumbering(session.Handle, Str(args, "anchorId")),
        "set_membership" => DocxSessionOps.SetListMembership(
            session.Handle, Str(args, "anchorId"), Int(args, "numId"), Int(args, "level")),
        _ => throw new McpToolException($"unknown docxodus_list action: {action}"),
        });
    }

    private static bool IsMutatingListAction(string action) => action is not ("get_membership" or "get_levels");

    /// <summary>The <c>levels</c> argument: an array of list level objects.</summary>
    private static IReadOnlyList<ListLevelSpec> ListLevelSpecs(JsonElement args)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty("levels", out var v) || v.ValueKind != JsonValueKind.Array)
            throw new McpToolException("missing required array argument \"levels\"");
        try { return DocxSessionJson.ParseListLevelSpecs(v.GetRawText()); }
        catch (Exception ex) when (ex is ArgumentException or FormatException or InvalidOperationException or JsonException)
        { throw new McpToolException($"invalid \"levels\": {ex.Message}"); }
    }

    // ─── Comment (native Word comments, issue #300) ────────────────────

    private static string Comment(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunCommentAction(session, Str(args, "action"), args);
    }

    private static string RunCommentAction(DocSession session, string action, JsonElement args)
    {
        // The argument parsing is generated from tools/op-descriptions/comments.json
        // (Generated/CommentsOps.cs); this shell adds the list envelope and the guard.
        if (action == "list")
            return $"{{\"comments\":{RunGeneratedCommentsAction(session.Handle, "docxodus_comment", action, args)}}}";
        return Guarded(session, ParsePreconditions(args, MutationTarget(args)),
            () => RunGeneratedCommentsAction(session.Handle, "docxodus_comment", action, args));
    }

    private static bool IsMutatingCommentAction(string action) => action != "list";

    // ─── Native hyperlinks / bookmarks (issue #451) ───────────────────

    private static string Links(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunLinksAction(session, Str(args, "action"), args);
    }

    private static string RunLinksAction(DocSession session, string action, JsonElement args) => action switch
    {
        "list_hyperlinks" => $"{{\"hyperlinks\":{DocxSessionOps.ListHyperlinks(session.Handle, Scopes(args))}}}",
        "add_hyperlink" => DocxSessionOps.AddHyperlink(session.Handle, Str(args, "anchorId"),
            Int(args, "startOffset"), Int(args, "length"), Str(args, "kind"), Str(args, "target")),
        "update_hyperlink" => DocxSessionOps.UpdateHyperlink(session.Handle,
            Str(args, "hyperlinkId"), Str(args, "kind"), Str(args, "target")),
        "remove_hyperlink" => DocxSessionOps.RemoveHyperlink(session.Handle, Str(args, "hyperlinkId")),
        "list_bookmarks" => $"{{\"bookmarks\":{DocxSessionOps.ListBookmarks(session.Handle, Scopes(args))}}}",
        "add_bookmark" => BookmarkRangeAction(session, args, move: false),
        "move_bookmark" => BookmarkRangeAction(session, args, move: true),
        "rename_bookmark" => DocxSessionOps.RenameBookmark(session.Handle, Str(args, "name"), Str(args, "newName")),
        "remove_bookmark" => DocxSessionOps.RemoveBookmark(session.Handle, Str(args, "name")),
        "add_reference_bookmark" => DocxSessionOps.AddReferenceBookmark(session.Handle, Str(args, "anchorId")),
        "insert_cross_reference" => DocxSessionOps.InsertCrossReference(session.Handle,
            Str(args, "anchorId"), Int(args, "characterOffset"), Str(args, "bookmarkName"),
            DocxSessionJson.ParseCrossReferenceOptions(
                ObjectArguments.Read(args, "docxodus_links", "insert_cross_reference"))),
        _ => throw new McpToolException($"unknown docxodus_links action: {action}"),
    };

    private static string BookmarkRangeAction(DocSession session, JsonElement args, bool move) =>
        move
            ? DocxSessionOps.MoveBookmark(session.Handle, Str(args, "name"),
                Str(args, "startAnchorId"), Int(args, "startOffset"),
                Str(args, "endAnchorId"), Int(args, "endOffset"))
            : DocxSessionOps.AddBookmark(session.Handle, Str(args, "name"),
                Str(args, "startAnchorId"), Int(args, "startOffset"),
                Str(args, "endAnchorId"), Int(args, "endOffset"));

    /// <summary>The parts a listing reads, by the parser every transport shares (issue #1023).</summary>
    private static ProjectionScopes Scopes(JsonElement args) => DocxSessionJson.ParseProjectionScopes(
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty("scope", out var scope) ? scope : null);

    private static bool IsMutatingLinksAction(string action) =>
        action is not ("list_hyperlinks" or "list_bookmarks");

    // ─── Native images (issue #453) ───────────────────────────────────

    private static string Images(SessionStore store, JsonElement args)
    {
        var action = Str(args, "action");
        if (action == "capabilities")
            return $"{{\"capabilities\":{DocxSessionOps.GetImageCapabilities()}}}";
        var session = Session(store, args);
        return RunImagesAction(session, action, args);
    }

    private static string RunImagesAction(DocSession session, string action, JsonElement args) =>
        action switch
        {
            "list" => $"{{\"images\":{DocxSessionOps.ListImages(session.Handle,
                Scopes(args))}}}",
            "insert" => DocxSessionOps.InsertImage(session.Handle, Str(args, "anchorId"),
                Int(args, "characterOffset"), Str(args, "imageBase64"), RawObjectOrEmpty(args, "options")),
            "replace" => DocxSessionOps.ReplaceImage(session.Handle,
                Str(args, "imageId"), Str(args, "imageBase64")),
            "embed_linked" => DocxSessionOps.EmbedLinkedImage(session.Handle,
                Str(args, "imageId"), Str(args, "imageBase64")),
            "set_dimensions" => DocxSessionOps.SetImageDimensions(session.Handle,
                Str(args, "imageId"), RawObject(args, "dimensions")),
            "set_metadata" => SetImageMetadata(session, args),
            "set_floating_layout" => DocxSessionOps.SetImageFloatingLayout(session.Handle,
                Str(args, "imageId"), RawObject(args, "layout")),
            "remove" => DocxSessionOps.RemoveImage(session.Handle, Str(args, "imageId")),
            _ => throw new McpToolException($"unknown docxodus_images action: {action}"),
        };

    private static bool IsMutatingImagesAction(string action) =>
        action is not ("capabilities" or "list");

    private static string SetImageMetadata(DocSession session, JsonElement args)
    {
        // A null value removes the alt text or title, so each must be present: an omitted one is
        // refused rather than read as null (the stdio host applies the same rule).
        if (!DocxSessionJson.TryGetPresentNullableString(args, "altText", out var alt)
            || !DocxSessionJson.TryGetPresentNullableString(args, "title", out var title))
            throw new McpToolException("docxodus_images set_metadata requires altText and title as string or null");
        return DocxSessionOps.SetImageMetadata(session.Handle, Str(args, "imageId"), alt, title);
    }

    // ─── Native content controls (issue #452) ─────────────────────────

    private static string ContentControls(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        var action = Str(args, "action");
        if (action == "list")
            return RunContentControlsAction(session, action, args);
        return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () =>
            RunContentControlsAction(session, action, args));
    }

    private static string RunContentControlsAction(
        DocSession session, string action, JsonElement args) => action switch
    {
        "list" => $"{{\"contentControls\":{DocxSessionOps.ListContentControls(
            session.Handle, Scopes(args))}}}",
        "fill_text" => DocxSessionOps.FillContentControlText(session.Handle,
            Str(args, "anchorId"), Str(args, "text"), ContentControlOptionsJson(args, action)),
        "fill_rich_text" => DocxSessionOps.FillContentControlRichText(session.Handle,
            Str(args, "anchorId"), Str(args, "markdown"), ContentControlOptionsJson(args, action)),
        "set_checked" => DocxSessionOps.SetContentControlChecked(session.Handle,
            Str(args, "anchorId"), RequiredBool(args, "checked"), ContentControlOptionsJson(args, action)),
        "set_date" => DocxSessionOps.SetContentControlDate(session.Handle,
            Str(args, "anchorId"), Str(args, "value"), OptionalStringValue(args, "displayText"),
            ContentControlOptionsJson(args, action)),
        "select_item" => DocxSessionOps.SelectContentControlItem(session.Handle,
            Str(args, "anchorId"), Str(args, "value"), ContentControlOptionsJson(args, action)),
        "fill_picture" => DocxSessionOps.FillContentControlPicture(session.Handle,
            Str(args, "anchorId"), Str(args, "imageBase64"), ContentControlOptionsJson(args, action)),
        "add_repeating_item" => DocxSessionOps.AddRepeatingSectionItem(session.Handle,
            Str(args, "sectionAnchorId"), OptionalStringValue(args, "afterItemAnchorId"),
            ContentControlOptionsJson(args, action)),
        "remove_repeating_item" => DocxSessionOps.RemoveRepeatingSectionItem(session.Handle,
            Str(args, "itemAnchorId")),
        _ => throw new McpToolException($"unknown docxodus_content_controls action: {action}"),
    };

    private static string ContentControlOptionsJson(JsonElement args, string action) =>
        ObjectArguments.ReadJson(args, "docxodus_content_controls", action);

    private static bool RequiredBool(JsonElement args, string name)
    {
        if (args.TryGetProperty(name, out var value)
            && value.ValueKind is JsonValueKind.True or JsonValueKind.False)
            return value.GetBoolean();
        throw new McpToolException($"missing boolean \"{name}\"");
    }

    // ─── Annotate (annotation overlay) ─────────────────────────────────

    private static string Annotate(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        var action = Str(args, "action");
        if (action == "list")
            return $"{{\"annotations\":{DocxSessionOps.ListAnnotations(session.Handle)}}}";
        if (action == "find")
            return $"{{\"anchors\":{DocxSessionOps.FindByAnnotation(session.Handle, Str(args, "query"))}}}";
        return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () => action switch
        {
            "add" => AddAnnotation(session, args),
            "update" => DocxSessionOps.UpdateAnnotation(
                session.Handle, Str(args, "annotationId"),
                args.TryGetProperty("update", out var u) && u.ValueKind == JsonValueKind.Object
                    ? u.GetRawText() : null),
            "remove" => DocxSessionOps.RemoveAnnotation(session.Handle, Str(args, "annotationId")),
            "move" => DocxSessionOps.MoveAnnotation(
                session.Handle, Str(args, "annotationId"), Str(args, "newAnchorId"), ParseSpan(args, "newSpan")),
            _ => throw new McpToolException($"unknown docxodus_annotate action: {action}"),
        });
    }

    private static string AddAnnotation(DocSession session, JsonElement args)
    {
        var annotationJson = JsonSerializer.Serialize(new
        {
            id = OptStr(args, "annotationId") ?? "",
            labelId = OptStr(args, "labelId") ?? "",
            label = OptStr(args, "label") ?? "",
            color = OptStr(args, "color") ?? "#FFEB3B",
            author = OptStr(args, "author") ?? "",
        });
        return DocxSessionOps.AddAnnotation(
            session.Handle, Str(args, "anchorId"), ParseSpan(args, "span"), annotationJson);
    }

    // ─── Track changes ──────────────────────────────────────────────────

    private static string TrackChanges(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        var action = Str(args, "action");
        // prove_reversibility is resolved here rather than in RunTrackChangesAction because it
        // needs the document store to read its two comparison packages — and because it is
        // read-only evidence, not a mutation, so it must stay out of the batchable action set
        // that docxodus_mutations drives through RunTrackChangesAction.
        return action == "prove_reversibility"
            ? ProveReversibility(store, session, args)
            : RunTrackChangesAction(session, action, args);
    }

    /// <summary>
    /// Prove that the open session's generated revisions accept to the intended final and reject
    /// to the baseline. The session under proof is its clean-save checkpoint — the same bytes
    /// docxodus_get_content format "verification" gates — so an agent proves what it would ship,
    /// not an anchor-annotated working copy.
    /// </summary>
    private static string ProveReversibility(SessionStore store, DocSession session, JsonElement args)
    {
        var baseline = store.Documents.Read(store.Documents.Resolve(Str(args, "baselinePath")));
        var intendedFinal = store.Documents.Read(
            store.Documents.Resolve(Str(args, "intendedFinalPath")));
        return VerificationOps.ProveRedlineReversibility(
            baseline, intendedFinal, DocxSessionOps.Save(session.Handle));
    }

    /// <summary>
    /// Sessionless comparison: read the named versions through the document store, produce one
    /// native tracked-changes redline — a two-way diff or an N-way consolidate — write it to
    /// outputPath, and summarize the generated revisions by author. The summary comes from the
    /// same engine family that produced the redline (GetRevisionsJson /
    /// GetConsolidatedRevisionsJson), so its counts describe the produced markup, not a guess.
    /// </summary>
    private static string VerifyReceipt(SessionStore store, JsonElement args)
    {
        var receiptJson = OptStr(args, "receiptJson");
        var receiptPath = OptStr(args, "receiptPath");
        if ((receiptJson is null) == (receiptPath is null))
            throw new McpToolException("pass exactly one of receiptJson or receiptPath");
        receiptJson ??= Encoding.UTF8.GetString(
            store.Documents.Read(store.Documents.Resolve(receiptPath!)));

        string? artifactsJson = null;
        if (args.TryGetProperty("artifactPaths", out var artifactPaths)
            && artifactPaths.ValueKind != JsonValueKind.Null)
        {
            if (artifactPaths.ValueKind != JsonValueKind.Object)
                throw new McpToolException("artifactPaths must be an object of {artifactId: path}");
            var contentById = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var property in artifactPaths.EnumerateObject())
            {
                var path = property.Value.GetString();
                if (string.IsNullOrWhiteSpace(path))
                    throw new McpToolException(
                        $"artifactPaths['{property.Name}'] must be a non-empty path");
                contentById[property.Name] = Convert.ToBase64String(
                    store.Documents.Read(store.Documents.Resolve(path)));
            }

            artifactsJson = JsonSerializer.Serialize(contentById);
        }

        return DeliveryOps.VerifyChangeReceiptJson(receiptJson, artifactsJson);
    }

    private static string Compare(SessionStore store, JsonElement args)
    {
        var baseline = store.Documents.Read(store.Documents.Resolve(Str(args, "baselinePath")));
        var revisedPath = OptStr(args, "revisedPath");
        var hasMany = args.TryGetProperty("revisedPaths", out var revisedPaths)
            && revisedPaths.ValueKind == JsonValueKind.Array;
        if ((revisedPath is not null) == hasMany)
            throw new McpToolException(
                "pass exactly one of revisedPath (two-way compare) or revisedPaths "
                + "(consolidate, or fan_out with outputPaths)");

        // fan_out: one redline PER revised version rather than one merged redline, with the
        // baseline read once for the whole set (issue #617). The default stays consolidate, so an
        // existing caller passing revisedPaths gets exactly what it always did.
        var settings = DocxDiffOps.FrontDoorSettings(revisedPath is null ? null : OptStr(args, "author"), caseInsensitive: false);
        if (OptInt(args, "minimumAnchorWordCount") is { } minimum)
            settings.MinimumAnchorWordCount = minimum;
        if (OptStr(args, "untrackedFormattingSource") is "revised")
            settings.UntrackedFormattingSource = DocxDiffFormattingSource.Revised;
        if (hasMany && OptStr(args, "mode") is "fan_out")
            return CompareFanOut(store, args, baseline, revisedPaths, settings);

        byte[] redline;
        string revisionsJson;
        if (revisedPath is not null)
        {
            var revised = store.Documents.Read(store.Documents.Resolve(revisedPath));
            // One memoized pass serves both products (issue #594) — this used to run the
            // full comparison twice, once per product. It goes through the DocxCompare front door,
            // comparing the accepted view of each input as the CLI and the browser do (issue #1006).
            var products = DocxDiffOps.CompareFrontDoorProducts(
                baseline, revised, settings,
                redline: true, revisions: true, editScript: false, semanticChanges: false);
            redline = products.RedlineBytes!;
            revisionsJson = products.RevisionsJson!;
        }
        else
        {
            var paths = revisedPaths.EnumerateArray()
                .Select(value => value.GetString())
                .ToList();
            if (paths.Count < 2 || paths.Any(string.IsNullOrWhiteSpace))
                throw new McpToolException(
                    "revisedPaths needs at least two non-empty entries; "
                    + "use revisedPath for a two-way compare");
            string[]? authors = null;
            if (args.TryGetProperty("authors", out var declared)
                && declared.ValueKind == JsonValueKind.Array)
            {
                authors = declared.EnumerateArray()
                    .Select(value => value.GetString() ?? string.Empty)
                    .ToArray();
                if (authors.Length != paths.Count)
                    throw new McpToolException("authors must match revisedPaths in length and order");
            }

            var reviewersJson = JsonSerializer.Serialize(paths.Select((path, index) => new
            {
                author = authors is not null
                    ? authors[index]
                    : Path.GetFileNameWithoutExtension(path!),
                docB64 = Convert.ToBase64String(
                    store.Documents.Read(store.Documents.Resolve(path!))),
            }));
            // One memoized consolidation pass serves both products (issue #617) — this used to
            // read the base and every reviewer twice, once per product.
            var diffOptions = JsonSerializer.Serialize(new { minimumAnchorWordCount = settings.MinimumAnchorWordCount });
            var consolidated = DocxDiffOps.ConsolidateProducts(baseline, reviewersJson, diffOptions,
                redline: true, revisions: true, editScript: false, conflicts: false);
            redline = consolidated.RedlineBytes!;
            revisionsJson = consolidated.RevisionsJson!;
        }

        var destination = store.Documents.Resolve(Str(args, "outputPath"));
        store.Documents.Write(destination, redline);

        using var revisions = JsonDocument.Parse(revisionsJson);
        var byAuthor = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var total = 0;
        foreach (var revision in revisions.RootElement.GetProperty("revisions").EnumerateArray())
        {
            total++;
            var name = revision.GetProperty("author").GetString() ?? string.Empty;
            byAuthor[name] = byAuthor.TryGetValue(name, out var count) ? count + 1 : 1;
        }

        var summary = new StringBuilder(128);
        summary.Append("{\"path\":").Append(JsonRpcIo.JsonString(destination));
        summary.Append(",\"bytesWritten\":").Append(redline.Length);
        summary.Append(",\"revisions\":{\"total\":").Append(total).Append(",\"byAuthor\":{");
        var first = true;
        foreach (var (name, count) in byAuthor)
        {
            if (!first) summary.Append(',');
            first = false;
            summary.Append(JsonRpcIo.JsonString(name)).Append(':').Append(count);
        }

        summary.Append("}}}");
        return summary.ToString();
    }

    /// <summary>
    /// Compare the baseline against each revised version separately, writing one redline per pair.
    /// The baseline is read ONCE for the whole set — the workload
    /// <see cref="Docxodus.DocxDiff.CreateSnapshot"/> exists for, which a loop of two-way compares
    /// pays for once per counterparty. A revised version that fails carries its error and the rest
    /// of the fan-out still completes.
    /// </summary>
    private static string CompareFanOut(
        SessionStore store, JsonElement args, byte[] baseline, JsonElement revisedPaths, DocxDiffSettings settings)
    {
        var paths = revisedPaths.EnumerateArray().Select(value => value.GetString()).ToList();
        if (paths.Count < 2 || paths.Any(string.IsNullOrWhiteSpace))
            throw new McpToolException(
                "revisedPaths needs at least two non-empty entries; "
                + "use revisedPath for a two-way compare");

        if (!args.TryGetProperty("outputPaths", out var outputPaths)
            || outputPaths.ValueKind != JsonValueKind.Array)
            throw new McpToolException("mode=fan_out requires outputPaths");
        var destinations = outputPaths.EnumerateArray().Select(value => value.GetString()).ToList();
        if (destinations.Count != paths.Count || destinations.Any(string.IsNullOrWhiteSpace))
            throw new McpToolException(
                "outputPaths must have one non-empty entry per revisedPaths entry, in the same order");

        var candidatesJson = JsonSerializer.Serialize(paths.Select(path => new
        {
            name = path!,
            docB64 = Convert.ToBase64String(store.Documents.Read(store.Documents.Resolve(path!))),
        }));

        using var batch = JsonDocument.Parse(DocxDiffOps.CompareBatchFrontDoorJson(
            baseline, candidatesJson, settings, "[\"redline\",\"revisions\"]"));

        var summary = new StringBuilder(256);
        summary.Append("{\"results\":[");
        var index = 0;
        foreach (var entry in batch.RootElement.GetProperty("results").EnumerateArray())
        {
            if (index > 0) summary.Append(',');
            summary.Append("{\"revisedPath\":").Append(JsonRpcIo.JsonString(paths[index]!));
            if (entry.TryGetProperty("error", out var error))
            {
                summary.Append(",\"error\":").Append(JsonRpcIo.JsonString(error.GetString() ?? ""));
            }
            else
            {
                var bytes = Convert.FromBase64String(entry.GetProperty("redlineB64").GetString()!);
                var destination = store.Documents.Resolve(destinations[index]!);
                store.Documents.Write(destination, bytes);
                summary.Append(",\"path\":").Append(JsonRpcIo.JsonString(destination));
                summary.Append(",\"bytesWritten\":").Append(bytes.Length);
                summary.Append(",\"revisions\":")
                       .Append(entry.GetProperty("revisions").GetArrayLength());
            }

            summary.Append('}');
            index++;
        }

        summary.Append("]}");
        return summary.ToString();
    }

    private static string RunTrackChangesAction(DocSession session, string action, JsonElement args)
    {
        switch (action)
        {
            case "list":
            {
                // Markup-native listing (issue #318): read w:ins/w:del/move/format markup
                // straight off the live session — stable per-revision ids, the markup's
                // true authors/dates, and none of the ~seconds-long accept-all/reject-all
                // re-diff the old listing paid on large documents.
                return "{\"revisions\":" + DocxSessionOps.ListRevisions(
                    session.Handle, DocxSessionJson.ParseRevisionListFilter(args)) + "}";
            }
            case "repairs":
                // Read-only: what the registry could repair, with carriers and reasons.
                return "{\"repairs\":" + DocxSessionOps.ListRevisionRepairs(session.Handle) + "}";
            case "repair":
            {
                if (!args.TryGetProperty("repairs", out var repairs) || repairs.ValueKind != JsonValueKind.Array)
                    throw new McpToolException("repair requires an array \"repairs\" of {revisionId, kind, author?, date?}");
                return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () =>
                    DocxSessionOps.RepairRevisions(session.Handle, repairs.GetRawText()));
            }
            case "accept":
                return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () =>
                    DocxSessionOps.AcceptRevision(session.Handle, Str(args, "revisionId")));
            case "reject":
                return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () =>
                    DocxSessionOps.RejectRevision(session.Handle, Str(args, "revisionId")));
            case "accept_all":
                return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () =>
                    DocxSessionOps.AcceptAllRevisions(session.Handle));
            case "reject_all":
                return Guarded(session, ParsePreconditions(args, MutationTarget(args)), () =>
                    DocxSessionOps.RejectAllRevisions(session.Handle));
            case "author_name_status":
                return DocxSessionOps.GetRevisionAuthorNameStatus(session.Handle, OptStr(args, "author"));
            case "set_identities":
            {
                DocxSessionOps.SetRevisionIdentities(session.Handle, args.TryGetProperty("revisionIdentities", out var identities)
                    ? identities.GetRawText() : null);
                return "{\"success\":true," + DocxSessionOps.GetRevisionAuthorNameStatus(session.Handle).Substring(1);
            }
            case "set_mode":
            {
                var modeStr = Str(args, "mode");
                var mode = modeStr switch
                {
                    "accept" => TrackedChangeMode.Accept,
                    "render_inline" => TrackedChangeMode.RenderInline,
                    "strip_deletions" => TrackedChangeMode.StripDeletions,
                    _ => throw new McpToolException($"unknown trackedChanges mode: {modeStr}"),
                };
                DocxSessionOps.SetTrackedChanges(session.Handle, mode);
                if (OptStr(args, "revisionAuthor") is { } author)
                    DocxSessionOps.SetRevisionAuthor(session.Handle, author.Length == 0 ? null : author);
                var state = DocxSessionOps.GetTrackedChanges(session.Handle);
                return "{\"success\":true," + state.Substring(1);
            }
            default:
                throw new McpToolException($"unknown docxodus_track_changes action: {action}");
        }
    }

    // ─── Mutations (batch) ──────────────────────────────────────────────

    private static string Mutations(SessionStore store, JsonElement args)
    {
        var liveSession = Session(store, args);
        var transactionId = TransactionId(args);
        if (transactionId is null)
            return ExecuteMutationRequest(liveSession, args, transactional: false);

        // Canonicalization also performs the duplicate-key rejection. It deliberately precedes
        // preview policy validation so an ambiguous request can never acquire a transaction id.
        string requestFingerprint;
        try
        {
            requestFingerprint = MutationTransactions.Fingerprint(args);
        }
        catch (ArgumentException ex)
        {
            throw new McpToolException(ex.Message);
        }
        if (RequestsPreview(args))
        {
            return MutationTransactions.SerializeFailure(
                RequestedCoreMode(args),
                preview: true,
                SafeVersion(liveSession),
                EditErrorCode.InvalidTransaction,
                "transactionId is not valid for preview or dry-run mutation batches",
                "transaction");
        }

        // The journal owns the whole flow (issue #761): replay, conflict, eviction and
        // incomplete refusals, execution under a fresh reservation, retention, and retirement
        // of a reservation that never reached a terminal response.
        var identity = new DeliveryTransactionIdentity
        {
            TransactionId = transactionId,
            RequestFingerprint = requestFingerprint,
        };
        return liveSession.MutationTransactions.Run(
            transactionId,
            requestFingerprint,
            RequestedCoreMode(args),
            () => DocxSessionOps.GetVersion(liveSession.Handle),
            () => ExecuteMutationRequest(liveSession, args, transactional: true, identity),
            ex => ex is McpToolException or FormatException or JsonException or OverflowException
                ? (EditErrorCode.InvalidBatchStep, "validation")
                : (EditErrorCode.InternalError, "dispatch"));
    }

    private static string ExecuteMutationRequest(
        DocSession liveSession,
        JsonElement args,
        bool transactional,
        DeliveryTransactionIdentity? identity = null)
    {
        var mode = args.TryGetProperty("mode", out _)
            ? Str(args, "mode")
            : "atomic";
        if (mode is not ("atomic" or "best_effort" or "apply" or "preview"))
            throw new McpToolException($"unknown docxodus_mutations mode: {mode}");
        var preview = mode == "preview" || BoolOpt(args, "preview", false);
        if (mode == "apply" && preview)
            throw new McpToolException("docxodus_mutations preview cannot be combined with deprecated mode 'apply'");

        // A guarded commit of a retained preview (issue #760) applies the previewed package
        // itself; it takes no steps and, like any applying request, may carry a transactionId.
        if (OptStr(args, "commitPreviewId") is { } commitPreviewId)
        {
            if (preview)
                throw new McpToolException("commitPreviewId commits a retained preview and cannot itself be a preview");
            if (args.TryGetProperty("steps", out _))
                throw new McpToolException("commitPreviewId commits the previewed steps; do not pass \"steps\" with it");
            return DocxSessionOps.CommitPreview(liveSession.Handle, commitPreviewId);
        }
        if (!args.TryGetProperty("steps", out var stepsEl) || stepsEl.ValueKind != JsonValueKind.Array)
            throw new McpToolException("docxodus_mutations requires an array \"steps\"");
        var retain = BoolOpt(args, "retainPreview", false);
        if (!preview && retain)
            throw new McpToolException("retainPreview is only valid for a preview batch");
        var policyName = mode == "preview"
            ? OptStr(args, "previewPolicy") ?? "atomic"
            : mode;
        if (policyName is not ("atomic" or "best_effort" or "apply"))
            throw new McpToolException($"unknown docxodus_mutations previewPolicy: {policyName}");
        var coreMode = policyName == "atomic"
            ? MutationBatchMode.Atomic
            : MutationBatchMode.BestEffort;
        var htmlMode = OptStr(args, "previewHtml") switch
        {
            null or "none" => MutationPreviewHtmlMode.None,
            "scoped" => MutationPreviewHtmlMode.Scoped,
            "full" => MutationPreviewHtmlMode.Full,
            var value => throw new McpToolException($"unknown docxodus_mutations previewHtml: {value}"),
        };
        if (!preview && htmlMode != MutationPreviewHtmlMode.None)
            throw new McpToolException("previewHtml is only valid for a preview batch");

        if (preview)
        {
            return DocxSessionOps.PreviewBatch(
                liveSession.Handle,
                coreMode,
                shadowHandle =>
                {
                    var shadow = new DocSession
                    {
                        Id = liveSession.Id,
                        Handle = shadowHandle,
                    };
                    var batchCheck = Check(shadow, ParsePreconditions(args, MutationTarget(args)));
                    if (batchCheck is not null)
                    {
                        return new[]
                        {
                            DocxSessionOps.SerializedBatchStep(
                                "docxodus_mutations",
                                "preconditions",
                                () => batchCheck),
                        };
                    }
                    return BuildMutationBatchSteps(shadow, stepsEl, legacyApply: false);
                },
                new MutationBatchPreviewOptions
                {
                    HtmlMode = htmlMode,
                    HtmlAnchorId = OptStr(args, "previewAnchorId"),
                    Retain = retain,
                });
        }

        var liveBatchCheck = Check(liveSession, ParsePreconditions(args, MutationTarget(args)));
        if (liveBatchCheck is not null)
        {
            if (!transactional) return liveBatchCheck;
            var error = DocxSessionJson.DeserializeEditResults(liveBatchCheck)
                .FirstOrDefault()?.Error
                ?? new EditError(EditErrorCode.PreconditionFailed,
                    "batch precondition failed");
            return MutationTransactions.SerializeFailure(
                coreMode,
                preview: false,
                SafeVersion(liveSession),
                error,
                "preconditions",
                rolledBack: coreMode == MutationBatchMode.Atomic);
        }
        var liveSteps = BuildMutationBatchSteps(liveSession, stepsEl, legacyApply: mode == "apply");
        return DocxSessionOps.ExecuteBatch(liveSession.Handle, coreMode, liveSteps, identity);
    }

    private static string? TransactionId(JsonElement args)
    {
        if (args.ValueKind != JsonValueKind.Object
            || !args.TryGetProperty("transactionId", out var value))
            return null;
        if (value.ValueKind != JsonValueKind.String)
            throw new McpToolException("transactionId must be a string");
        var id = value.GetString()!;
        if (MutationTransactions.ValidateTransactionId(id) is { } invalid)
            throw new McpToolException(invalid);
        return id;
    }

    private static bool RequestsPreview(JsonElement args) =>
        args.ValueKind == JsonValueKind.Object
        && ((args.TryGetProperty("mode", out var mode)
                && mode.ValueKind == JsonValueKind.String
                && mode.GetString() == "preview")
            || (args.TryGetProperty("preview", out var preview)
                && preview.ValueKind == JsonValueKind.True));

    private static MutationBatchMode RequestedCoreMode(JsonElement args) =>
        args.ValueKind == JsonValueKind.Object
        && args.TryGetProperty("mode", out var mode)
        && mode.ValueKind == JsonValueKind.String
        && mode.GetString() is "best_effort" or "apply"
            ? MutationBatchMode.BestEffort
            : MutationBatchMode.Atomic;

    private static long SafeVersion(DocSession session)
    {
        try { return DocxSessionOps.GetVersion(session.Handle); }
        catch { return 0; }
    }

    private static IReadOnlyList<MutationBatchStep> BuildMutationBatchSteps(
        DocSession session,
        JsonElement stepsEl,
        bool legacyApply)
    {
        var result = new List<MutationBatchStep>();
        foreach (var step in stepsEl.EnumerateArray())
        {
            var stepTool = step.TryGetProperty("tool", out var toolEl) && toolEl.ValueKind == JsonValueKind.String
                ? toolEl.GetString()! : throw new McpToolException("mutation step missing string \"tool\"");
            var stepArgs = step.TryGetProperty("args", out var a) && a.ValueKind == JsonValueKind.Object
                ? a : LiftFlatStepArgs(step) ?? throw new McpToolException(
                    "mutation step missing object \"args\" — step arguments must be nested, e.g. "
                    + "{\"tool\":\"docxodus_edit\",\"args\":{\"action\":\"replace_text_range\",\"anchorId\":\"…\",\"find\":\"…\",\"replace\":\"…\"}}");
            var action = stepArgs.TryGetProperty("action", out var actEl) && actEl.ValueKind == JsonValueKind.String
                ? actEl.GetString()! : throw new McpToolException("mutation step args missing string \"action\"");

            var actionError = ValidateMutationBatchAction(stepTool, action);
            if (legacyApply && actionError is not null)
                throw new McpToolException(actionError.Message);
            // Step preconditions are evaluated by the core batch preflight: all against the
            // batch-start state for atomic mode, immediately before each step for best-effort.
            // Strip the decided ones from the actual dispatch so a valid atomic preflight is not
            // evaluated a second time against state changed by an earlier step in the same batch.
            var mutationArgs = WithDeferredPreconditionsOnly(stepArgs);
            result.Add(DocxSessionOps.SerializedBatchStep(
                stepTool,
                action,
                () => stepTool switch
                {
                    "docxodus_edit" => RunEditAction(session, action, mutationArgs),
                    "docxodus_format" => RunFormatAction(session, action, mutationArgs),
                    "docxodus_create" => RunCreateAction(session, action, mutationArgs),
                    "docxodus_table" => RunTableAction(session, action, mutationArgs),
                    "docxodus_list" => RunListAction(session, action, mutationArgs),
                    "docxodus_comment" => RunCommentAction(session, action, mutationArgs),
                    "docxodus_links" => RunLinksAction(session, action, mutationArgs),
                    "docxodus_images" => RunImagesAction(session, action, mutationArgs),
                    "docxodus_content_controls" => RunContentControlsAction(
                        session, action, mutationArgs),
                    "docxodus_track_changes" => RunTrackChangesAction(session, action, mutationArgs),
                    _ => throw new McpToolException($"docxodus_mutations does not accept \"{stepTool}\" as a step"),
                },
                () => ValidateMutationBatchStep(session, stepTool, action, stepArgs),
                argumentsJson: stepArgs.GetRawText()));
        }
        return result;
    }

    /// <summary>
    /// Accepts the flat step shape a caller writes by symmetry with the standalone tools —
    /// <c>{"tool":"docxodus_edit","action":"replace_text_range", …}</c> — by lifting every
    /// non-envelope property into the args object the batch machinery expects (issue #596).
    /// Returns null when the step carries no string "action", i.e. it is not recognizably
    /// the flat shape and the caller should get the missing-args guidance instead.
    /// </summary>
    private static JsonElement? LiftFlatStepArgs(JsonElement step)
    {
        if (!step.TryGetProperty("action", out var action) || action.ValueKind != JsonValueKind.String)
            return null;
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            foreach (var property in step.EnumerateObject())
            {
                if (property.NameEquals("tool")) continue;
                property.WriteTo(writer);
            }
            writer.WriteEndObject();
        }
        using var lifted = JsonDocument.Parse(buffer.ToArray());
        return lifted.RootElement.Clone();
    }

    private static EditError? ValidateMutationBatchAction(string tool, string action)
    {
        bool known = tool switch
        {
            "docxodus_edit" => action is "insert_paragraph" or "replace_text" or "replace_text_range"
                or "replace_text_at_span_with_format"
                or "delete_block" or "move_block" or "move_block_range" or "delete_range" or "delete_section"
                or "update_fields"
                or "split_paragraph" or "merge_paragraphs",
            "docxodus_format" => action is "apply_format" or "apply_format_by_substring"
                or "set_paragraph_style" or "set_paragraph_format" or "set_list_level"
                or "remove_list_membership" or "apply_list_format"
                or "set_tab_stops" or "set_default_tab_stop",
            "docxodus_create" => action is "insert_content" or "insert_paragraph" or "insert_heading" or "insert_table"
                or "insert_horizontal_rule" or "insert_footnote" or "insert_endnote"
                or "insert_page_number_field" or "insert_table_of_contents"
                or "insert_table_of_figures" or "insert_table_of_authorities"
                or "set_header_text" or "set_footer_text"
                or "ensure_header_footer_visible" or "set_page_setup" or "set_page_numbering"
                or "clear_page_numbering" or "set_header_footer_kind_enabled",
            "docxodus_table" => action is "insert" or "insert_row" or "insert_column"
                or "delete_row" or "delete_column" or "replace_cell_content" or "merge_cells"
                or "unmerge_cells" or "set_column_widths" or "set_borders" or "set_shading"
                or "set_repeat_header_row" or "set_row_options" or "set_style"
                or "set_properties" or "set_cell_properties",
            "docxodus_list" => action is "apply_format" or "apply_format_range" or "set_level"
                or "set_start" or "clear_start" or "remove" or "set_levels" or "continue" or "set_membership",
            "docxodus_comment" => action is "add" or "reply" or "resolve" or "update" or "remove",
            "docxodus_links" => action is "add_hyperlink" or "update_hyperlink" or "remove_hyperlink"
                or "add_bookmark" or "move_bookmark" or "rename_bookmark" or "remove_bookmark"
                or "add_reference_bookmark" or "insert_cross_reference",
            "docxodus_images" => action is "insert" or "replace" or "embed_linked" or "set_dimensions"
                or "set_metadata" or "set_floating_layout" or "remove",
            "docxodus_content_controls" => action is "fill_text" or "fill_rich_text"
                or "set_checked" or "set_date" or "select_item" or "fill_picture"
                or "add_repeating_item" or "remove_repeating_item",
            "docxodus_track_changes" => action is "accept" or "reject"
                or "accept_all" or "reject_all" or "repair",
            _ => false,
        };
        return known ? null : new EditError(
            EditErrorCode.InvalidBatchStep,
            $"unsupported or read-only batch action: {tool}/{action}");
    }

    private static EditError? ValidateMutationBatchStep(
        DocSession session,
        string tool,
        string action,
        JsonElement args)
    {
        if (args.TryGetProperty("transactionId", out _))
            return new EditError(
                EditErrorCode.InvalidTransaction,
                "mutation step args cannot contain transactionId; use the batch root");

        var actionError = ValidateMutationBatchAction(tool, action);
        if (actionError is not null) return actionError;

        try
        {
            ValidateMutationBatchArguments(tool, action, args);
            var failure = Check(session, ParsePreconditions(args, MutationTarget(args)));
            if (failure is null) return null;
            return DocxSessionJson.DeserializeEditResults(failure).FirstOrDefault()?.Error
                ?? new EditError(EditErrorCode.PreconditionFailed,
                    "batch step precondition failed");
        }
        catch (Exception ex) when (ex is McpToolException
            or ArgumentException or FormatException or JsonException or OverflowException)
        {
            return new EditError(EditErrorCode.InvalidBatchStep, ex.Message);
        }
    }

    /// <summary>
    /// Parse every syntactic input that a mutation action will consume, without invoking the
    /// mutation. This keeps caller-attributable schema/enum errors out of InternalError and lets
    /// atomic mode reject the complete batch before step zero changes the package.
    /// </summary>
    private static void ValidateMutationBatchArguments(string tool, string action, JsonElement args)
    {
        switch ((tool, action))
        {
            case ("docxodus_edit", "insert_paragraph"):
                RequireStrings(args, "anchorId", "markdown");
                ValidateOptionalEnum(args, "position", "before", "after");
                break;
            case ("docxodus_edit", "replace_text"):
                RequireStrings(args, "anchorId", "markdown");
                break;
            case ("docxodus_edit", "replace_text_range"):
                RequireStrings(args, "anchorId", "find", "replace");
                ValidateReplaceOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_edit", "replace_text_at_span_with_format"):
                RequireStrings(args, "anchorId", "replace");
                RequireNumbers(args, "spanStart", "spanLength");
                ValidateOptionalObject(args, "format");
                _ = ParseFormatOp(args);
                break;
            case ("docxodus_edit", "delete_block"):
                RequireStrings(args, "anchorId");
                break;
            case ("docxodus_edit", "move_block"):
                RequireStrings(args, "sourceAnchorId", "targetAnchorId");
                ValidateOptionalEnum(args, "position", "before", "after");
                break;
            case ("docxodus_edit", "move_block_range"):
                RequireStrings(args, "firstAnchorId", "lastAnchorId", "targetAnchorId");
                ValidateOptionalEnum(args, "position", "before", "after");
                break;
            case ("docxodus_edit", "delete_range"):
                RequireStrings(args, "fromAnchorId", "toAnchorIdExclusive");
                break;
            case ("docxodus_edit", "delete_section"):
                RequireStrings(args, "headingAnchorId");
                break;
            case ("docxodus_edit", "update_fields"):
                _ = DocxSessionJson.ParseUpdateFieldsOptions(args.GetRawText());
                break;
            case ("docxodus_edit", "split_paragraph"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "characterOffset");
                break;
            case ("docxodus_edit", "merge_paragraphs"):
                RequireStrings(args, "anchorId", "secondAnchorId");
                break;

            case ("docxodus_format", "apply_format"):
                RequireStrings(args, "anchorId");
                ValidateOptionalObject(args, "format");
                ValidateOptionalSpan(args, "span");
                _ = ParseFormatOp(args);
                break;
            case ("docxodus_format", "apply_format_by_substring"):
                RequireStrings(args, "anchorId", "substring");
                ValidateOptionalObject(args, "format");
                _ = ParseFormatOp(args);
                break;
            case ("docxodus_format", "set_paragraph_style"):
                RequireStrings(args, "anchorId", "styleId");
                break;
            case ("docxodus_format", "set_paragraph_format"):
                RequireStrings(args, "anchorId");
                ValidateOptionalObject(args, "paragraphFormat");
                _ = ParseParagraphFormatOp(args);
                break;
            case ("docxodus_format", "set_tab_stops"):
                RequireStrings(args, "anchorId");
                _ = DocxSessionJson.ParseTabStops(RawArray(args, "stops"));
                break;
            case ("docxodus_format", "set_default_tab_stop"):
                RequireNumbers(args, "twips");
                break;
            case ("docxodus_format", "set_list_level"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "levelDelta");
                break;
            case ("docxodus_format", "remove_list_membership"):
                RequireStrings(args, "anchorId");
                break;
            case ("docxodus_format", "apply_list_format"):
                RequireStrings(args, "anchorId");
                ValidateOptionalListFormat(args);
                break;

            case ("docxodus_create", "insert_content"):
                ValidateOptionalString(args, "anchorId");
                ValidateOptionalEnum(args, "position", "before", "after");
                if (DocumentContentJson.ParseContent(RawOrNull(args, "content")).Count == 0)
                    throw new McpToolException("missing required argument \"content\"");
                break;
            case ("docxodus_create", "insert_paragraph"):
                RequireStrings(args, "anchorId", "markdown");
                ValidateOptionalEnum(args, "position", "before", "after");
                break;
            case ("docxodus_create", "insert_heading"):
                RequireStrings(args, "anchorId", "text");
                RequireNumbers(args, "level");
                ValidateOptionalEnum(args, "position", "before", "after");
                break;
            case ("docxodus_create", "insert_table"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "rows", "columns");
                ValidateOptionalEnum(args, "position", "before", "after");
                ValidateTableInsertOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_create", "insert_horizontal_rule"):
                RequireStrings(args, "anchorId");
                ValidateOptionalEnum(args, "position", "before", "after");
                // The flat alias keeps its own narrower enum; rule.style is any OOXML border style.
                ValidateOptionalEnum(args, "ruleStyle", "single", "double", "thick");
                ValidateRuleEdge(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_create", "insert_table_of_contents"):
            case ("docxodus_create", "insert_table_of_figures"):
            case ("docxodus_create", "insert_table_of_authorities"):
            {
                RequireStrings(args, "anchorId");
                ValidateOptionalEnum(args, "position", "before", "after");
                var options = ObjectArguments.Read(args, tool, action);
                ValidateOptionalBool(options, "hyperlinks");
                if (action == "insert_table_of_authorities")
                    ValidateOptionalEnum(options, "category", DocxSessionJson.AuthorityCategoryNames);
                break;
            }
            case ("docxodus_create", "insert_footnote"):
            case ("docxodus_create", "insert_endnote"):
                RequireStrings(args, "anchorId", "markdown");
                RequireNumbers(args, "characterOffset");
                break;
            case ("docxodus_create", "insert_page_number_field"):
                RequireStrings(args, "anchorId");
                ValidateOptionalEnum(args, "field", "current_page", "total_pages", "page_of_total");
                ValidateOptionalEnum(args, "numberFormat", "decimal", "upperLetter",
                    "lowerLetter", "upperRoman", "lowerRoman");
                break;
            case ("docxodus_create", "set_header_text"):
            case ("docxodus_create", "set_footer_text"):
                RequireStrings(args, "bodyAnchorId", "kind", "markdown");
                ValidateRequiredEnum(args, "kind", "default", "first", "even");
                break;
            case ("docxodus_create", "ensure_header_footer_visible"):
                RequireStrings(args, "bodyAnchorId", "kind");
                ValidateRequiredEnum(args, "kind", "default", "first", "even");
                break;
            case ("docxodus_create", "set_page_setup"):
                RequireStrings(args, "anchorId");
                if (OptionalObject(args, "op") is { } setupOp) _ = DocxSessionJson.ParsePageSetupOp(setupOp);
                break;
            case ("docxodus_create", "set_page_numbering"):
                RequireStrings(args, "anchorId");
                if (OptionalObject(args, "op") is { } numberingOp) _ = DocxSessionJson.ParsePageNumberingOp(numberingOp);
                break;
            case ("docxodus_create", "clear_page_numbering"):
                RequireStrings(args, "anchorId");
                break;
            case ("docxodus_create", "set_header_footer_kind_enabled"):
                RequireStrings(args, "anchorId", "kind");
                ValidateRequiredEnum(args, "kind", "default", "first", "even");
                _ = RequiredBool(args, "enabled");
                break;

            case ("docxodus_table", "insert"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "rows", "columns");
                ValidateOptionalEnum(args, "position", "before", "after");
                ValidateTableInsertOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_table", "set_style"):
                RequireStrings(args, "anchorId", "styleId");
                break;
            case ("docxodus_table", "insert_row"):
            case ("docxodus_table", "insert_column"):
                RequireStrings(args, "cellAnchorId");
                ValidateOptionalEnum(args, "position", "before", "after");
                break;
            case ("docxodus_table", "delete_row"):
            case ("docxodus_table", "delete_column"):
            case ("docxodus_table", "unmerge_cells"):
                RequireStrings(args, "cellAnchorId");
                break;
            case ("docxodus_table", "replace_cell_content"):
                RequireStrings(args, "cellAnchorId", "markdown");
                break;
            case ("docxodus_table", "merge_cells"):
                RequireStrings(args, "cellAnchorId");
                ValidateOptionalNumber(args, "rowSpan");
                ValidateOptionalNumber(args, "colSpan");
                ValidateOptionalEnum(args, "mergeContent", "append", "discard", "reject");
                break;
            case ("docxodus_table", "set_column_widths"):
                RequireStrings(args, "cellAnchorId");
                _ = RawArray(args, "widths");
                break;
            case ("docxodus_table", "set_borders"):
                RequireStrings(args, "cellAnchorId");
                ValidateTableBorderSpec(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_table", "set_shading"):
                RequireStrings(args, "cellAnchorId");
                ValidateOptionalString(args, "fill");
                ValidateOptionalEnum(args, "shadingScope", "cell", "row");
                break;
            case ("docxodus_table", "set_repeat_header_row"):
                RequireStrings(args, "cellAnchorId");
                ValidateOptionalBool(args, "repeat");
                break;
            case ("docxodus_table", "set_properties"):
                RequireStrings(args, "cellAnchorId");
                _ = DocxSessionJson.ParseTablePropertiesOp(RawObject(args, "op"));
                break;
            case ("docxodus_table", "set_cell_properties"):
                RequireStrings(args, "cellAnchorId");
                ValidateOptionalEnum(args, "scope", "cell", "row", "column", "table");
                _ = DocxSessionJson.ParseCellPropertiesOp(RawObject(args, "op"));
                break;
            case ("docxodus_table", "get_properties"):
                RequireStrings(args, "cellAnchorId");
                break;
            case ("docxodus_table", "set_row_options"):
                RequireStrings(args, "cellAnchorId");
                ValidateOptionalBool(args, "repeatHeader");
                ValidateOptionalBool(args, "repeat");
                _ = DocxSessionJson.AliasedBool(args, "repeatHeader", "repeat");
                ValidateOptionalBool(args, "allowBreakAcrossPages");
                ValidateOptionalNumber(args, "heightTwips");
                ValidateOptionalEnum(args, "heightRule", "auto", "atLeast", "exact");
                break;

            case ("docxodus_list", "apply_format"):
                RequireStrings(args, "anchorId");
                ValidateOptionalListFormat(args);
                break;
            case ("docxodus_list", "apply_format_range"):
                RequireStrings(args, "firstAnchorId", "lastAnchorId");
                ValidateOptionalListFormat(args);
                break;
            case ("docxodus_list", "set_level"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "levelDelta");
                break;
            case ("docxodus_list", "set_start"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "startValue");
                break;
            case ("docxodus_list", "clear_start"):
            case ("docxodus_list", "remove"):
            case ("docxodus_list", "continue"):
            case ("docxodus_list", "get_levels"):
                RequireStrings(args, "anchorId");
                break;
            case ("docxodus_list", "set_levels"):
                RequireStrings(args, "anchorId");
                _ = ListLevelSpecs(args);
                break;
            case ("docxodus_list", "set_membership"):
                RequireStrings(args, "anchorId");
                RequireNumbers(args, "numId", "level");
                break;

            case ("docxodus_comment", _):
                ValidateGeneratedCommentsArguments(tool, action, args);
                break;

            case ("docxodus_links", "add_hyperlink"):
                RequireStrings(args, "anchorId", "kind", "target");
                RequireNumbers(args, "startOffset", "length");
                ValidateRequiredEnum(args, "kind", "external", "internal");
                break;
            case ("docxodus_links", "update_hyperlink"):
                RequireStrings(args, "hyperlinkId", "kind", "target");
                ValidateRequiredEnum(args, "kind", "external", "internal");
                break;
            case ("docxodus_links", "remove_hyperlink"):
                RequireStrings(args, "hyperlinkId");
                break;
            case ("docxodus_links", "add_bookmark"):
            case ("docxodus_links", "move_bookmark"):
                RequireStrings(args, "name", "startAnchorId", "endAnchorId");
                RequireNumbers(args, "startOffset", "endOffset");
                break;
            case ("docxodus_links", "rename_bookmark"):
                RequireStrings(args, "name", "newName");
                break;
            case ("docxodus_links", "remove_bookmark"):
                RequireStrings(args, "name");
                break;
            case ("docxodus_links", "add_reference_bookmark"):
                RequireStrings(args, "anchorId");
                break;

            case ("docxodus_images", "insert"):
                RequireStrings(args, "anchorId", "imageBase64");
                RequireNumbers(args, "characterOffset");
                _ = RawObjectOrEmpty(args, "options");
                break;
            case ("docxodus_images", "replace"):
            case ("docxodus_images", "embed_linked"):
                RequireStrings(args, "imageId", "imageBase64");
                break;
            case ("docxodus_images", "set_dimensions"):
                RequireStrings(args, "imageId");
                _ = RawObject(args, "dimensions");
                break;
            case ("docxodus_images", "set_metadata"):
                RequireStrings(args, "imageId");
                ValidateNullableString(args, "altText");
                ValidateNullableString(args, "title");
                break;
            case ("docxodus_images", "set_floating_layout"):
                RequireStrings(args, "imageId");
                _ = RawObject(args, "layout");
                break;
            case ("docxodus_images", "remove"):
                RequireStrings(args, "imageId");
                break;

            case ("docxodus_content_controls", "fill_text"):
                RequireStrings(args, "anchorId", "text");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "fill_rich_text"):
                RequireStrings(args, "anchorId", "markdown");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "set_checked"):
                RequireStrings(args, "anchorId");
                _ = RequiredBool(args, "checked");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "set_date"):
                RequireStrings(args, "anchorId", "value");
                ValidateOptionalString(args, "displayText");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "select_item"):
                RequireStrings(args, "anchorId", "value");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "fill_picture"):
                RequireStrings(args, "anchorId", "imageBase64");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "add_repeating_item"):
                RequireStrings(args, "sectionAnchorId");
                ValidateOptionalString(args, "afterItemAnchorId");
                ValidateContentControlOptions(ObjectArguments.Read(args, tool, action));
                break;
            case ("docxodus_content_controls", "remove_repeating_item"):
                RequireStrings(args, "itemAnchorId");
                break;

            case ("docxodus_track_changes", "accept"):
            case ("docxodus_track_changes", "reject"):
                RequireStrings(args, "revisionId");
                break;
            case ("docxodus_track_changes", "accept_all"):
            case ("docxodus_track_changes", "reject_all"):
                break;
        }
    }

    private static void ValidateNullableString(JsonElement args, string name)
    {
        if (!args.TryGetProperty(name, out var value)
            || value.ValueKind is not (JsonValueKind.String or JsonValueKind.Null))
            throw new McpToolException($"argument \"{name}\" must be a string or null");
    }

    private static void RequireStrings(JsonElement args, params string[] names)
    {
        foreach (var name in names) _ = Str(args, name);
    }

    private static void RequireNumbers(JsonElement args, params string[] names)
    {
        foreach (var name in names) _ = Int(args, name);
    }

    private static string? OptionalStringValue(JsonElement args, string name)
    {
        if (!args.TryGetProperty(name, out var value) || value.ValueKind == JsonValueKind.Null) return null;
        if (value.ValueKind != JsonValueKind.String)
            throw new McpToolException($"argument \"{name}\" must be a string");
        return value.GetString();
    }

    private static void ValidateOptionalString(JsonElement args, string name) =>
        _ = OptionalStringValue(args, name);

    private static void ValidateOptionalBool(JsonElement args, string name)
    {
        if (args.TryGetProperty(name, out var value)
            && value.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
            throw new McpToolException($"argument \"{name}\" must be a boolean");
    }

    private static void ValidateOptionalNumber(JsonElement args, string name)
    {
        if (args.TryGetProperty(name, out var value) && value.ValueKind != JsonValueKind.Number)
            throw new McpToolException($"argument \"{name}\" must be a number");
        if (args.TryGetProperty(name, out value)) _ = value.GetInt32();
    }

    /// <summary>An object argument the facade defaults (issue #1024): null when omitted or JSON null,
    /// refused when it is some other type.</summary>
    private static JsonElement? OptionalObject(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)
            || value.ValueKind == JsonValueKind.Null) return null;
        if (value.ValueKind != JsonValueKind.Object)
            throw new McpToolException($"argument \"{name}\" must be an object");
        return value;
    }

    private static void ValidateOptionalObject(JsonElement args, string name)
    {
        if (args.TryGetProperty(name, out var value) && value.ValueKind != JsonValueKind.Object)
            throw new McpToolException($"argument \"{name}\" must be an object");
    }

    private static void ValidateOptionalArray(JsonElement args, string name)
    {
        if (args.TryGetProperty(name, out var value) && value.ValueKind != JsonValueKind.Array)
            throw new McpToolException($"argument \"{name}\" must be an array");
    }

    private static void ValidateOptionalSpan(JsonElement args, string name)
    {
        if (!args.TryGetProperty(name, out var span)) return;
        if (span.ValueKind != JsonValueKind.Object)
            throw new McpToolException($"argument \"{name}\" must be an object");
        if (span.TryGetProperty("start", out var start))
        {
            if (start.ValueKind != JsonValueKind.Number)
                throw new McpToolException($"argument \"{name}.start\" must be a number");
            _ = start.GetInt32();
        }
        if (span.TryGetProperty("length", out var length))
        {
            if (length.ValueKind != JsonValueKind.Number)
                throw new McpToolException($"argument \"{name}.length\" must be a number");
            _ = length.GetInt32();
        }
    }

    private static void ValidateOptionalListFormat(JsonElement args) =>
        ValidateOptionalEnum(args, "listFormat", "bullet", "decimal", "lowerLetter",
            "upperLetter", "lowerRoman", "upperRoman", "decimalParenthesis",
            "lowerLetterParenthesis", "upperLetterParenthesis", "lowerRomanParenthesis",
            "upperRomanParenthesis", "none");

    private static void ValidateRequiredEnum(JsonElement args, string name, params string[] values)
    {
        _ = Str(args, name);
        ValidateOptionalEnum(args, name, values);
    }

    // ─── Object arguments (issue #1025), read through ObjectArguments.Read so a batch step is
    // checked against the same merged object the direct call runs on ────────────────────

    private static void ValidateReplaceOptions(JsonElement options)
    {
        ValidateOptionalBool(options, "ignoreCase");
        ValidateOptionalNumber(options, "maxReplacements");
        ValidateOptionalNumber(options, "expectedMatchCount");
    }

    private static void ValidateTableInsertOptions(JsonElement options)
    {
        ValidateOptionalString(options, "styleId");
        ValidateOptionalArray(options, "cellContents");
        ValidateOptionalArray(options, "columnWidths");
        ValidateOptionalEnum(options, "cellAlignment", "left", "center", "right", "justify");
        ValidateOptionalBool(options, "borderless");
    }

    private static void ValidateRuleEdge(JsonElement rule)
    {
        ValidateOptionalString(rule, "style");
        ValidateOptionalNumber(rule, "size");
        ValidateOptionalString(rule, "color");
        ValidateOptionalNumber(rule, "space");
    }

    private static void ValidateTableBorderSpec(JsonElement spec)
    {
        ValidateOptionalEnum(spec, "scope", "all", "outside", "inside");
        ValidateOptionalString(spec, "style");
        ValidateOptionalNumber(spec, "size");
        ValidateOptionalString(spec, "color");
    }

    /// <summary>The content-control options, checked by the parser the facade itself applies.</summary>
    private static void ValidateContentControlOptions(JsonElement options) =>
        _ = DocxSessionJson.ParseContentControlFillOptions(options.GetRawText());

    private static void ValidateOptionalEnum(JsonElement args, string name, params string[] values)
    {
        var value = OptionalStringValue(args, name);
        if (value is not null && !values.Contains(value, StringComparer.Ordinal))
            throw new McpToolException(
                $"unknown {name}: {value}; expected one of {string.Join(", ", values)}");
    }

    /// <summary>
    /// Reduce a step's <c>preconditions</c> to the guards the batch preflight cannot decide.
    /// </summary>
    /// <remarks>
    /// <para>Every guard the preflight can evaluate read-only (version, kind, scope, content hash,
    /// text, text range) is dropped from the dispatched args: re-evaluating it inside the step
    /// would compare against state an earlier step in the same batch legitimately changed.</para>
    /// <para><c>expectedMatchCount</c> is the exception — it can only be evaluated by an op that
    /// has enumerated the live matches, and <c>DocxSession.ReplaceTextRange</c> is the sole
    /// supplier of that count. Stripping the whole object made the guard a silent no-op on every
    /// batched step, which for the legacy <c>apply</c> mode was a regression against the
    /// pre-batch executor. It is carried through action-agnostically: no other action supplies a
    /// count, so it is inert everywhere else and cannot drift as actions are added.</para>
    /// </remarks>
    private static JsonElement WithDeferredPreconditionsOnly(JsonElement source)
    {
        var values = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(source.GetRawText())!;
        if (!values.TryGetValue("preconditions", out var preconditions)
            || preconditions.ValueKind != JsonValueKind.Object
            || !preconditions.TryGetProperty("expectedMatchCount", out var expectedMatchCount))
        {
            values.Remove("preconditions");
            return JsonSerializer.SerializeToElement(values);
        }

        var deferred = new Dictionary<string, JsonElement>(StringComparer.Ordinal)
        {
            ["expectedMatchCount"] = expectedMatchCount,
        };
        // Preserve an explicitly-targeted anchor so the count is asserted against the anchor the
        // caller named rather than the one inferred from the step's own arguments.
        if (preconditions.TryGetProperty("anchorId", out var anchorId)
            && anchorId.ValueKind == JsonValueKind.String)
            deferred["anchorId"] = anchorId;
        values["preconditions"] = JsonSerializer.SerializeToElement(deferred);
        return JsonSerializer.SerializeToElement(values);
    }

    // ─── Table ──────────────────────────────────────────────────────────

    private static string Table(SessionStore store, JsonElement args)
    {
        var session = Session(store, args);
        return RunTableAction(session, Str(args, "action"), args);
    }

    private static string RunTableAction(DocSession session, string action, JsonElement args) => action switch
    {
        "get_metadata" => DocxSessionOps.GetTableMetadata(
            session.Handle, Str(args, "tableAnchorId")),
        "resolve_cell_anchor" => DocxSessionOps.ResolveTableCellAnchor(
            session.Handle, Str(args, "cellAnchorId")),
        "resolve_cell_coordinate" => DocxSessionOps.ResolveTableCellCoordinate(
            session.Handle, Str(args, "tableAnchorId"), Int(args, "rowIndex"), Int(args, "columnIndex")),
        _ => Guarded(session, ParsePreconditions(args, MutationTarget(args)), () => action switch
        {
        "insert" => DocxSessionOps.InsertTable(
            session.Handle, Str(args, "anchorId"), ParsePos(args),
            Int(args, "rows"), Int(args, "columns"), ObjectArguments.ReadJson(args, "docxodus_table", "insert")),
        "insert_row" => DocxSessionOps.InsertTableRow(session.Handle, Str(args, "cellAnchorId"), ParsePos(args)),
        "insert_column" => DocxSessionOps.InsertTableColumn(session.Handle, Str(args, "cellAnchorId"), ParsePos(args)),
        "delete_row" => DocxSessionOps.DeleteTableRow(session.Handle, Str(args, "cellAnchorId")),
        "delete_column" => DocxSessionOps.DeleteTableColumn(session.Handle, Str(args, "cellAnchorId")),
        "replace_cell_content" => DocxSessionOps.ReplaceCellContent(
            session.Handle, Str(args, "cellAnchorId"), Str(args, "markdown")),
        "merge_cells" => DocxSessionOps.MergeCells(
            session.Handle, Str(args, "cellAnchorId"), OptInt(args, "rowSpan"),
            OptInt(args, "colSpan"), OptStr(args, "mergeContent")),
        "unmerge_cells" => DocxSessionOps.UnmergeCells(session.Handle, Str(args, "cellAnchorId")),
        "set_column_widths" => DocxSessionOps.SetColumnWidths(
            session.Handle, Str(args, "cellAnchorId"), RawArray(args, "widths")),
        "set_style" => DocxSessionOps.SetTableStyle(session.Handle, Str(args, "anchorId"), Str(args, "styleId")),
        "set_borders" => DocxSessionOps.SetTableBorders(
            session.Handle, Str(args, "cellAnchorId"), ObjectArguments.ReadJson(args, "docxodus_table", "set_borders")),
        "set_shading" => DocxSessionOps.SetCellShading(
            session.Handle, Str(args, "cellAnchorId"), OptStr(args, "fill"),
            OptStr(args, "shadingScope")),
        "set_repeat_header_row" => DocxSessionOps.SetRepeatHeaderRow(
            session.Handle, Str(args, "cellAnchorId"), OptBool(args, "repeat")),
        "set_row_options" => DocxSessionOps.SetTableRowOptions(
            session.Handle, Str(args, "cellAnchorId"), DocxSessionJson.AliasedBool(args, "repeatHeader", "repeat"),
            OptBool(args, "allowBreakAcrossPages"), OptInt(args, "heightTwips"),
            OptStr(args, "heightRule")),
        "set_properties" => DocxSessionOps.SetTableProperties(
            session.Handle, Str(args, "cellAnchorId"), RawObject(args, "op")),
        "set_cell_properties" => DocxSessionOps.SetCellProperties(
            session.Handle, Str(args, "cellAnchorId"), RawObject(args, "op"),
            OptStr(args, "scope")),
        "get_properties" => DocxSessionOps.GetTableProperties(session.Handle, Str(args, "cellAnchorId")),
        _ => throw new McpToolException($"unknown docxodus_table action: {action}"),
        }),
    };

    /// <summary>The raw JSON text of a required array argument (passed through to the Ops-layer
    /// parser so the wire shape lives in one place).</summary>
    private static string RawArray(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var v) || v.ValueKind != JsonValueKind.Array)
            throw new McpToolException($"missing required array argument \"{name}\"");
        return v.GetRawText();
    }

    private static string RawObject(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)
            || value.ValueKind != JsonValueKind.Object)
            throw new McpToolException($"missing required object argument \"{name}\"");
        return value.GetRawText();
    }

    private static string RawObjectOrEmpty(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value))
            return "{}";
        if (value.ValueKind != JsonValueKind.Object)
            throw new McpToolException($"optional argument \"{name}\" must be an object when present");
        return value.GetRawText();
    }


    // ─── Arg helpers ────────────────────────────────────────────────────

    private static MutationPreconditions? ParsePreconditions(JsonElement args, string? inferredAnchorId)
    {
        if (args.ValueKind != JsonValueKind.Object
            || !args.TryGetProperty("preconditions", out var p)
            || p.ValueKind is JsonValueKind.Null or JsonValueKind.Undefined)
            return null;
        var parsed = DocxSessionJson.ParseMutationPreconditions(p);
        return parsed is not null && parsed.AnchorId is null && inferredAnchorId is not null
            ? parsed with { AnchorId = inferredAnchorId }
            : parsed;
    }

    private static string? MutationTarget(JsonElement args)
    {
        foreach (var name in new[]
        {
            "anchorId", "cellAnchorId", "sourceAnchorId", "fromAnchorId", "firstAnchorId",
            "headingAnchorId", "bodyAnchorId", "commentAnchorId", "newAnchorId",
            "sectionAnchorId", "itemAnchorId",
        })
        {
            if (args.ValueKind == JsonValueKind.Object
                && args.TryGetProperty(name, out var target)
                && target.ValueKind == JsonValueKind.String)
                return target.GetString();
        }
        return null;
    }

    private static string? Check(DocSession session, MutationPreconditions? preconditions)
    {
        if (preconditions is null) return null;
        var result = DocxSessionOps.CheckPreconditions(session.Handle, preconditions);
        using var doc = JsonDocument.Parse(result);
        return doc.RootElement.GetProperty("success").GetBoolean() ? null : result;
    }

    private static string Guarded(
        DocSession session, MutationPreconditions? preconditions, Func<string> mutation)
    {
        var failure = Check(session, preconditions);
        return failure ?? mutation();
    }

    private static DocSession Session(SessionStore store, JsonElement args) => store.Get(Str(args, "sessionId"));

    private static string Str(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var v) || v.ValueKind != JsonValueKind.String)
            throw new McpToolException($"missing required string argument \"{name}\"");
        return v.GetString()!;
    }

    private static string? OptStr(JsonElement args, string name) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String
            ? v.GetString() : null;

    private static JsonElement Object(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)
            || value.ValueKind != JsonValueKind.Object)
            throw new McpToolException($"missing required object argument \"{name}\"");
        return value;
    }

    private static int Int(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var v) || v.ValueKind != JsonValueKind.Number)
            throw new McpToolException($"missing required number argument \"{name}\"");
        return v.GetInt32();
    }

    private static int IntOpt(JsonElement args, string name, int fallback) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Number
            ? v.GetInt32() : fallback;

    private static long LongOpt(JsonElement args, string name, long fallback) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Number
            ? v.GetInt64() : fallback;

    private static int? OptInt(JsonElement args, string name) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Number
            ? v.GetInt32() : null;

    private static bool BoolOpt(JsonElement args, string name, bool fallback) =>
        OptBool(args, name) ?? fallback;

    private static bool? OptBool(JsonElement args, string name) =>
        args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var v) && (v.ValueKind == JsonValueKind.True || v.ValueKind == JsonValueKind.False)
            ? v.GetBoolean() : null;

    /// <summary>The optional <c>position</c>: null when omitted, so the facade applies its default.</summary>
    private static Position? ParsePos(JsonElement args) =>
        DocxSessionJson.ParseOptionalPos(OptStr(args, "position"));

    private static CharSpan? ParseSpan(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var s) || s.ValueKind != JsonValueKind.Object)
            return null;
        return new CharSpan(
            s.TryGetProperty("start", out var st) && st.ValueKind == JsonValueKind.Number ? st.GetInt32() : 0,
            s.TryGetProperty("length", out var ln) && ln.ValueKind == JsonValueKind.Number ? ln.GetInt32() : 0);
    }
}
