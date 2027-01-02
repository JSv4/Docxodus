// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Compression;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Docxodus.Internal;
using Docxodus.McpServer;
using DocumentFormat.OpenXml;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Creating a document over the stdio host (Python) and the MCP server (issue #2044), which could only
/// open one that exists. Each test calls the transport for real and reads the saved document back.
/// </summary>
public sealed class DocumentCreationTransportTests : IDisposable
{
    private const string Content = """["# Terms", "First **paragraph**.", { "type": "table", "headerRows": 1, "rows": [["A", "B"], [1, 2]] }]""";

    private readonly string _root = Path.Combine(Path.GetTempPath(), $"create-{Guid.NewGuid():N}");
    private readonly SessionStore _store;

    public DocumentCreationTransportTests()
    {
        Directory.CreateDirectory(_root);
        _store = new SessionStore(new LocalFileDocumentStore(_root));
    }

    public void Dispose()
    {
        _store.CloseAll();
        Directory.Delete(_root, recursive: true);
    }

    private static JsonElement J(JsonNode value) => JsonSerializer.SerializeToElement(value);

    private static string Markdown(byte[] bytes)
    {
        PackageValidation.AssertValid(bytes, FileFormatVersions.Office2019);
        using var session = new DocxSession(bytes);
        return Regex.Replace(session.Project().Markdown, @"\{#[^}]*\}\s?", "");
    }

    /// <summary>The package's parts and their XML, apart from the names the Open XML SDK makes up anew for
    /// each package: relationship ids and the properties part.</summary>
    private static List<string> Parts(byte[] bytes)
    {
        using var zip = new ZipArchive(new MemoryStream(bytes));
        return zip.Entries.Select(entry =>
        {
            using var reader = new StreamReader(entry.Open());
            return Regex.Replace($"{entry.FullName}: {reader.ReadToEnd()}", "(?<=R)[0-9a-f]{16}|[0-9a-f]{32}(?=.psmdcp)", "#");
        }).ToList();
    }

    // ─── stdio host ─────────────────────────────────────────────────────

    private static JsonNode Stdio(string op, JsonObject args) =>
        JsonNode.Parse(Docxodus.PyHost.Dispatcher.Dispatch(op, J(args)))!;

    private static byte[] StdioBytes(string op, JsonObject args) =>
        Convert.FromBase64String((string)Stdio(op, args)["docxB64"]!);

    [Fact]
    public void Stdio_CreatesTheSameBlankDocument_AndDraftsInIt()
    {
        var blank = StdioBytes("create_blank_docx", new());
        Assert.Equal(Parts(DocxSession.CreateBlankDocxBytes()), Parts(blank));

        int handle = (int)Stdio("open_session", new() { ["docxB64"] = Convert.ToBase64String(blank) });
        var inserted = Stdio("insert_content", new() { ["handle"] = handle, ["content"] = "# Heading\n\nA paragraph." });
        Assert.True((bool)inserted["success"]!, inserted.ToJsonString());
        var saved = StdioBytes("save", new() { ["handle"] = handle });
        Stdio("close_session", new() { ["handle"] = handle });

        Assert.Equal("# Document\n\n# Heading\n\nA paragraph.\n\n", Markdown(saved));
    }

    [Fact]
    public void Stdio_CreatesTheDocumentDotNetDoes()
    {
        var bytes = StdioBytes("create_docx", new()
        {
            ["content"] = JsonNode.Parse(Content), ["options"] = new JsonObject { ["title"] = "T", ["footer"] = "{page}" },
        });

        Assert.Contains("| 1 | 2 |", Markdown(bytes));
        Assert.Equal(Parts(DocxSession.CreateDocxBytes(
            ["# Terms", "First **paragraph**.", new TableBlock(["A", "B"], ["1", "2"]) { HeaderRows = 1 }],
            new DocumentOptions { Title = "T", Footer = ["{page}"] })), Parts(bytes));
    }

    // ─── MCP ────────────────────────────────────────────────────────────

    private JsonNode Mcp(string tool, JsonObject args) => JsonNode.Parse(Dispatcher.Call(_store, tool, J(args)))!;

    private string OpenNew(string path, string? content = null, bool overwrite = false)
    {
        var args = new JsonObject { ["path"] = path, ["create"] = true };
        if (content is not null) args["content"] = JsonNode.Parse(content);
        if (overwrite) args["overwrite"] = true;
        return (string)Mcp("docxodus_open", args)["sessionId"]!;
    }

    private string Refused(string tool, JsonObject args) =>
        Assert.Throws<McpToolException>(() => Mcp(tool, args)).Message;

    private byte[] File(string path) => System.IO.File.ReadAllBytes(Path.Combine(_root, path));

    [Fact]
    public void Mcp_StartsABlankDocument_DraftsInIt_AndSavesItInTheScope()
    {
        var id = OpenNew("drafts/new.docx");
        // (not on disk until it is saved)
        Assert.False(Directory.Exists(Path.Combine(_root, "drafts")));

        Mcp("docxodus_create", new() { ["sessionId"] = id, ["action"] = "insert_content", ["content"] = "# Heading\n\nA paragraph." });
        Mcp("docxodus_save", new() { ["sessionId"] = id });
        // Saving again writes over the session's own file.
        Mcp("docxodus_create", new() { ["sessionId"] = id, ["action"] = "insert_content", ["content"] = "More." });
        Mcp("docxodus_save", new() { ["sessionId"] = id });

        Assert.Equal("# Document\n\n# Heading\n\nA paragraph.\n\nMore.\n\n", Markdown(File("drafts/new.docx")));
        Assert.Equal(Parts(DocxSession.CreateBlankDocxBytes()), Parts(SaveOf(OpenNew("blank.docx"), "blank.docx")));
    }

    private byte[] SaveOf(string id, string path)
    {
        Mcp("docxodus_save", new() { ["sessionId"] = id });
        return File(path);
    }

    [Fact]
    public void Mcp_CreatesAWholeDocumentInOneCall()
    {
        var opened = Mcp("docxodus_open", new()
        {
            ["path"] = "whole.docx", ["create"] = true, ["content"] = JsonNode.Parse(Content),
            ["documentOptions"] = new JsonObject { ["footer"] = "Page {page} of {pages}" },
        });

        Assert.True((bool)opened["created"]!);
        var markdown = Markdown(SaveOf((string)opened["sessionId"]!, "whole.docx"));
        Assert.Contains("# Terms\n\nFirst **paragraph**.", markdown);
        Assert.Contains("Page 1 of 1", markdown);
    }

    [Fact]
    public void Mcp_NeverReplacesAFileUnasked()
    {
        System.IO.File.WriteAllText(Path.Combine(_root, "kept.docx"), "kept");
        System.IO.File.WriteAllText(Path.Combine(_root, "other.docx"), "other");

        Assert.Contains("already exists", Refused("docxodus_open", new() { ["path"] = "kept.docx", ["create"] = true }));

        var id = OpenNew("race.docx");
        System.IO.File.WriteAllText(Path.Combine(_root, "race.docx"), "appeared since");
        Assert.Contains("already exists", Refused("docxodus_save", new() { ["sessionId"] = id }));
        Assert.Contains("already exists", Refused("docxodus_save", new() { ["sessionId"] = id, ["path"] = "other.docx" }));
        // Refusing costs the session nothing: a free path still takes it.
        Mcp("docxodus_save", new() { ["sessionId"] = id, ["path"] = "free.docx" });
        Assert.Contains("already exists", Refused("docxodus_save", new() { ["sessionId"] = id }));

        Assert.Equal("kept", System.IO.File.ReadAllText(Path.Combine(_root, "kept.docx")));
        Assert.Equal("other", System.IO.File.ReadAllText(Path.Combine(_root, "other.docx")));
        Assert.Equal("appeared since", System.IO.File.ReadAllText(Path.Combine(_root, "race.docx")));
        Markdown(File("free.docx"));
    }

    [Fact]
    public void Mcp_DoesNotReplaceItsOwnFileOnceSomeoneElseChangedIt()
    {
        var id = OpenNew("draft.docx", "\"Draft.\"");
        SaveOf(id, "draft.docx");
        System.IO.File.WriteAllText(Path.Combine(_root, "draft.docx"), "edited in Word");

        Assert.Contains("changed since this session saved it", Refused("docxodus_save", new() { ["sessionId"] = id }));
        Assert.Equal("edited in Word", System.IO.File.ReadAllText(Path.Combine(_root, "draft.docx")));

        // Once it is moved out of the way, the path is free again.
        System.IO.File.Delete(Path.Combine(_root, "draft.docx"));
        Assert.Contains("Draft.", Markdown(SaveOf(id, "draft.docx")));
        // On a file system that ignores case this is the same file; on any other, a copy someone else made.
        if (OperatingSystem.IsLinux())
        {
            System.IO.File.Copy(Path.Combine(_root, "draft.docx"), Path.Combine(_root, "DRAFT.docx"));
            Assert.Contains("already exists", Refused("docxodus_save", new() { ["sessionId"] = id, ["path"] = "DRAFT.docx" }));
        }
        else
        {
            Mcp("docxodus_save", new() { ["sessionId"] = id, ["path"] = "DRAFT.docx" });
        }
    }

    [Fact]
    public void Mcp_AFailedSave_StillLeavesALaterEditAlone()
    {
        var id = OpenNew("locked.docx", "\"Draft.\"");
        SaveOf(id, "locked.docx");
        var path = Path.Combine(_root, "locked.docx");
        var saved = File("locked.docx");

        // Word has it open.
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.Contains("could not write", Refused("docxodus_save", new() { ["sessionId"] = id }));
        Assert.Equal(saved, File("locked.docx"));
        SaveOf(id, "locked.docx");

        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.Contains("could not write", Refused("docxodus_save", new() { ["sessionId"] = id }));
        System.IO.File.WriteAllText(path, "edited in Word");
        Assert.Contains("changed since this session saved it", Refused("docxodus_save", new() { ["sessionId"] = id }));
        Assert.Equal("edited in Word", System.IO.File.ReadAllText(path));
    }

    [Fact]
    public void Mcp_ReplacesAFileWhenAsked()
    {
        System.IO.File.WriteAllText(Path.Combine(_root, "old.docx"), "old");

        Assert.Contains("New.", Markdown(SaveOf(OpenNew("old.docx", "\"New.\"", overwrite: true), "old.docx")));
    }

    [Fact]
    public void Mcp_RefusesAMisdirectedOrMisdescribedDocument()
    {
        Assert.Contains("outside this server's document scope", Refused("docxodus_open", new() { ["path"] = "../out.docx", ["create"] = true }));
        Assert.Contains("pass create: true with it", Refused("docxodus_open", new() { ["path"] = "x.docx", ["content"] = "# x" }));
        Assert.Contains("To start a new one, pass create: true", Refused("docxodus_open", new() { ["path"] = "x.docx" }));
        Assert.Contains("content[0]: a heading needs \"text\"", Refused("docxodus_open", new()
        {
            ["path"] = "x.docx", ["create"] = true, ["content"] = JsonNode.Parse("""[{"type":"heading"}]"""),
        }));
    }

    [Fact]
    public void Mcp_InsertContent_IsABatchStep()
    {
        var id = OpenNew("batch.docx");
        JsonObject Step(string content) => new()
        {
            ["tool"] = "docxodus_create", ["action"] = "insert_content", ["content"] = JsonNode.Parse(content),
        };

        var failed = Mcp("docxodus_mutations", new()
        {
            ["sessionId"] = id, ["mode"] = "atomic",
            ["steps"] = new JsonArray(Step("\"One.\""), Step("""[{"type":"table","rows":[["a","b"],["c"]]}]""")),
        });
        Assert.False((bool)failed["success"]!);
        var applied = Mcp("docxodus_mutations", new()
        {
            ["sessionId"] = id, ["mode"] = "atomic", ["steps"] = new JsonArray(Step("\"One.\""), Step("\"Two.\"")),
        });
        Assert.True((bool)applied["success"]!, applied.ToJsonString());

        Assert.Equal("# Document\n\nOne.\n\nTwo.\n\n", Markdown(SaveOf(id, "batch.docx")));
    }

    /// <summary>A malformed anchor must not read as no anchor, which means the end of the document.</summary>
    [Theory]
    [InlineData("anchorId")]
    [InlineData("position")]
    public void AMalformedPlace_IsRefusedRatherThanDefaulted(string name)
    {
        var id = OpenNew("place.docx", "\"Kept.\"");
        JsonObject Step() => new()
        {
            ["tool"] = "docxodus_create", ["action"] = "insert_content", ["content"] = "Lost.", [name] = 42,
        };
        var direct = Step();
        direct.Remove("tool");
        direct["sessionId"] = id;
        Assert.Contains(name, Refused("docxodus_create", direct));
        var batch = Mcp("docxodus_mutations", new()
        {
            ["sessionId"] = id, ["mode"] = "atomic", ["steps"] = new JsonArray(Step()),
        });
        Assert.False((bool)batch["success"]!);
        Assert.Contains($"\"{name}\"", batch.ToJsonString(new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }).Replace("\\", ""));

        int handle = (int)Stdio("open_session", new() { ["docxB64"] = Convert.ToBase64String(DocxSession.CreateBlankDocxBytes()) });
        var error = Assert.Throws<FormatException>(() =>
            Stdio("insert_content", new() { ["handle"] = handle, ["content"] = "Lost.", [name] = 42 }));
        Assert.Contains(name, error.Message);
        Stdio("close_session", new() { ["handle"] = handle });

        Assert.DoesNotContain("Lost.", Markdown(SaveOf(id, "place.docx")));
    }

    /// <summary>A schema that is not valid JSON would break the whole tool list.</summary>
    [Fact]
    public void Mcp_AdvertisesTheContentArguments()
    {
        static JsonNode Properties(string tool) =>
            JsonNode.Parse(ToolCatalog.Tools.Single(t => t.Name == tool).InputSchemaJson)!["properties"]!;

        foreach (var name in new[] { "create", "overwrite", "content", "documentOptions" })
            Assert.NotNull(Properties("docxodus_open")[name]);
        Assert.Contains("insert_content", Properties("docxodus_create")["action"]!["enum"]!.AsArray().Select(a => (string)a!));
        Assert.Contains("tableOfContents", (string)Properties("docxodus_create")["content"]!["description"]!);
        // One block needs no array, here as in the parser.
        Assert.Equal(new[] { "string", "array", "object" }, Properties("docxodus_create")["content"]!["type"]!.AsArray().Select(t => (string)t!));
        Assert.Contains("One.", Markdown(SaveOf(OpenNew("one.docx", """{"type":"paragraph","text":"One."}"""), "one.docx")));
    }
}
