// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;

namespace Docxodus.Internal;

/// <summary>
/// Reads the content model (<c>DocumentContent.cs</c>) from JSON: the one wire form npm, the stdio host,
/// Python and MCP share. Formatting fields sit beside a block's own (<c>{ "type": "paragraph", "text":
/// "...", "alignment": "center", "bold": true }</c>) under the names the editing ops use.
/// </summary>
/// <remarks>
/// It is strict where most option parsers here are lenient: an unknown field or a value of the wrong
/// kind is an <see cref="ArgumentException"/> that says where it is and what is accepted. A caller
/// composing a whole document, often a model, would otherwise get one that is silently missing
/// something.
/// </remarks>
internal static class DocumentContentJson
{
    private enum Kind { Bool, Number, String, Object }

    /// <summary>The fields of <see cref="FormatOp"/>, which <see cref="DocxSessionJson.ParseFormatOp(JsonElement)"/> reads.</summary>
    internal static readonly string[] FontFields =
    {
        "bold", "italic", "underline", "strike", "code", "color", "runStyle", "vertAlign", "fontSizePts",
        "fontFamily", "highlight", "caps", "smallCaps",
    };

    /// <summary>The fields of <see cref="ParagraphFormatOp"/>, which
    /// <see cref="DocxSessionJson.ParseParagraphFormatOp(JsonElement)"/> reads.</summary>
    internal static readonly string[] FormatFields =
    {
        "alignment", "indentDelta", "pageBreakBefore", "firstLineIndent", "hangingIndent", "leftIndent",
        "rightIndent", "keepNext", "keepLines", "widowControl", "contextualSpacing", "spacingBefore",
        "spacingAfter", "lineSpacing", "lineSpacingRule", "topBorder", "bottomBorder", "clearBorders",
    };

    private static readonly string[] PageFields =
    {
        "size", "pageWidthTwips", "pageHeightTwips", "landscape", "marginTopTwips", "marginBottomTwips",
        "marginLeftTwips", "marginRightTwips", "headerDistanceTwips", "footerDistanceTwips",
    };

    private static readonly string[] SectionFields =
    {
        "page", "pageNumbering", "header", "footer", "firstPageHeader", "firstPageFooter",
        "evenPageHeader", "evenPageFooter",
    };

    private static readonly string[] ImageFields =
    {
        "placement", "widthPoints", "heightPoints", "preserveAspect", "altText", "title", "floatingLayout",
    };

    /// <summary>The fields <see cref="DocxSessionJson.ParseFloatingImageLayout(JsonElement)"/> reads.</summary>
    private static readonly string[] FloatingFields =
    {
        "horizontalRelativeFrom", "horizontalOffsetEmu", "horizontalAlignment", "verticalRelativeFrom",
        "verticalOffsetEmu", "verticalAlignment", "wrapMode", "wrapSide", "wrapPolygon", "distanceTopEmu",
        "distanceBottomEmu", "distanceLeftEmu", "distanceRightEmu", "relativeHeight", "behindDocument", "locked",
        "layoutInCell", "allowOverlap",
    };

    /// <summary>What a field shared by several blocks holds. A field with a parser of its own, which
    /// checks it, is not listed.</summary>
    private static readonly Dictionary<string, Kind> Kinds = new(StringComparer.Ordinal)
    {
        ["bold"] = Kind.Bool, ["italic"] = Kind.Bool, ["underline"] = Kind.Bool, ["strike"] = Kind.Bool,
        ["code"] = Kind.Bool, ["caps"] = Kind.Bool, ["smallCaps"] = Kind.Bool, ["pageBreakBefore"] = Kind.Bool,
        ["keepNext"] = Kind.Bool, ["keepLines"] = Kind.Bool, ["widowControl"] = Kind.Bool,
        ["contextualSpacing"] = Kind.Bool, ["clearBorders"] = Kind.Bool, ["landscape"] = Kind.Bool,
        ["hyperlinks"] = Kind.Bool, ["hideTabAndPageNumbersInWeb"] = Kind.Bool, ["useOutlineLevels"] = Kind.Bool,
        ["referenceNumber"] = Kind.Bool, ["hyperlink"] = Kind.Bool, ["includePosition"] = Kind.Bool,
        ["pageNumber"] = Kind.Bool, ["numberNoContext"] = Kind.Bool, ["numberFullContext"] = Kind.Bool,
        ["legal"] = Kind.Bool, ["endnote"] = Kind.Bool, ["continuePrevious"] = Kind.Bool, ["borderless"] = Kind.Bool,
        ["character"] = Kind.Bool, ["type"] = Kind.String,
        ["fontSizePts"] = Kind.Number, ["indentDelta"] = Kind.Number, ["firstLineIndent"] = Kind.Number,
        ["hangingIndent"] = Kind.Number, ["leftIndent"] = Kind.Number, ["rightIndent"] = Kind.Number,
        ["spacingBefore"] = Kind.Number, ["spacingAfter"] = Kind.Number, ["lineSpacing"] = Kind.Number,
        ["pageWidthTwips"] = Kind.Number, ["pageHeightTwips"] = Kind.Number, ["marginTopTwips"] = Kind.Number,
        ["marginBottomTwips"] = Kind.Number, ["marginLeftTwips"] = Kind.Number, ["marginRightTwips"] = Kind.Number,
        ["headerDistanceTwips"] = Kind.Number, ["footerDistanceTwips"] = Kind.Number, ["space"] = Kind.Number,
        ["rightTabPos"] = Kind.Number, ["level"] = Kind.Number, ["headerRows"] = Kind.Number,
        ["colSpan"] = Kind.Number, ["rowSpan"] = Kind.Number, ["numberPositionTwips"] = Kind.Number,
        ["textPositionTwips"] = Kind.Number,
        ["color"] = Kind.String, ["runStyle"] = Kind.String, ["vertAlign"] = Kind.String,
        ["fontFamily"] = Kind.String, ["highlight"] = Kind.String, ["alignment"] = Kind.String,
        ["lineSpacingRule"] = Kind.String, ["bookmark"] = Kind.String, ["styleId"] = Kind.String,
        ["format"] = Kind.String, ["itemsFormat"] = Kind.String, ["fill"] = Kind.String,
        ["verticalAlignment"] = Kind.String, ["link"] = Kind.String, ["field"] = Kind.String,
        ["basedOn"] = Kind.String, ["next"] = Kind.String, ["name"] = Kind.String, ["subject"] = Kind.String,
        ["author"] = Kind.String, ["keywords"] = Kind.String, ["description"] = Kind.String, ["title"] = Kind.String,
        ["style"] = Kind.String, ["cachedPage"] = Kind.String, ["image"] = Kind.String, ["altText"] = Kind.String,
        ["topBorder"] = Kind.Object, ["bottomBorder"] = Kind.Object, ["page"] = Kind.Object,
        ["pageNumbering"] = Kind.Object, ["styles"] = Kind.Object,
    };

    // ─── Entry points ───────────────────────────────────────────────────

    /// <summary>Content: a markdown string, one block, or an array of either.</summary>
    public static IReadOnlyList<ContentBlock> ParseContent(string? json) =>
        string.IsNullOrWhiteSpace(json) ? Array.Empty<ContentBlock>() : Parse(json, "content", e => Content(e, "content"));

    /// <summary>The options of a new document.</summary>
    public static DocumentOptions ParseOptions(string? json) =>
        string.IsNullOrWhiteSpace(json) ? new DocumentOptions() : Parse(json, "options", Options);

    private static T Parse<T>(string json, string what, Func<JsonElement, T> read)
    {
        using var document = ParseDocument(json, what);
        return read(document.RootElement);
    }

    private static JsonDocument ParseDocument(string json, string what)
    {
        try
        {
            return JsonDocument.Parse(json);
        }
        catch (JsonException ex)
        {
            throw new ArgumentException($"{what}: not valid JSON: {ex.Message}", ex);
        }
    }

    // ─── Fields ─────────────────────────────────────────────────────────

    private static ArgumentException Invalid(string path, string message) => new($"{path}: {message}");

    /// <summary>Check that <paramref name="e"/> is an object holding only <paramref name="allowed"/>
    /// fields, each of its kind.</summary>
    private static void Check(JsonElement e, string path, string what, params string[][] allowed)
    {
        if (e.ValueKind != JsonValueKind.Object) throw Invalid(path, $"expected {what}, got {Describe(e)}");
        foreach (var property in e.EnumerateObject())
        {
            if (!allowed.Any(names => names.Contains(property.Name)))
                throw Invalid(path, $"{what} has no field \"{property.Name}\"{Suggestion(property.Name, allowed)}; it takes {string.Join(", ", allowed.SelectMany(names => names))}");
            if (Kinds.TryGetValue(property.Name, out var kind)) CheckKind(e, path, property.Name, kind);
        }
    }

    /// <summary>Check what the field <paramref name="name"/> holds, when it is there. <see cref="Check"/> does
    /// this for the names in <see cref="Kinds"/>; <c>size</c>, <c>start</c> and <c>text</c> hold different
    /// things in different objects, so each of those checks its own.</summary>
    private static void CheckKind(JsonElement e, string path, string name, Kind kind)
    {
        if (Field(e, name) is not { } value) return;
        bool fits = kind switch
        {
            Kind.Bool => value.ValueKind is JsonValueKind.True or JsonValueKind.False,
            Kind.Number => value.ValueKind == JsonValueKind.Number && (name == "fontSizePts" || value.TryGetInt32(out _)),
            Kind.String => value.ValueKind == JsonValueKind.String,
            _ => value.ValueKind == JsonValueKind.Object,
        };
        if (!fits) throw Invalid($"{path}.{name}", $"expected {Describe(kind, name)}, got {Describe(value)}");
    }

    /// <summary>The accepted field a wrong one most likely stands for: the same name in another case or
    /// with underscores, or one that starts with it (<c>align</c>, <c>style</c>).</summary>
    private static string Suggestion(string given, string[][] allowed)
    {
        var name = given.Replace("_", "").Replace("-", "");
        var names = allowed.SelectMany(group => group);
        var meant = names.FirstOrDefault(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase))
            ?? names.FirstOrDefault(n => name.Length > 2 && n.StartsWith(name, StringComparison.OrdinalIgnoreCase));
        return meant is null ? "" : $" (did you mean \"{meant}\"?)";
    }

    private static string Describe(Kind kind, string name) => kind switch
    {
        Kind.Bool => "true or false",
        Kind.Number => name == "fontSizePts" ? "a number" : "a whole number",
        Kind.String => "a string",
        _ => "an object",
    };

    private static string Describe(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.Object => "an object",
        JsonValueKind.Array => "an array",
        JsonValueKind.String => $"\"{(e.GetString()!.Length > 40 ? e.GetString()![..40] + "..." : e.GetString())}\"",
        JsonValueKind.Null => "null",
        _ => e.GetRawText(),
    };

    private static JsonElement? Field(JsonElement e, string name) =>
        e.TryGetProperty(name, out var value) && value.ValueKind != JsonValueKind.Null ? value : null;

    private static JsonElement Required(JsonElement e, string path, string what, string name) =>
        Field(e, name) ?? throw Invalid(path, $"{what} needs \"{name}\"");

    private static string RequiredString(JsonElement e, string path, string what, string name) =>
        Required(e, path, what, name) is { ValueKind: JsonValueKind.String } value ? value.GetString()!
            : throw Invalid($"{path}.{name}", $"expected a string, got {Describe(e.GetProperty(name))}");

    private static IReadOnlyList<T> List<T>(JsonElement e, string path, string what, Func<JsonElement, string, T> read)
    {
        if (e.ValueKind != JsonValueKind.Array) throw Invalid(path, $"expected an array of {what}, got {Describe(e)}");
        return e.EnumerateArray().Select((item, i) => read(item, $"{path}[{i}]")).ToList();
    }

    /// <summary>Run a parser that does not know where its value is, adding the place to its error.</summary>
    private static T At<T>(string path, Func<T> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is ArgumentException or FormatException or InvalidOperationException or OverflowException)
        {
            throw new ArgumentException($"{path}: {ex.Message}", ex);
        }
    }

    private static string? String(JsonElement e, string name) => Field(e, name)?.GetString();

    private static int? Int(JsonElement e, string name) => Field(e, name)?.GetInt32();

    private static bool Flag(JsonElement e, string name) => Field(e, name)?.GetBoolean() ?? false;

    private static ParagraphAlignment? Alignment(JsonElement e, string path) =>
        At($"{path}.alignment", () => DocxSessionJson.ParseParagraphAlignment(String(e, "alignment")));

    private static FormatOp? Font(JsonElement e) =>
        FontFields.Any(name => Field(e, name) is not null) ? DocxSessionJson.ParseFormatOp(e) : null;

    private static ParagraphFormatOp? Format(JsonElement e, string path)
    {
        if (!FormatFields.Any(name => Field(e, name) is not null)) return null;
        foreach (var edge in new[] { "topBorder", "bottomBorder" })
            if (Field(e, edge) is { } border) CheckBorder(border, $"{path}.{edge}", "a border", BorderFields);
        return At(path, () => DocxSessionJson.ParseParagraphFormatOp(e));
    }

    private static readonly string[] BorderFields = { "style", "size", "color", "space" };

    /// <summary><see cref="Check"/>, and a border's size, which is a number where a page's is a name.</summary>
    private static void CheckBorder(JsonElement e, string path, string what, params string[][] allowed)
    {
        Check(e, path, what, allowed);
        CheckKind(e, path, "size", Kind.Number);
    }

    // ─── Content ────────────────────────────────────────────────────────

    private static IReadOnlyList<ContentBlock> Content(JsonElement e, string path) =>
        e.ValueKind == JsonValueKind.Array ? List(e, path, "blocks", Block) : new[] { Block(e, path) };

    private static readonly string[] BlockTypes =
    {
        "heading", "paragraph", "list", "table", "image", "pageBreak", "horizontalRule", "tableOfContents",
        "section", "markdown",
    };

    private static readonly string[] Type = { "type" };
    private static readonly string[] TextFields = { "type", "text", "bookmark" };

    private static ContentBlock Block(JsonElement e, string path)
    {
        if (e.ValueKind == JsonValueKind.String) return e.GetString()!;
        if (e.ValueKind != JsonValueKind.Object)
            throw Invalid(path, $"expected a markdown string or a block object, got {Describe(e)}");
        var type = Field(e, "type") is { ValueKind: JsonValueKind.String } given ? given.GetString()! : null;
        switch (type)
        {
            case "markdown":
                Check(e, path, "a markdown block", new[] { "type", "text" });
                return new MarkdownBlock(RequiredString(e, path, "a markdown block", "text"));
            case "heading":
                Check(e, path, "a heading", TextFields, new[] { "level" }, FormatFields, FontFields);
                return new HeadingBlock(Int(e, "level") ?? 1, Text(Required(e, path, "a heading", "text"), $"{path}.text"))
                {
                    Format = Format(e, path), Font = Font(e), Bookmark = String(e, "bookmark"),
                };
            case "paragraph":
                Check(e, path, "a paragraph", TextFields, new[] { "styleId" }, FormatFields, FontFields);
                // (no text: an empty paragraph, which the formatting still shapes)
                return new ParagraphBlock(Field(e, "text") is { } text ? Text(text, $"{path}.text") : Array.Empty<InlineContent>())
                {
                    StyleId = String(e, "styleId"), Format = Format(e, path), Font = Font(e), Bookmark = String(e, "bookmark"),
                };
            case "list":
                Check(e, path, "a list", new[] { "type", "items", "format", "start", "continuePrevious", "levels" });
                CheckKind(e, path, "start", Kind.Number);
                return new ListBlock(List(Required(e, path, "a list", "items"), $"{path}.items", "list items", Item))
                {
                    Format = At($"{path}.format", () => DocxSessionJson.ParseOptionalListFormat(String(e, "format"))) ?? ListFormat.Bullet,
                    Start = Int(e, "start"),
                    ContinuePrevious = Flag(e, "continuePrevious"),
                    Levels = Field(e, "levels") is { } levels ? Levels(levels, $"{path}.levels") : null,
                };
            case "table":
                return Table(e, path);
            case "image":
                Check(e, path, "an image", new[] { "type", "image", "alignment" }, ImageFields);
                return new ImageBlock(Bytes(e, path)) { Options = Image(e, path), Alignment = Alignment(e, path) };
            case "pageBreak":
                Check(e, path, "a page break", Type);
                return new PageBreakBlock();
            case "horizontalRule":
                CheckBorder(e, path, "a horizontal rule", Type, BorderFields);
                return new HorizontalRuleBlock
                {
                    Rule = BorderFields.Any(name => Field(e, name) is not null) ? At(path, () => DocxSessionJson.ParseBorderEdge(e)) : null,
                };
            case "tableOfContents":
                Check(e, path, "a table of contents", new[]
                {
                    "type", "levels", "title", "hyperlinks", "hideTabAndPageNumbersInWeb", "useOutlineLevels", "rightTabPos",
                });
                if (Field(e, "levels") is { ValueKind: not JsonValueKind.String } levelRange)
                    throw Invalid($"{path}.levels", $"expected a range such as \"1-3\", got {Describe(levelRange)}");
                return new TableOfContentsBlock { Options = DocxSessionJson.ParseTableOfContentsOptions(e) };
            case "section":
                Check(e, path, "a section", new[] { "type", "start" }, SectionFields);
                return new SectionBlock(Section(new SectionOptions(), e, $"{path}."))
                {
                    Start = At($"{path}.start", () => DocxSessionJson.ParseToken(
                        Field(e, "start")?.ToString(), "section start", SectionStart.NextPage,
                        ("nextPage", SectionStart.NextPage), ("continuous", SectionStart.Continuous),
                        ("evenPage", SectionStart.EvenPage), ("oddPage", SectionStart.OddPage))),
                };
            default:
                throw Invalid(path, (type is null ? "a block needs a \"type\"" : $"there is no block type \"{type}\"")
                    + $"; expected one of {string.Join(", ", BlockTypes)}");
        }
    }

    private static ContentListItem Item(JsonElement e, string path)
    {
        if (e.ValueKind == JsonValueKind.String) return e.GetString()!;
        Check(e, path, "a list item", new[] { "text", "items", "itemsFormat", "bookmark" });
        return new ContentListItem(Text(Required(e, path, "a list item", "text"), $"{path}.text"))
        {
            Items = Field(e, "items") is { } items ? List(items, $"{path}.items", "list items", Item) : Array.Empty<ContentListItem>(),
            ItemsFormat = At($"{path}.itemsFormat", () => DocxSessionJson.ParseOptionalListFormat(String(e, "itemsFormat"))),
            Bookmark = String(e, "bookmark"),
        };
    }

    private static TableBlock Table(JsonElement e, string path)
    {
        Check(e, path, "a table",
            new[] { "type", "rows", "headerRows", "columnWidths", "columnAlignments", "styleId", "borderless" });
        return new TableBlock(List(Required(e, path, "a table", "rows"), $"{path}.rows", "rows",
            (row, at) => List(row, at, "cells", Cell)))
        {
            HeaderRows = Int(e, "headerRows") ?? 0,
            ColumnWidths = Field(e, "columnWidths") is { } widths
                ? List(widths, $"{path}.columnWidths", "widths in twips", (width, at) => At(at, width.GetInt32)) : null,
            ColumnAlignments = Field(e, "columnAlignments") is { } alignments
                ? List(alignments, $"{path}.columnAlignments", "alignments", (alignment, at) => At(at, () =>
                    DocxSessionJson.ParseParagraphAlignment(alignment.ValueKind == JsonValueKind.Null ? null : alignment.GetString())))
                : null,
            StyleId = String(e, "styleId"),
            Borderless = Flag(e, "borderless"),
        };
    }

    private static ContentTableCell Cell(JsonElement e, string path)
    {
        switch (e.ValueKind)
        {
            case JsonValueKind.String: return e.GetString()!;
            case JsonValueKind.Number: return e.GetRawText();
            case JsonValueKind.Null: return "";
        }
        Check(e, path, "a table cell",
            new[] { "content", "colSpan", "rowSpan", "fill", "alignment", "verticalAlignment" });
        return new ContentTableCell(Field(e, "content") is { } content ? Content(content, $"{path}.content") : Array.Empty<ContentBlock>())
        {
            ColSpan = Int(e, "colSpan") ?? 1,
            RowSpan = Int(e, "rowSpan") ?? 1,
            Fill = String(e, "fill"),
            Alignment = Alignment(e, path),
            VerticalAlignment = String(e, "verticalAlignment"),
        };
    }

    // ─── Text ───────────────────────────────────────────────────────────

    private static IReadOnlyList<InlineContent> Text(JsonElement e, string path) =>
        e.ValueKind == JsonValueKind.Array ? List(e, path, "text items", Inline) : new[] { Inline(e, path) };

    private static InlineContent Inline(JsonElement e, string path)
    {
        if (e.ValueKind == JsonValueKind.String) return e.GetString()!;
        if (e.ValueKind != JsonValueKind.Object)
            throw Invalid(path, $"expected a markdown string or a text item object, got {Describe(e)}");
        var type = Field(e, "type") is { ValueKind: JsonValueKind.String } given ? given.GetString()! : "text";
        switch (type)
        {
            case "text":
                Check(e, path, "a text item", new[] { "type", "text", "link" }, FontFields);
                return new InlineText(RequiredString(e, path, "a text item", "text")) { Font = Font(e), Link = String(e, "link") };
            case "pageNumber":
                Check(e, path, "a page number", new[] { "type", "field", "format" }, FontFields);
                return new InlinePageNumber(At($"{path}.field",
                    () => DocxSessionJson.ParseOptionalPageNumberField(String(e, "field"))) ?? PageNumberField.CurrentPage)
                {
                    Format = At($"{path}.format", () => DocxSessionJson.ParseNumberFormatOrNull(String(e, "format"))),
                    Font = Font(e),
                };
            case "footnote":
                Check(e, path, "a footnote", new[] { "type", "text", "endnote" });
                return new InlineFootnote(RequiredString(e, path, "a footnote", "text")) { Endnote = Flag(e, "endnote") };
            case "image":
                Check(e, path, "an image", new[] { "type", "image" }, ImageFields);
                return new InlineImage(Bytes(e, path)) { Options = Image(e, path) };
            case "crossReference":
                Check(e, path, "a cross-reference", new[]
                {
                    "type", "bookmark", "referenceNumber", "hyperlink", "includePosition", "pageNumber",
                    "numberNoContext", "numberFullContext", "cachedPage",
                });
                return new InlineCrossReference(RequiredString(e, path, "a cross-reference", "bookmark"))
                {
                    Options = DocxSessionJson.ParseCrossReferenceOptions(e),
                };
            default:
                throw Invalid(path, $"there is no text item type \"{type}\"; expected one of text, pageNumber, footnote, image, crossReference");
        }
    }

    private static byte[] Bytes(JsonElement e, string path)
    {
        var base64 = RequiredString(e, path, "an image", "image");
        try
        {
            return Convert.FromBase64String(base64);
        }
        catch (FormatException ex)
        {
            throw new ArgumentException($"{path}.image: expected the picture's bytes as base64, got something else", ex);
        }
    }

    private static ImageInsertOptions Image(JsonElement e, string path)
    {
        if (Field(e, "floatingLayout") is { } layout)
        {
            path = $"{path}.floatingLayout";
            Check(layout, path, "a floating layout", FloatingFields);
            if (Field(layout, "wrapPolygon") is { } polygon)
            {
                path = $"{path}.wrapPolygon";
                Check(polygon, path, "a wrap polygon", new[] { "points", "edited" });
                _ = List(Required(polygon, path, "a wrap polygon", "points"), $"{path}.points", "points", (point, at) =>
                {
                    Check(point, at, "a point", new[] { "x", "y" });
                    return point;
                });
            }
        }
        return At(path, () => DocxSessionJson.ParseImageInsertOptions(e));
    }

    // ─── Options ────────────────────────────────────────────────────────

    private static DocumentOptions Options(JsonElement e)
    {
        Check(e, "options", "the options object", new[]
        {
            "title", "subject", "author", "keywords", "description", "fontFamily", "fontSizePts", "styles", "headingNumbering",
        }, SectionFields);
        return Section(
            new DocumentOptions
            {
                Title = String(e, "title"),
                Subject = String(e, "subject"),
                Author = String(e, "author"),
                Keywords = String(e, "keywords"),
                Description = String(e, "description"),
                FontFamily = String(e, "fontFamily"),
                FontSizePts = Field(e, "fontSizePts")?.GetDouble(),
                Styles = Field(e, "styles") is { } styles
                    ? styles.EnumerateObject().ToDictionary(s => s.Name, s => Style(s.Value, $"styles.{s.Name}"), StringComparer.Ordinal)
                    : null,
                HeadingNumbering = Field(e, "headingNumbering") is { } levels ? Levels(levels, "headingNumbering") : null,
            }, e, "");
    }

    private static StyleDefinition Style(JsonElement e, string path)
    {
        Check(e, path, "a style", new[] { "name", "basedOn", "next", "character" }, FormatFields, FontFields);
        return new StyleDefinition
        {
            Name = String(e, "name"),
            BasedOn = String(e, "basedOn"),
            Next = String(e, "next"),
            Character = Flag(e, "character"),
            Format = Format(e, path),
            Font = Font(e),
        };
    }

    private static T Section<T>(T options, JsonElement e, string prefix)
        where T : SectionOptions
    {
        IReadOnlyList<ContentBlock>? Story(string name) => Field(e, name) is { } story ? Content(story, $"{prefix}{name}") : null;
        if (Field(e, "page") is { } page)
        {
            Check(page, $"{prefix}page", "the page setup", PageFields);
            CheckKind(page, $"{prefix}page", "size", Kind.String);
        }
        if (Field(e, "pageNumbering") is { } numbering)
        {
            Check(numbering, $"{prefix}pageNumbering", "the page numbering", new[] { "start", "format" });
            CheckKind(numbering, $"{prefix}pageNumbering", "start", Kind.Number);
        }
        return options with
        {
            Page = Field(e, "page") is { } setup ? At($"{prefix}page", () => DocxSessionJson.ParsePageSetupOp(setup)) : null,
            PageNumbering = Field(e, "pageNumbering") is { } op ? At($"{prefix}pageNumbering", () => DocxSessionJson.ParsePageNumberingOp(op)) : null,
            Header = Story("header"),
            Footer = Story("footer"),
            FirstPageHeader = Story("firstPageHeader"),
            FirstPageFooter = Story("firstPageFooter"),
            EvenPageHeader = Story("evenPageHeader"),
            EvenPageFooter = Story("evenPageFooter"),
        };
    }

    /// <summary>Numbering levels; one that gives no <c>level</c> is the next, so a plain array reads from
    /// the top level down.</summary>
    private static IReadOnlyList<ListLevelSpec> Levels(JsonElement e, string path)
    {
        int next = 0;
        return List(e, path, "numbering levels", (level, at) =>
        {
            Check(level, at, "a numbering level",
                new[] { "level", "format", "text", "start", "numberPositionTwips", "textPositionTwips", "legal" });
            CheckKind(level, at, "start", Kind.Number);
            CheckKind(level, at, "text", Kind.String);
            var spec = At(at, () => DocxSessionJson.ParseListLevelSpec(level, next));
            next = spec.Level + 1;
            return spec;
        });
    }
}
