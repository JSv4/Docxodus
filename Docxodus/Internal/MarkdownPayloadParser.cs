// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace Docxodus.Internal;

internal enum ParserBlockKind
{
    Paragraph,
    Heading1, Heading2, Heading3, Heading4, Heading5, Heading6,
    Quote,
    Code,
    BulletItem,
    OrderedItem,
}

internal sealed record ParsedBlock(
    ParserBlockKind Kind,
    int ListLevel,
    IReadOnlyList<XElement> RunElements)
{
    /// <summary>The number an ordered item's marker declares (<c>3.</c> → 3); 1 for every
    /// other block. Only the first item of a list decides where the list starts.</summary>
    public int ListStart { get; init; } = 1;
}

internal sealed record ParseError(EditErrorCode Code, string Message);

internal sealed class ParseResult
{
    public IReadOnlyList<ParsedBlock> Blocks { get; init; } = Array.Empty<ParsedBlock>();
    public ParseError? Error { get; init; }
    public bool Success => Error is null;

    public static ParseResult Ok(IReadOnlyList<ParsedBlock> blocks) => new() { Blocks = blocks };
    public static ParseResult Fail(EditErrorCode code, string msg) =>
        new() { Error = new ParseError(code, msg) };
}

/// <summary>
/// Hand-rolled parser for the projector-symmetric markdown subset accepted by
/// <see cref="DocxSession"/>. Block-level: paragraphs, ATX headings, bulleted +
/// ordered lists (with indent-based nesting), blockquotes, fenced code blocks.
/// Inline: bold, italic, code, strike (GFM), hyperlinks, soft breaks, backslash
/// escapes. Anything outside the subset is rejected with a typed
/// <see cref="EditErrorCode"/> so the caller can pattern-match on remediation.
/// </summary>
internal static class MarkdownPayloadParser
{
    /// <summary>
    /// Special XName used to stash a hyperlink's URL on the parsed
    /// <c>&lt;w:hyperlink&gt;</c> element. <see cref="DocxSession"/> promotes
    /// this to a real relationship before inserting the run into the document.
    /// </summary>
    internal static readonly XName HrefAttr = XName.Get("href", "docxodus:");

    public static ParseResult Parse(string markdown)
    {
        if (XmlText.ValidatePayload(markdown) is { } error)
            return ParseResult.Fail(error.Code, error.Message);
        try
        {
            var rawBlocks = SplitBlocks(markdown);
            var parsed = new List<ParsedBlock>(rawBlocks.Count);
            foreach (var raw in rawBlocks)
            {
                var b = ParseBlock(raw);
                if (b is not null) parsed.Add(b);
            }
            return ParseResult.Ok(parsed);
        }
        catch (MarkdownPayloadException ex)
        {
            return ParseResult.Fail(ex.Code, ex.Message);
        }
    }

    // ─── Block splitter ─────────────────────────────────────────────────

    private static List<string> SplitBlocks(string md)
    {
        var normalized = md.Replace("\r\n", "\n");
        var lines = normalized.Split('\n');
        var result = new List<string>();
        var buf = new StringBuilder();
        bool inFence = false;

        void Flush()
        {
            if (buf.Length > 0) { result.Add(buf.ToString()); buf.Clear(); }
        }

        foreach (var line in lines)
        {
            if (line.StartsWith("```", StringComparison.Ordinal))
            {
                if (!inFence) Flush();
                inFence = !inFence;
                if (buf.Length > 0) buf.Append('\n');
                buf.Append(line);
                if (!inFence) Flush();
                continue;
            }
            if (!inFence && line.Length == 0) { Flush(); continue; }
            if (!inFence && IsListLine(line)) { Flush(); buf.Append(line); Flush(); continue; }
            if (buf.Length > 0) buf.Append('\n');
            buf.Append(line);
        }
        Flush();
        return result;
    }

    private static bool IsListLine(string line)
    {
        int i = 0;
        while (i < line.Length && line[i] == ' ') i++;
        if (i >= line.Length) return false;
        if (line[i] == '-' || line[i] == '*' || line[i] == '+')
            return i + 1 < line.Length && line[i + 1] == ' ';
        int start = i;
        while (i < line.Length && char.IsDigit(line[i])) i++;
        return i > start && i + 1 < line.Length && line[i] == '.' && line[i + 1] == ' ';
    }

    // ─── Block parser ───────────────────────────────────────────────────

    private static ParsedBlock? ParseBlock(string raw)
    {
        if (string.IsNullOrEmpty(raw)) return null;

        // Pipe table detection (early reject)
        if (raw.StartsWith("|", StringComparison.Ordinal)
            && raw.Contains("\n|", StringComparison.Ordinal)
            && raw.Contains("---", StringComparison.Ordinal))
        {
            throw new MarkdownPayloadException(
                EditErrorCode.TableInsertNotSupported,
                "Tables can't be inserted via markdown in v1. Use ReplaceCellContent(anchor, md) to edit an existing cell. InsertTable is planned for v2.");
        }

        // Fenced code
        if (raw.StartsWith("```", StringComparison.Ordinal))
        {
            var firstNl = raw.IndexOf('\n');
            var lastNl = raw.LastIndexOf('\n');
            string inner = firstNl >= 0 && lastNl > firstNl
                ? raw.Substring(firstNl + 1, lastNl - firstNl - 1)
                : "";
            return new ParsedBlock(ParserBlockKind.Code, 0,
                new[] { TextRun(inner, bold: false, italic: false) });
        }

        // ATX headings
        if (raw.StartsWith("#", StringComparison.Ordinal))
        {
            int level = 0;
            while (level < raw.Length && raw[level] == '#') level++;
            if (level >= 1 && level <= 6 && level < raw.Length && raw[level] == ' ')
            {
                var headingText = XmlText.TrimWhitespaceExceptTabs(raw.Substring(level + 1), trimStart: false);
                return new ParsedBlock(
                    (ParserBlockKind)((int)ParserBlockKind.Heading1 + level - 1),
                    0,
                    ParseInline(headingText));
            }
        }

        // Blockquote
        if (raw.StartsWith("> ", StringComparison.Ordinal))
        {
            var quoteText = string.Join("\n",
                raw.Split('\n').Select(l => l.StartsWith("> ", StringComparison.Ordinal) ? l.Substring(2) : l));
            return new ParsedBlock(ParserBlockKind.Quote, 0, ParseInline(quoteText));
        }

        // Lists
        if (IsListLine(raw))
        {
            int indent = 0;
            while (indent < raw.Length && raw[indent] == ' ') indent++;
            int level = indent / 2;
            bool bullet = raw[indent] == '-' || raw[indent] == '*' || raw[indent] == '+';
            int markerEnd;
            if (bullet)
            {
                markerEnd = indent + 2;
            }
            else
            {
                markerEnd = indent;
                while (markerEnd < raw.Length && char.IsDigit(raw[markerEnd])) markerEnd++;
                markerEnd += 2;
            }
            var itemText = XmlText.TrimWhitespaceExceptTabs(raw.Substring(markerEnd), trimStart: false);
            // CommonMark caps an ordered marker at nine digits; a longer run of digits is
            // not a list marker, and a marker of zero starts the list at zero like Word can.
            var digits = bullet ? "" : raw.Substring(indent, markerEnd - 2 - indent);
            int start = bullet || digits.Length > 9
                ? 1
                : int.Parse(digits, System.Globalization.CultureInfo.InvariantCulture);
            return new ParsedBlock(
                bullet ? ParserBlockKind.BulletItem : ParserBlockKind.OrderedItem,
                level,
                ParseInline(itemText))
            {
                ListStart = start,
            };
        }

        return new ParsedBlock(ParserBlockKind.Paragraph, 0, ParseInline(raw));
    }

    // ─── Inline parser ──────────────────────────────────────────────────

    private static IReadOnlyList<XElement> ParseInline(string text)
    {
        // The projector's hard-break marker also occurs inside code, strike and link spans.
        text = text.Replace("  \n", "\n", StringComparison.Ordinal);
        var list = new List<XElement>();
        var sb = new StringBuilder();
        bool bold = false, italic = false;

        void FlushText()
        {
            if (sb.Length == 0) return;
            list.Add(TextRun(sb.ToString(), bold, italic));
            sb.Clear();
        }

        for (int i = 0; i < text.Length; i++)
        {
            var c = text[i];

            if (c == '\\' && i + 1 < text.Length)
            {
                sb.Append(text[++i]);
                continue;
            }

            // Hard line break: a newline WITHIN a paragraph becomes a real w:br (Word's
            // intra-paragraph line break), not a literal '\n' in w:t (which Word renders
            // as a space). GFM's trailing-two-spaces hard-break marker is consumed. This
            // is the write-side mirror of WmlToHtmlConverter's read-side "w:br -> '  \n'".
            if (c == '\n')
            {
                while (sb.Length > 0 && sb[sb.Length - 1] == ' ') sb.Length--;
                FlushText();
                // w:br must live inside a w:r to be valid OOXML and to be seen by the
                // projector's run-scoped AppendRunText.
                list.Add(new XElement(W.r, new XElement(W.br)));
                continue;
            }

            // Code span
            if (c == '`')
            {
                FlushText();
                int end = text.IndexOf('`', i + 1);
                if (end < 0) { sb.Append(c); continue; }
                list.Add(TextRun(text.Substring(i + 1, end - i - 1), bold: false, italic: false, code: true));
                i = end;
                continue;
            }

            // Strike (~~text~~)
            if (c == '~' && i + 1 < text.Length && text[i + 1] == '~')
            {
                FlushText();
                int end = text.IndexOf("~~", i + 2, StringComparison.Ordinal);
                if (end < 0) { sb.Append("~~"); i++; continue; }
                list.Add(TextRun(text.Substring(i + 2, end - i - 2), bold: false, italic: false, strike: true));
                i = end + 1;
                continue;
            }

            // Bold (**text**)
            if (c == '*' && i + 1 < text.Length && text[i + 1] == '*')
            {
                FlushText();
                bold = !bold;
                i++;
                continue;
            }

            // Italic (*text*)
            if (c == '*')
            {
                FlushText();
                italic = !italic;
                continue;
            }

            // Image: ![alt](url) — rejected
            if (c == '!' && i + 1 < text.Length && text[i + 1] == '[')
            {
                throw new MarkdownPayloadException(
                    EditErrorCode.ImageInsertNotSupported,
                    "An ![alt](url) image cannot be resolved from the markdown subset — a picture " +
                    "needs binary bytes, and this parser has no way to fetch a URL. Use the dedicated " +
                    "op instead: DocxSession.InsertImage(anchor, offset, imageBytes, options).");
            }

            // Footnote ref or link
            if (c == '[')
            {
                if (i + 1 < text.Length && text[i + 1] == '^')
                {
                    int close = text.IndexOf(']', i + 2);
                    if (close > 0)
                    {
                        throw new MarkdownPayloadException(
                            EditErrorCode.FootnoteRefNotSupported,
                            "A [^label] footnote/endnote reference cannot be resolved from the markdown subset — " +
                            "the label names a note this payload does not define. Use the dedicated ops instead: " +
                            "DocxSession.InsertFootnote(anchor, offset, markdown) / InsertEndnote(...).");
                    }
                }
                int rb = LinkTextEnd(text, i + 1);
                if (rb > 0 && rb + 1 < text.Length && text[rb + 1] == '(')
                {
                    int rp = LinkAddressEnd(text, rb + 2);
                    if (rp > 0)
                    {
                        FlushText();
                        var linkText = Unescaped(text.Substring(i + 1, rb - i - 1));
                        var url = text.Substring(rb + 2, rp - rb - 2);
                        var hyperlink = new XElement(W.hyperlink,
                            new XAttribute(HrefAttr, url),
                            TextRun(linkText, bold, italic));
                        list.Add(hyperlink);
                        i = rp;
                        continue;
                    }
                }
                sb.Append(c);
                continue;
            }

            // Anchor token: {#cmt:...} → CommentMarker; {#kind:scope:unid} → AnchorToken
            if (c == '{' && i + 1 < text.Length && text[i + 1] == '#')
            {
                int close = text.IndexOf('}', i + 2);
                if (close > 0)
                {
                    var token = text.Substring(i + 2, close - i - 2);
                    if (token.StartsWith("cmt:", StringComparison.Ordinal))
                    {
                        throw new MarkdownPayloadException(
                            EditErrorCode.CommentMarkerNotSupported,
                            "Comment markers are projection output, not input. Use AddComment(anchor, span, author, markdown) to author a comment.");
                    }
                    throw new MarkdownPayloadException(
                        EditErrorCode.AnchorTokenInPayload,
                        "Anchor tokens like {#kind:scope:unid} are projection output, not input. Remove them from the payload.");
                }
            }

            sb.Append(c);
        }

        FlushText();
        return list;
    }

    // ─── Run builder ────────────────────────────────────────────────────

    internal static XElement TextRun(string text, bool bold, bool italic,
        bool code = false, bool strike = false, bool underline = false,
        string? color = null, string? runStyle = null)
    {
        var rPr = new XElement(W.rPr);
        if (bold) rPr.Add(new XElement(W.b));
        if (italic) rPr.Add(new XElement(W.i));
        if (strike) rPr.Add(new XElement(W.strike));
        if (underline) rPr.Add(new XElement(W.u, new XAttribute(W.val, "single")));
        if (code || runStyle is not null)
            rPr.Add(new XElement(W.rStyle, new XAttribute(W.val, runStyle ?? "Code")));
        if (!string.IsNullOrEmpty(color))
            rPr.Add(new XElement(W.color, new XAttribute(W.val, color)));

        var run = new XElement(W.r);
        if (rPr.HasElements) run.Add(rPr);
        run.Add(DocxSession.TextContent(text, W.t));
        return run;
    }

    internal sealed class MarkdownPayloadException : Exception
    {
        public EditErrorCode Code { get; }
        public MarkdownPayloadException(EditErrorCode code, string msg) : base(msg) => Code = code;
    }

    /// <summary>
    /// Where the text of a link that starts at <paramref name="start"/> ends: at its first <c>]</c> that no backslash
    /// escapes, as the editor and the projection escape one in a link's text (#1933). -1 when none follows.
    /// </summary>
    private static int LinkTextEnd(string text, int start)
    {
        for (int at = start; at < text.Length; at++)
        {
            if (text[at] == '\\')
            {
                at++;
            }
            else if (text[at] == ']')
            {
                return at;
            }
        }

        return -1;
    }

    /// <summary>
    /// <paramref name="text"/> with each backslash escape read as the character it escapes: a backslash before ASCII
    /// punctuation, as CommonMark reads one, so a path's own backslash before a letter (<c>C:\docs</c>) stays.
    /// </summary>
    private static string Unescaped(string text)
    {
        if (!text.Contains('\\'))
        {
            return text;
        }

        var sb = new StringBuilder(text.Length);
        for (int at = 0; at < text.Length; at++)
        {
            bool escape = text[at] == '\\' && at + 1 < text.Length && AsciiPunctuation.Contains(text[at + 1]);
            sb.Append(escape ? text[++at] : text[at]);
        }

        return sb.ToString();
    }

    /// <summary>The characters a backslash escapes in CommonMark: ASCII punctuation.</summary>
    private const string AsciiPunctuation = "!\"#$%&'()*+,-./:;<=>?@[\\]^_`{|}~";

    private const string AddressMarkupStops = "\\[]*`~{<\n";

    /// <summary>
    /// Where the address of a link that starts at <paramref name="start"/> ends: at the first <c>)</c> that closes no
    /// <c>(</c> of the address, so an address keeps each pair of brackets it holds, as in
    /// <c>https://en.wikipedia.org/wiki/Foo_(bar)</c> (CommonMark reads a link's address the same way). Past its first
    /// <c>)</c>, the address holds none of the subset's markup: no backslash-escaped character, no <c>[</c> or <c>]</c>
    /// (another link), no <c>*</c>, <c>`</c>, <c>~</c>, <c>{</c> or <c>&lt;</c>, and no line break. When one comes before
    /// the address is closed, the address ends at that first <c>)</c>, and what follows is the paragraph's. The
    /// projection and the editor escape the brackets of text, so a <c>)</c> after a link to an address with an unpaired
    /// <c>(</c> stays text, and no address takes the link or the emphasis after it. -1 when no <c>)</c> follows.
    /// </summary>
    private static int LinkAddressEnd(string text, int start)
    {
        int first = -1;
        int depth = 0;
        for (int at = start; at < text.Length; at++)
        {
            char c = text[at];
            if (first >= 0 && AddressMarkupStops.Contains(c))
            {
                break;
            }

            if (c == '(')
            {
                depth++;
            }
            else if (c == ')')
            {
                if (depth == 0)
                {
                    return at;
                }

                depth--;
                if (first < 0)
                {
                    first = at;
                }
            }
        }

        return first >= 0 ? first : text.IndexOf(')', start);
    }
}
