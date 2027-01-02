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

    /// <summary>Parse <paramref name="markdown"/> as the text of one paragraph: inline markup only, so
    /// a leading <c>#</c>, <c>1.</c> or <c>|</c> is text.</summary>
    public static ParseResult ParseInlineText(string markdown)
    {
        if (XmlText.ValidatePayload(markdown) is { } error)
            return ParseResult.Fail(error.Code, error.Message);
        try
        {
            return ParseResult.Ok(new[]
            {
                new ParsedBlock(ParserBlockKind.Paragraph, 0, ParseInline(markdown.Replace("\r\n", "\n"))),
            });
        }
        catch (MarkdownPayloadException ex)
        {
            return ParseResult.Fail(ex.Code, ex.Message);
        }
    }

    // ─── Pipe tables and rules ──────────────────────────────────────────

    /// <summary>
    /// Cut <paramref name="markdown"/> where a pipe table or a horizontal rule (<c>---</c>, <c>***</c>
    /// or <c>___</c> on a line after a blank one) stands: those become typed blocks, and the text
    /// between stays markdown for <see cref="Parse"/>, which has no paragraph to write either as.
    /// Nothing inside a code fence is cut.
    /// </summary>
    public static IEnumerable<ContentBlock> SplitTablesAndRules(string markdown)
    {
        var lines = markdown.Replace("\r\n", "\n").Split('\n');
        int from = 0, fence = 0;
        MarkdownBlock? TextBefore(int line)
        {
            var text = string.Join("\n", lines[from..line]);
            return string.IsNullOrWhiteSpace(text) ? null : new MarkdownBlock(text);
        }

        for (int i = 0; i < lines.Length; i++)
        {
            fence = FenceAfter(lines[i], fence);
            if (fence > 0) continue;
            bool blockStart = i == from || lines[i - 1].Length == 0;
            if (blockStart && IsRule(lines[i]))
            {
                if (TextBefore(i) is { } text) yield return text;
                yield return new HorizontalRuleBlock();
                from = i + 1;
            }
            else if (i + 1 < lines.Length && IsTableLine(lines[i]) && ColumnAlignments(lines[i + 1]) is { } alignments)
            {
                if (TextBefore(i) is { } text) yield return text;
                int end = i + 2;
                while (end < lines.Length && IsTableLine(lines[end])) end++;
                yield return PipeTable(lines[i..end], alignments);
                from = end;
                i = end - 1;
            }
        }
        if (TextBefore(lines.Length) is { } rest) yield return rest;
    }

    /// <summary>The length of the code fence still open after <paramref name="line"/>, 0 for none, when one
    /// of <paramref name="open"/> backticks was open before it. Only a bare line of at least as many
    /// closes it; any other backticks are code.</summary>
    private static int FenceAfter(string line, int open)
    {
        int ticks = line.Length - line.TrimStart('`').Length;
        if (open == 0) return ticks >= 3 ? ticks : 0;
        return ticks >= open && string.IsNullOrWhiteSpace(line[ticks..]) ? 0 : open;
    }

    private static bool IsRule(string line)
    {
        var marks = line.Trim();
        return marks.Length >= 3 && marks[0] is '-' or '*' or '_' && marks.All(c => c == marks[0]);
    }

    private static bool IsTableLine(string line) => line.TrimStart().StartsWith('|');

    /// <summary>The alignments a table's delimiter row (<c>| --- | :-: | --: |</c>) gives its columns, or
    /// null when the line is not one.</summary>
    private static List<ParagraphAlignment?>? ColumnAlignments(string line)
    {
        if (!IsTableLine(line)) return null;
        var alignments = new List<ParagraphAlignment?>();
        foreach (var cell in TableCells(line))
        {
            var dashes = cell.Trim(':');
            if (dashes.Length == 0 || dashes.Any(c => c != '-')) return null;
            alignments.Add((cell[0] == ':', cell[^1] == ':') switch
            {
                (true, true) => ParagraphAlignment.Center,
                (false, true) => ParagraphAlignment.Right,
                (true, false) => ParagraphAlignment.Left,
                _ => null,
            });
        }
        return alignments;
    }

    /// <summary>The cells of one table line, trimmed. An escaped pipe (<c>\|</c>) is text.</summary>
    private static List<string> TableCells(string line)
    {
        var cells = new List<string>();
        var cell = new StringBuilder();
        var row = line.Trim();
        for (int i = 1; i < row.Length; i++)
        {
            if (row[i] == '\\' && i + 1 < row.Length && row[i + 1] == '|') { cell.Append('|'); i++; }
            else if (row[i] == '|') { cells.Add(cell.ToString().Trim()); cell.Clear(); }
            else cell.Append(row[i]);
        }
        if (cell.ToString().Trim() is { Length: > 0 } last) cells.Add(last);
        return cells;
    }

    /// <summary>A pipe table. As in GitHub's markdown, the header decides the column count: a short row
    /// is filled out with empty cells and a long one cut. A header with no text in it is the syntax's
    /// way to write a table without one, so it is left out.</summary>
    private static TableBlock PipeTable(string[] lines, List<ParagraphAlignment?> alignments)
    {
        var rows = new List<IReadOnlyList<ContentTableCell>>();
        for (int i = 0; i < lines.Length; i++)
        {
            if (i == 1) continue;
            var cells = TableCells(lines[i]);
            rows.Add(Enumerable.Range(0, alignments.Count)
                .Select(c => c < cells.Count && cells[c].Length > 0
                    ? new ContentTableCell(new ParagraphBlock(cells[c].Replace("<br>", "\n", StringComparison.OrdinalIgnoreCase))) : "")
                .ToList());
        }
        bool headed = TableCells(lines[0]).Any(text => text.Length > 0);
        if (!headed && rows.Count > 1) rows.RemoveAt(0);
        return new TableBlock(rows) { HeaderRows = headed ? 1 : 0, ColumnAlignments = alignments };
    }

    // ─── Block splitter ─────────────────────────────────────────────────

    private static List<string> SplitBlocks(string md)
    {
        var normalized = md.Replace("\r\n", "\n");
        var lines = normalized.Split('\n');
        var result = new List<string>();
        var buf = new StringBuilder();
        int fence = 0;

        void Flush()
        {
            if (buf.Length > 0) { result.Add(buf.ToString()); buf.Clear(); }
        }

        foreach (var line in lines)
        {
            int open = fence;
            fence = FenceAfter(line, open);
            if (fence != open)
            {
                if (fence > 0) Flush();
                if (buf.Length > 0) buf.Append('\n');
                buf.Append(line);
                if (fence == 0) Flush();
                continue;
            }
            if (fence == 0 && line.Length == 0) { Flush(); continue; }
            if (fence == 0 && IsListLine(line)) { Flush(); buf.Append(line); Flush(); continue; }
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
            // (a fence nothing closes runs to the end)
            var code = raw.Split('\n');
            bool closed = code.Length > 1 && FenceAfter(code[^1], FenceAfter(code[0], 0)) == 0;
            string inner = string.Join("\n", closed ? code[1..^1] : code[1..]);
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
