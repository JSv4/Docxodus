// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// Makes every bookmark id in a document unique, keeping each <c>w:bookmarkStart</c> paired with its
/// <c>w:bookmarkEnd</c> (issue #840).
/// <para>A comparison keeps content from both documents — a deleted original paragraph beside the inserted
/// revised table — and both documents number their bookmarks from 0, so their ids collide. The id is the only
/// link from an end to its start, so the pairing has to be worked out before an id can change. A start and an
/// end cloned from the same document share its revision side: the original's markers sit in deleted content,
/// the revised document's in inserted content, and a bookmark both kept is bare. Each end therefore closes the
/// earliest open start of its id on its own side; failing that, one it can share with a bookmark both kept (an
/// unchanged start, or any start when the end is unchanged), so a deleted end never closes an inserted start while
/// that start can still find an end of its own side; and failing that, once every end has been read, the earliest
/// start of its id still open. Once the inputs' ids are aligned (<see cref="AlignIds"/>), the two documents' copies
/// of one bookmark share an id, and a deleted end that closed the revised document's start ahead of that start's own
/// end left the revised bookmark without it (issue #1957).</para>
/// <para>Of the bookmarks that share an id, one keeps it and the others take fresh ids above every id in the
/// document; a bookmark the comparison left untouched keeps its id first. ECMA-376 makes an id unique per document,
/// so every story shares one id space, but two untouched bookmarks in different stories already
/// shared their id in the source document and are left alone. A bookmark inside math or a drawing is renumbered
/// like any other: the IR leaves bookmark ids out of that content's hash (<see cref="Ir.IrHasher"/>).</para>
/// <para>An end whose start is gone marks nothing and is dropped.</para>
/// </summary>
internal static class BookmarkIds
{
    private enum Side
    {
        Unchanged,
        Deleted,
        Inserted,
    }

    private sealed record Bookmark(XElement? Start, XElement? End)
    {
        public IEnumerable<XElement> Markers => new[] { Start, End }.OfType<XElement>();
    }

    /// <summary>
    /// Give each bookmark of <paramref name="revisions"/> the id <paramref name="baseline"/> gives the bookmark of the same
    /// name, and every other bookmark an id no bookmark of the baseline uses, before comparison
    /// (issue #1957), as <see cref="CommentOps.AlignIds"/> does for comments. A redline holds both documents' markers, and
    /// an end finds its start only by id. Word numbers bookmarks in document order, so once a bookmark is added or removed
    /// ahead of others, the two drafts' ids name different bookmarks: the bookmark pass then missed the original's end of a
    /// bookmark both documents have, or closed one document's bookmark with the other's end. With the ids aligned, an id
    /// names one bookmark across the whole redline. Each package is read without being opened, as most need no change;
    /// returns the original packages when no id changes and never mutates a caller's snapshot.
    /// </summary>
    internal static IReadOnlyList<WmlDocument> AlignIds(WmlDocument baseline, IReadOnlyList<WmlDocument> revisions)
    {
        var documents = new[] { baseline }.Concat(revisions).ToArray();
        var markers = documents.Select(ReadMarkers).ToArray();
        var shared = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (_, id, name) in markers[0].Where(marker => !string.IsNullOrEmpty(marker.Name)))
            shared.TryAdd(name!, id);
        var used = markers.SelectMany(list => list).Select(marker => marker.Id).ToHashSet(StringComparer.Ordinal);
        var assigned = markers[0].Select(marker => marker.Id).ToHashSet(StringComparer.Ordinal);
        int next = 0;
        for (int index = 1; index < documents.Length; index++)
        {
            // Ids are read per part: a document may number its notes' or headers' bookmarks apart from its body's.
            var claimed = new HashSet<(string Entry, string Id)>();
            var seen = new HashSet<(string Entry, string Id)>();
            var remap = new Dictionary<(string Entry, string Id), string>();
            foreach (var (entry, id, name) in markers[index].Where(marker => marker.Name is not null))
            {
                if (!seen.Add((entry, id)))
                    continue; // a second start under one id keeps the first one's
                string target;
                if (shared.TryGetValue(name!, out var baselineId) && claimed.Add((entry, baselineId)))
                    target = baselineId;
                else if (!assigned.Contains(id) && claimed.Add((entry, id)))
                    target = id;
                else
                {
                    do { target = (next++).ToString(CultureInfo.InvariantCulture); } while (used.Contains(target));
                    used.Add(target);
                    claimed.Add((entry, target));
                }
                if (target != id)
                    remap[(entry, id)] = target;
            }
            assigned.UnionWith(claimed.Select(c => c.Id));
            if (remap.Count == 0)
                continue;
            var entries = remap.Keys.Select(key => key.Entry).ToHashSet();
            using var output = new OpenXmlMemoryStreamDocument(documents[index]);
            using (var package = output.GetMeasuredWordprocessingDocument())
            {
                var main = package.MainDocumentPart!;
                foreach (var part in StoryParts(main))
                {
                    var entry = EntryName(part.Uri.OriginalString);
                    if (!entries.Contains(entry) || part.GetXDocument().Root is not { } root)
                        continue;
                    foreach (var marker in root.Descendants().Where(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd))
                        if ((string?)marker.Attribute(W.id) is { } id && remap.TryGetValue((entry, id), out var mapped))
                            marker.SetAttributeValue(W.id, mapped);
                    part.PutXDocument();
                }
            }
            documents[index] = output.GetModifiedWmlDocument();
        }
        return documents.Skip(1).ToArray();
    }

    /// <summary>A part's name as <see cref="ReadMarkers"/> keys it: its path in the package, without the leading slash, in
    /// lower case.</summary>
    private static string EntryName(string path) => path.TrimStart('/').ToLowerInvariant();

    private static readonly XmlReaderSettings MarkerReadSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        IgnoreWhitespace = true,
    };

    /// <summary>Every bookmark start and end in the XML parts of <paramref name="document"/>, in document order within each
    /// part: the part's name (<see cref="EntryName"/>), the marker's id, and a start's name (null for an end). The package is streamed, not
    /// opened. A glossary document numbers its bookmarks on its own and is left out, as is a part that is not well-formed
    /// XML, which holds no story the comparison reads.</summary>
    private static List<(string Entry, string Id, string? Name)> ReadMarkers(WmlDocument document)
    {
        var markers = new List<(string, string, string?)>();
        string ns = W.w.NamespaceName;
        using var zip = new ZipArchive(new MemoryStream(document.DocumentByteArray, writable: false), ZipArchiveMode.Read);
        foreach (var entry in zip.Entries)
        {
            if (!entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
                entry.FullName.Contains("/glossary/", StringComparison.OrdinalIgnoreCase))
                continue;
            var found = new List<(string, string, string?)>();
            try
            {
                using var stream = entry.Open();
                using var reader = XmlReader.Create(stream, MarkerReadSettings);
                while (reader.Read())
                    if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == ns &&
                        reader.LocalName is "bookmarkStart" or "bookmarkEnd" && reader.GetAttribute("id", ns) is { } id)
                        found.Add((EntryName(entry.FullName), id, reader.LocalName == "bookmarkStart" ? reader.GetAttribute("name", ns) ?? "" : null));
            }
            catch (XmlException)
            {
                continue;
            }
            markers.AddRange(found);
        }
        return markers;
    }

    /// <summary>The parts of <paramref name="main"/> that hold stories: the main document, its headers, footers, footnotes,
    /// endnotes and comments.</summary>
    private static IEnumerable<OpenXmlPart> StoryParts(MainDocumentPart main) =>
        new OpenXmlPart[] { main }.Concat(main.HeaderParts).Concat(main.FooterParts)
            .Concat(new OpenXmlPart?[] { main.FootnotesPart, main.EndnotesPart, main.WordprocessingCommentsPart }.OfType<OpenXmlPart>());

    /// <summary>Renumber the bookmarks of every story of <paramref name="main"/> (body, headers, footers,
    /// footnotes, endnotes, comments) whose id another bookmark already uses, and write back each part that
    /// changed. Returns whether any did.</summary>
    internal static bool MakeUnique(MainDocumentPart main)
    {
        var parts = StoryParts(main).ToList();

        var changed = MakeUnique(parts.Select(part => part.GetXDocument().Root).OfType<XElement>().ToList());
        foreach (var part in parts.Where(part => part.GetXDocument().Root is { } root && changed.Contains(root)))
            part.PutXDocument();
        return changed.Count > 0;
    }

    /// <summary>Renumber the bookmarks under <paramref name="storyRoots"/>, which share one id space; a bookmark
    /// pairs only within its own root. Returns the roots that changed.</summary>
    internal static HashSet<XElement> MakeUnique(IReadOnlyList<XElement> storyRoots)
    {
        var changed = new HashSet<XElement>();
        var bookmarks = new List<(XElement Root, Bookmark Bookmark)>();
        foreach (var root in storyRoots)
        {
            var paired = Pair(root);
            var unclosed = paired.Where(b => b.End is null).Select(IdOf).ToHashSet();
            foreach (var bookmark in paired)
            {
                // An end whose start is gone (a renderer dropped the start's content) marks nothing, and its id
                // would still collide. An end is kept while a start of its id is still open, as when a source
                // wrote the end first.
                if (bookmark.Start is null && !unclosed.Contains(IdOf(bookmark)))
                {
                    var wrapper = bookmark.End!.Parent;
                    bookmark.End.Remove();
                    if (wrapper is { Parent: not null, HasElements: false } && (wrapper.Name == W.ins || wrapper.Name == W.del))
                        wrapper.Remove();
                    changed.Add(root);
                    continue;
                }
                bookmarks.Add((root, bookmark));
            }
        }

        var duplicated = bookmarks.GroupBy(b => IdOf(b.Bookmark)).Where(g => g.Count() > 1).ToList();
        if (duplicated.Count == 0)
            return changed;

        int next = bookmarks.Select(b => int.TryParse(IdOf(b.Bookmark), out var id) ? id : 0)
            .DefaultIfEmpty(0).Max() + 1;
        foreach (var group in duplicated)
        {
            // Bookmarks the comparison left untouched keep their ids first. Two of those in different stories
            // already shared the id in the source document, so they stay as they are; any other two collide.
            var kept = new List<(XElement Root, bool Unchanged)>();
            foreach (var (root, bookmark) in group.OrderBy(b => IsUnchanged(b.Bookmark) ? 0 : 1))
            {
                var unchanged = IsUnchanged(bookmark);
                if (!kept.Any(k => k.Root == root || !(k.Unchanged && unchanged)))
                {
                    kept.Add((root, unchanged));
                    continue;
                }

                var fresh = (next++).ToString(System.Globalization.CultureInfo.InvariantCulture);
                foreach (var marker in bookmark.Markers)
                    marker.SetAttributeValue(W.id, fresh);
                changed.Add(root);
            }
        }
        return changed;
    }

    /// <summary>Match ends before normalization moves markers or changes their revision side. Two
    /// drafts can use the same numeric id for different names, even in the same paragraph.</summary>
    internal static Dictionary<XElement, XElement> PairedStarts(XElement root) =>
        Pair(root).Where(b => b.Start != null && b.End != null).ToDictionary(b => b.End!, b => b.Start!);

    /// <summary>The bookmarks under <paramref name="root"/> in document order of their first marker; a start
    /// without an end, or an end without a start, is a bookmark of its own.</summary>
    private static List<Bookmark> Pair(XElement root)
    {
        var bookmarks = new List<Bookmark?>();
        var open = new Dictionary<string, List<(XElement Start, int Index)>>();
        var otherSide = new List<(XElement End, string Id, int Index)>();
        foreach (var marker in root.Descendants().Where(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd))
        {
            var id = (string?)marker.Attribute(W.id) ?? string.Empty;
            if (marker.Name == W.bookmarkStart)
            {
                if (!open.TryGetValue(id, out var starts))
                    open[id] = starts = new List<(XElement, int)>();
                starts.Add((marker, bookmarks.Count));
                bookmarks.Add(new Bookmark(marker, null));
                continue;
            }

            if (open.TryGetValue(id, out var candidates) && candidates.Count > 0)
            {
                var side = SideOf(marker);
                var match = candidates.FindIndex(c => SideOf(c.Start) == side);
                // A bookmark both documents kept can be split: its start in unchanged content, its end in
                // content one side changed. It still never pairs a deleted end with an inserted start.
                if (match < 0)
                    match = candidates.FindIndex(c => SideOf(c.Start) == Side.Unchanged || side == Side.Unchanged);
                if (match < 0)
                {
                    // Only the other side's starts are open: pair with one of them only if no end of its own side
                    // comes later (issue #1957).
                    otherSide.Add((marker, id, bookmarks.Count));
                    bookmarks.Add(new Bookmark(null, marker));
                    continue;
                }
                var (start, index) = candidates[match];
                candidates.RemoveAt(match);
                bookmarks[index] = new Bookmark(start, marker);
            }
            else
            {
                bookmarks.Add(new Bookmark(null, marker));
            }
        }
        foreach (var (end, id, endIndex) in otherSide)
        {
            if (open[id].Count == 0)
                continue;
            var (start, index) = open[id][0];
            open[id].RemoveAt(0);
            bookmarks[index] = new Bookmark(start, end);
            bookmarks[endIndex] = null;
        }
        return bookmarks.OfType<Bookmark>().ToList();
    }

    private static string IdOf(Bookmark bookmark) => IdOf(bookmark.Markers.First());

    private static string IdOf(XElement marker) => (string?)marker.Attribute(W.id) ?? string.Empty;

    private static bool IsUnchanged(Bookmark bookmark) => bookmark.Markers.All(m => SideOf(m) == Side.Unchanged);

    /// <summary>The revision side of the innermost tracked container of <paramref name="marker"/>: a run-level
    /// wrapper, or a paragraph mark, row or cell marked as inserted or deleted.</summary>
    private static Side SideOf(XElement marker)
    {
        foreach (var ancestor in marker.Ancestors())
        {
            var name = ancestor.Name;
            if (name == W.del || name == W.moveFrom)
                return Side.Deleted;
            if (name == W.ins || name == W.moveTo)
                return Side.Inserted;
            var mark = name == W.p ? ancestor.Element(W.pPr)?.Element(W.rPr)
                : name == W.tr ? ancestor.Element(W.trPr)
                : null;
            if (mark?.Element(W.del) is not null || mark?.Element(W.moveFrom) is not null)
                return Side.Deleted;
            if (mark?.Element(W.ins) is not null || mark?.Element(W.moveTo) is not null)
                return Side.Inserted;
            if (name == W.tc && ancestor.Element(W.tcPr) is { } cell)
            {
                if (cell.Element(W.cellDel) is not null)
                    return Side.Deleted;
                if (cell.Element(W.cellIns) is not null)
                    return Side.Inserted;
            }
        }
        return Side.Unchanged;
    }
}
