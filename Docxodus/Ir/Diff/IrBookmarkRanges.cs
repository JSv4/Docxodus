using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Docxodus.Internal;

namespace Docxodus.Ir.Diff;

/// <summary>
/// Puts each bookmark where each document has it (issue #1957). The IR leaves bookmarks out, so the renderer draws one
/// document's markers beside unchanged text and can drop, repeat or misplace the other's. Accept All must show the
/// revised document's range and Reject All the original's. Each view reads as its document does, so a marker's place in
/// the document, counted in characters and paragraph marks, is also its place in the view.
/// </summary>
internal static partial class IrMarkupRenderer
{
    /// <summary>One step of <see cref="WalkViews"/>: a child of <paramref name="Container"/>, or the mark of the paragraph
    /// <paramref name="Container"/> when <paramref name="Child"/> is null. <paramref name="Accept"/> and
    /// <paramref name="Reject"/> count what each view keeps before it, and <paramref name="Width"/> what it adds.
    /// Accept All drops it when it is <paramref name="Deleted"/>, Reject All when it is <paramref name="Inserted"/>.</summary>
    private readonly record struct ViewStep(
        XElement Container, XElement? Child, int Accept, int Reject, int Width, bool Deleted, bool Inserted);

    /// <summary>Where a marker is needed: what each view that shows it has before it (<see cref="NotShown"/> for one that does
    /// not), and what holds it in its own document (<see cref="Holders"/>). Of equally good spots the first is taken, or
    /// the last, so that a range starts late and ends early.</summary>
    private readonly record struct MarkerPlace(int Accept, int Reject, string Holders, bool Last);

    /// <summary>A spot for a marker: in front of <paramref name="Before"/>, or <paramref name="Offset"/> characters into it
    /// when it is text; at the end of <paramref name="Container"/> when it is null.</summary>
    private readonly record struct MarkerSpot(XElement Container, XElement? Before, int Offset);

    private const int NotShown = -1;

    /// <summary>The bookmark Word puts at the last edit on every save. Its move is no change to track, so when both documents
    /// have it, one untracked pair stands where the revised document does.</summary>
    private const string LastEdit = "_GoBack";

    /// <summary>
    /// Move, split or restore the bookmarks <paramref name="names"/> of the redline story <paramref name="root"/> that a
    /// view shows elsewhere than its document has them. One untracked pair of markers serves both views where the text
    /// allows it. Otherwise each view gets a pair of its own, the revised document's tracked as inserted and the
    /// original's as deleted. Returns whether anything changed. A bookmark that is right in both views is left alone.
    /// So is every bookmark when a view does not read as its document does, as when it keeps a pending change only one
    /// document has: the counts would then name other places. The first round, <paramref name="onePair"/>, places the bookmarks
    /// one pair can serve, and ends with a second round for the others.
    /// </summary>
    private static bool PlaceBookmarksPerView(XElement root, XElement original, XElement revised, IReadOnlyList<string> names,
        RenderState state, bool onePair = true)
    {
        foreach (var revision in root.Descendants().Where(e => IrPreservedSources.TrackedRevisionNames.Contains(e.Name)))
        {
            revision.RemoveAnnotations<SameInBothViews>();
            if (state.LeftPreservedOriginals is not null && state.KeptRevisionIds.Contains((string?)revision.Attribute(W.id) ?? ""))
                revision.AddAnnotation(new SameInBothViews(Accepted: true));
            else if (state.AuthorOverride is { } reviewer && (string?)revision.Attribute(W.author) != reviewer)
                revision.AddAnnotation(new SameInBothViews(Accepted: false));
        }
        var (before, after, now) = (ReadBookmarks(original), ReadBookmarks(revised), ReadBookmarks(root));
        // Another reviewer who moved a bookmark into text of their own keeps it there. Only a removal overrides that.
        var wrong = names.Where(name => IsRangeOrNone(before[name]) && IsRangeOrNone(after[name]) &&
            !(IsRight(name, reject: false) && IsRight(name, reject: true)) &&
            (name == LastEdit ? onePair && before[name].Any() : onePair || !(after[name].Any() && now[name].Any(IsInOthersText)))).ToHashSet();
        if (wrong.Count == 0 ||
            onePair && (ViewText(root, true) != ViewText(original, false) || ViewText(root, false) != ViewText(revised, false)))
            return false;

        // Count the markers that stay as characters too, so that a marker put beside one goes on the right side of it.
        var (keptInAccept, keptInReject) = (Kept(after, reject: false), Kept(before, reject: true));
        (before, after) = (ReadBookmarks(original, keptInReject), ReadBookmarks(revised, keptInAccept));
        var needed = wrong.ToDictionary(name => name, name => (name == LastEdit
            ? after[name].Select(a => Marker(after[name], a, a.Accept, NotShown))
            : onePair ? after[name].Zip(before[name], (a, b) => Marker(after[name], a, a.Accept, b.Accept))
            : after[name].Select(a => Marker(after[name], a, a.Accept, NotShown))
                .Concat(before[name].Select(b => Marker(before[name], b, NotShown, b.Accept)))).ToList());
        var spots = FindSpots(root, keptInAccept, keptInReject, needed.Values.SelectMany(markers => markers).Select(m => m.Place).Distinct());
        // One pair has one place, so it serves only markers that both documents hold alike, such as both in a paragraph.
        var placed = wrong.Where(name => needed[name].All(m => spots.ContainsKey(m.Place)) && (!onePair ||
            needed[name].Count > 0 && (name == LastEdit || after[name].Zip(before[name]).All(m => Holders(m.First.Container) == Holders(m.Second.Container))))).ToList();

        // Clone them in the order each document has them, so that markers sharing a spot keep it.
        var places = placed.SelectMany(name => needed[name]).ToDictionary(m => m.Source, m => m.Place);
        var markers = new List<(MarkerSpot Spot, XElement Marker)>();
        foreach (var source in revised.Descendants().Concat(original.Descendants()).Where(places.ContainsKey))
        {
            var (place, marker) = (places[source], StripUnids(new XElement(source)));
            var revision = place.Accept == NotShown ? W.del : W.ins;
            markers.Add((spots[place], onePair ? marker : new XElement(revision, state.RevisionAttributes(), marker)));
        }

        // From the end of a text back, so that a split leaves the offsets before it right.
        foreach (var here in markers.ToLookup(m => m.Spot, m => m.Marker).OrderByDescending(here => here.Key.Offset))
            if (here.Key.Before is not { } next)
                here.Key.Container.Add(here);
            else if (here.Key.Container.Name == W.r)
                InsertAtSourceLeaf(next, here.Key.Offset, next.Value.Length, here.ToList(), state.NextId);
            else
                next.AddBeforeSelf(here);
        markers.ForEach(m => LiftOutOfRevision(m.Marker, state));
        placed.SelectMany(name => now[name]).ToList().ForEach(m => RemoveBookmarkMarker(m.Child!));
        return placed.Count > 0 | (onePair && PlaceBookmarksPerView(root, original, revised, names, state, onePair: false));

        // Neither view shows a marker there, or anything else in its paragraph.
        static bool IsInOthersText(ViewStep marker) => marker.Deleted && marker.Inserted ||
            IsInWholeBlockRevisedParagraph(marker.Child!) && TrackedAs(marker.Child!.Ancestors(W.p).First()) == (true, true);

        static bool IsRangeOrNone(IEnumerable<ViewStep> markers) => !markers.Any() ||
            markers.Select(m => m.Child!.Name).SequenceEqual(new[] { W.bookmarkStart, W.bookmarkEnd }) && markers.All(m => IsRunLevelBookmark(m.Child!));

        // The view shows the bookmark where the document has it, with both markers from one pair.
        bool IsRight(string name, bool reject)
        {
            var shown = now[name].Where(m => !(reject ? m.Inserted : m.Deleted)).ToList();
            return shown.Select(m => (m.Child!.Name, reject ? m.Reject : m.Accept))
                    .SequenceEqual((reject ? before : after)[name].Select(m => (m.Child!.Name, m.Accept))) &&
                shown.GroupBy(m => (string?)m.Child!.Attribute(W.id)).All(pair => pair.Count() == 2);
        }

        HashSet<XElement> Kept(ILookup<string, ViewStep> document, bool reject) => document
            .Where(range => !wrong.Contains(range.Key) && IsRight(range.Key, reject))
            .SelectMany(range => range.Concat(now[range.Key])).Select(m => m.Child!).ToHashSet();

        static (XElement Source, MarkerPlace Place) Marker(IEnumerable<ViewStep> range, ViewStep marker, int accept, int reject) =>
            (marker.Child!, new(accept, reject, Holders(marker.Container),
                Last: marker.Child!.Name == W.bookmarkStart && range.First().Accept < range.Last().Accept));
    }

    /// <summary>Divide the revision around <paramref name="marker"/>, if any, so that no view drops the marker with it.</summary>
    private static void LiftOutOfRevision(XElement marker, RenderState state)
    {
        while (marker.Parent is { } revision && IsRevision(revision))
        {
            var after = marker.ElementsAfterSelf().ToList();
            after.Remove();
            marker.Remove();
            var rest = new XElement(revision.Name, revision.Attributes(), after);
            rest.SetAttributeValue(W.id, state.NextId());
            if (state.KeptRevisionIds.Contains((string?)revision.Attribute(W.id) ?? ""))
                state.KeptRevisionIds.Add((string)rest.Attribute(W.id)!);
            revision.AddAfterSelf(marker, rest.HasElements ? rest : null);
            if (!revision.HasElements)
                revision.Remove();
        }
    }

    /// <summary>The bookmark markers of <paramref name="story"/> in document order, by bookmark name. An end takes the name
    /// of its start or, when it has none, of another start with its id.</summary>
    private static ILookup<string, ViewStep> ReadBookmarks(XElement story, HashSet<XElement>? kept = null)
    {
        var markers = new List<ViewStep>();
        WalkViews(story, step =>
        {
            if (step.Child?.Name == W.bookmarkStart || step.Child?.Name == W.bookmarkEnd)
                markers.Add(step);
        }, kept);
        var starts = BookmarkIds.PairedStarts(story);
        var byId = markers.Where(m => m.Child!.Name == W.bookmarkStart).ToLookup(m => (string?)m.Child!.Attribute(W.id), m => m.Child!);
        return markers.ToLookup(m => (string?)(m.Child!.Name == W.bookmarkStart ? m.Child
            : starts.GetValueOrDefault(m.Child) ?? byId[(string?)m.Child.Attribute(W.id)].FirstOrDefault())?.Attribute(W.name) ?? "");
    }

    /// <summary>What a view of <paramref name="story"/> reads as: its characters, a sign for each other thing it holds, and
    /// its paragraph marks.</summary>
    private static string ViewText(XElement story, bool reject)
    {
        var text = new StringBuilder();
        WalkViews(story, step =>
        {
            if (!(reject ? step.Inserted : step.Deleted) && step.Width > 0)
                text.Append(step.Child is null ? "\u00B6" : IsText(step.Child) ? step.Child.Value : "\uFFFC");
        });
        return text.ToString();
    }

    /// <summary>
    /// The best spot in <paramref name="root"/> for each of <paramref name="places"/> that has one: held as the marker is in
    /// its own document if possible, then the least nested.
    /// </summary>
    private static Dictionary<MarkerPlace, MarkerSpot> FindSpots(XElement root, HashSet<XElement> keptInAccept,
        HashSet<XElement> keptInReject, IEnumerable<MarkerPlace> places)
    {
        var wanted = places.ToLookup(place => (place.Accept, place.Reject));
        var spots = new Dictionary<MarkerPlace, (MarkerSpot Spot, int Cost, int Others)>();
        int others = 0;   // characters of other reviewers so far, which neither view shows: a range starts before them
        WalkViews(root, step =>
        {
            for (int offset = 0; offset < Math.Max(step.Width, 1); offset++)
            {
                int accept = step.Accept + (step.Deleted ? 0 : offset), reject = step.Reject + (step.Inserted ? 0 : offset);
                Consider(accept, reject, step, offset);
                Consider(accept, NotShown, step, offset);
                Consider(NotShown, reject, step, offset);
            }
            others += step.Deleted && step.Inserted ? step.Width : 0;
        }, keptInAccept, keptInReject);
        return spots.ToDictionary(found => found.Key, found => found.Value.Spot);

        void Consider(int accept, int reject, ViewStep step, int offset)
        {
            if (!wanted.Contains((accept, reject)) || !HoldsMarkers.Contains(step.Container.Name))
                return;
            // Whatever a view drops around the spot would take the marker with it. A marker both views show can still go
            // in a revision, which is divided there.
            var around = step.Container.AncestorsAndSelf()
                .SkipWhile(e => e.Name == W.r || accept != NotShown && reject != NotShown && IsRevision(e))
                .Where(e => e.Name != W.p).Select(TrackedAs).ToList();
            if (accept != NotShown && around.Any(e => e.Deleted) || reject != NotShown && around.Any(e => e.Inserted))
                return;
            var holders = Holders(step.Container);
            int cost = step.Container.Ancestors().Count();
            foreach (var place in wanted[(accept, reject)])
            {
                int total = cost + (holders == place.Holders ? 0 : 10_000);
                if (!spots.TryGetValue(place, out var best) || total < best.Cost ||
                    total == best.Cost && place.Last && others == best.Others)
                    spots[place] = (new MarkerSpot(step.Container, step.Child, offset), total, others);
            }
        }
    }

    /// <summary>What a marker in <paramref name="container"/> stands in, such as a paragraph in a cell, or a link or content
    /// control in it, innermost first. A run or a revision around it does not count.</summary>
    private static string Holders(XElement container) => string.Join('/', container.AncestorsAndSelf()
        .Where(e => e.Name != W.r && !IsRevision(e)).Select(e => e.Name.LocalName));

    /// <summary>The elements a bookmark's start or end can stand in. In a run, the run is split there.</summary>
    private static readonly HashSet<XName> HoldsMarkers = new()
    {
        W.p, W.r, W.ins, W.del, W.moveFrom, W.moveTo, W.hyperlink, W.sdtContent, W.smartTag, W.customXml, W.fldSimple,
        W.body, W.tc, W.footnote, W.endnote,
    };

    /// <summary>
    /// Read a story once in document order, counting what Accept All and Reject All each keep: a character, a paragraph
    /// mark, a field character, or other content such as a tab, a break, a picture or a note reference counts one. So does
    /// each end of a simple field. Properties and what a picture or an equation holds are passed over. A marker in
    /// <paramref name="inAccept"/> or <paramref name="inReject"/> counts one in that view as well.
    /// </summary>
    private static void WalkViews(XElement story, Action<ViewStep> visit, HashSet<XElement>? inAccept = null,
        HashSet<XElement>? inReject = null)
    {
        int accept = 0, reject = 0;
        Walk(story, false, false);

        void Walk(XElement container, bool deleted, bool inserted)
        {
            for (var node = container.FirstNode; node is not null; node = node.NextNode) // no enumerator per element
            {
                if (node is not XElement { Name: var name } child ||
                    name.LocalName.EndsWith("Pr", StringComparison.Ordinal) && name != W.sectPr)
                    continue;
                bool isParagraph = name == W.p, isField = name == W.fldSimple;
                int width = IsText(child) ? child.Value.Length : CountsAsOne.Contains(name) || name.Namespace == M.m || isField ? 1 : 0;
                Step(container, child, width, deleted, inserted);
                if (width > 0 && !isField || name == W.sectPr || !child.HasElements && !isParagraph && !isField)
                    continue;
                var own = TrackedAs(child); // of a paragraph, this tracks its mark, not what it holds
                Walk(child, deleted || own.Deleted && !isParagraph, inserted || own.Inserted && !isParagraph);
                if (name != W.r)
                    Step(child, null, isParagraph || isField ? 1 : 0, deleted || own.Deleted, inserted || own.Inserted);
            }
        }

        void Step(XElement container, XElement? child, int width, bool deleted, bool inserted)
        {
            visit(new ViewStep(container, child, accept, reject, width, deleted, inserted));
            if (!deleted) accept += child is not null && inAccept?.Contains(child) == true ? 1 : width;
            if (!inserted) reject += child is not null && inReject?.Contains(child) == true ? 1 : width;
        }
    }

    private static bool IsText(XElement element) => element.Name == W.t || element.Name == W.delText;

    private static readonly HashSet<XName> CountsAsOne = new()
    {
        W.tab, W.br, W.cr, W.sym, W.drawing, W.pict, W._object, W.footnoteReference, W.endnoteReference, W.noBreakHyphen,
        W.softHyphen, W.ptab, W.fldChar,
    };

    private static bool IsRevision(XElement element) =>
        element.Name == W.ins || element.Name == W.del || element.Name == W.moveFrom || element.Name == W.moveTo;

    /// <summary>Marks a revision that is no change between the two documents, so both views read it alike. A pending change
    /// both documents carry is read <paramref name="Accepted"/>, as each document is. Another reviewer's change is read
    /// rejected.</summary>
    private sealed record SameInBothViews(bool Accepted);

    /// <summary>Which views drop <paramref name="element"/>, a revision or a paragraph, row or cell whose own mark is tracked:
    /// Accept All when it is deleted, Reject All when it is inserted.</summary>
    private static (bool Deleted, bool Inserted) TrackedAs(XElement element)
    {
        var name = element.Name;
        var marks = IsRevision(element) ? new[] { element } : (name == W.p ? element.Element(W.pPr)?.Element(W.rPr)
            : name == W.tr ? element.Element(W.trPr) : name == W.tc ? element.Element(W.tcPr) : null)?.Elements() ?? Enumerable.Empty<XElement>();
        bool deleted = false, inserted = false;
        foreach (var mark in marks)
        {
            bool isDeletion = mark.Name == W.del || mark.Name == W.moveFrom || mark.Name == W.cellDel;
            if (!isDeletion && mark.Name != W.ins && mark.Name != W.moveTo && mark.Name != W.cellIns)
                continue;
            var same = mark.Annotation<SameInBothViews>();
            deleted |= same is null ? isDeletion : same.Accepted == isDeletion;
            inserted |= same is null ? !isDeletion : same.Accepted == isDeletion;
        }
        return (deleted, inserted);
    }
}
