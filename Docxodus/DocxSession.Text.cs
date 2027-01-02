// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using Docxodus.Internal;
using Docxodus.Verification;
using DocumentFormat.OpenXml.Packaging;
using GridCell = Docxodus.Internal.TableGridCell;

namespace Docxodus;

public sealed partial class DocxSession
{
    /// <summary>
    /// Surgical text replacement within a single paragraph/heading/list-item: finds every
    /// literal occurrence of <paramref name="find"/> in the anchor's flat text and replaces
    /// it with <paramref name="replace"/>, preserving the surrounding run formatting that
    /// the match didn't touch. Returns one <see cref="EditResult"/> per attempted match.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A <paramref name="find"/> that matches nothing fails with a single
    /// <see cref="EditErrorCode.TextNotFound"/> result naming the anchor and the needle —
    /// never an empty list a caller could mistake for success. The exceptions are the two
    /// explicit no-op spellings: <see cref="ReplaceOptions.ExpectedMatchCount"/> = 0
    /// (assert absence) and <see cref="ReplaceOptions.MaxReplacements"/> = 0 (found but
    /// deliberately unconsumed), which return an empty list.
    /// </para>
    /// <para>
    /// The replacement text is plain-text and inherits the formatting of the FIRST run the
    /// match spanned — middle/trailing runs keep their <c>w:rPr</c> but lose the slice of
    /// text the match consumed (so a bold run that contributed three chars to the match now
    /// has those three chars gone, but stays bold for everything else it held).
    /// </para>
    /// <para>
    /// Matches are applied in reverse document order so multiple matches in the same
    /// paragraph don't invalidate each other's offsets. The whole call records a single undo
    /// snapshot — <see cref="Undo"/> rolls back every replacement together.
    /// </para>
    /// <para>
    /// In <see cref="TrackedChangeMode.RenderInline"/>, the untouched prefix/suffix runs stay
    /// ordinary text, the selected slices are copied (with their original run properties) to
    /// <c>w:del/w:r/w:delText</c>, and one first-run-formatted replacement is emitted as
    /// <c>w:ins/w:r/w:t</c>. Inline containers and zero-width semantic markers remain in place.
    /// </para>
    /// </remarks>
    public IReadOnlyList<EditResult> ReplaceTextRange(
        string anchorId,
        string find,
        string replace,
        ReplaceOptions? options = null)
    {
        lock (_mutationGate)
            return ReplaceTextRangeCore(anchorId, find, replace, options);
    }

    private IReadOnlyList<EditResult> ReplaceTextRangeCore(
        string anchorId,
        string find,
        string replace,
        ReplaceOptions? options)
    {
        if (MutationRefusal() is { } refusal)
            return new[] { EditResult.Fail(refusal) };
        if (string.IsNullOrEmpty(find))
            return new[] { EditResult.Fail(EditErrorCode.MalformedMarkdown, "find must be non-empty", anchorId) };
        if ((XmlText.ValidatePayload(find, anchorId) ?? XmlText.ValidatePayload(replace, anchorId)) is { } textError)
            return new[] { EditResult.Fail(textError) };

        var opts = options ?? new ReplaceOptions();
        var guards = opts.Preconditions;
        if (guards is not null && guards.AnchorId is null)
            guards = guards with { AnchorId = anchorId };
        if (opts.ExpectedMatchCount is { } expectedCount)
            guards = (guards ?? new MutationPreconditions { AnchorId = anchorId }) with
            {
                ExpectedMatchCount = expectedCount,
            };
        if (EvaluatePreconditions(guards) is { } initialPreconditionError)
            return new[] { new EditResult { Success = false, Error = initialPreconditionError } };

        var target = FindAnchor(anchorId);
        if (target is null)
            return new[] { EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId) };
        if (target.Anchor.Kind is not ("p" or "h" or "li"))
            return new[] { EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"ReplaceTextRange requires a paragraph/heading/list-item anchor; got kind={target.Anchor.Kind}", anchorId) };

        var regexOpts = opts.IgnoreCase
            ? System.Text.RegularExpressions.RegexOptions.IgnoreCase
            : System.Text.RegularExpressions.RegexOptions.None;
        var pattern = System.Text.RegularExpressions.Regex.Escape(find);
        replace = MaybeApplySmartQuotes(replace);

        var element = target.Resolve(_doc!);
        if (element is null)
            return new[] { EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId) };
        var matches = System.Text.RegularExpressions.Regex.Matches(
                Internal.RunTextMap.Build(element).FlatText, pattern, regexOpts)
            .Select(m => new CharSpan(m.Index, m.Length)).ToList();
        if (EvaluatePreconditions(guards, matches.Count) is { } countPreconditionError)
            return new[] { new EditResult { Success = false, Error = countPreconditionError } };
        if (matches.Count == 0)
        {
            // ExpectedMatchCount = 0 already asserted absence above, so an empty result is
            // the caller's asserted outcome; any other zero-match call is a targeting
            // failure the caller must be able to distinguish from success (issue #490).
            if (guards?.ExpectedMatchCount == 0) return Array.Empty<EditResult>();
            return new[] { EditResult.Fail(EditErrorCode.TextNotFound,
                $"text not found in anchor's visible text: \"{find}\"", anchorId) };
        }

        if (opts.MaxReplacements is int cap) matches = matches.Take(cap).ToList();
        if (matches.Count == 0) return Array.Empty<EditResult>();

        var result = ReplaceTextSpans(target, matches, replace, null);
        return result.Success
            ? Enumerable.Repeat(result, matches.Count).ToArray()
            : new[] { result };
    }

    /// <summary>
    /// Convenience: replace a single <see cref="TextMatch"/> (typically from <see cref="Grep"/>)
    /// in place with <paramref name="replace"/>. Same fragment-formatting semantics as
    /// <see cref="ReplaceTextRange"/>.
    /// </summary>
    public EditResult ReplaceMatch(TextMatch match, string replace)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (match is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, "match is null");
        return ReplaceTextAtSpan(match.EnclosingAnchor.Anchor.Id, match.Span.Start, match.Span.Length, replace);
    }

    /// <summary>
    /// Replace a paragraph-local text span and apply <paramref name="format"/> to exactly the
    /// replacement text as one atomic edit and undo/version unit. Uses the same text,
    /// insertion and tracked-format semantics as ReplaceTextAtSpan followed by ApplyFormat.
    /// An empty replacement deletes the span without formatting adjacent text.
    /// </summary>
    /// <remarks>
    /// Intended for interactive typing: returns an ordinary EditResult, with no package hash or
    /// batch receipt. Use ExecuteBatch when those receipts or arbitrary compositions are needed.
    /// </remarks>
    public EditResult ReplaceTextAtSpanWithFormat(
        string anchorId, int spanStart, int spanLength, string replace, FormatOp format) =>
        ReplaceTextAtSpanWithFormat(anchorId, spanStart, spanLength, replace, format, null);

    /// <summary>
    /// <see cref="ReplaceTextAtSpanWithFormat(string, int, int, string, FormatOp)"/> with the side
    /// of content that takes no room in the offsets a zero-length insertion goes on; see
    /// <see cref="ReplaceTextAtSpan(string, int, int, string, DeletedTextSide)"/>.
    /// </summary>
    public EditResult ReplaceTextAtSpanWithFormat(
        string anchorId, int spanStart, int spanLength, string replace, FormatOp format, DeletedTextSide? deletedTextSide)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (format is null) return EditResult.Fail(EditErrorCode.MalformedMarkdown, "null format op", anchorId);
        if (XmlText.ValidatePayload(replace, anchorId) is { } textError) return EditResult.Fail(textError);

        return ReplaceTextAtSpan(anchorId, spanStart, spanLength, replace, deletedTextSide, format);
    }

    /// <summary>
    /// Replace the bracketed portion of a <see cref="TextMatch"/> with <paramref name="newInner"/>,
    /// preserving any prefix or suffix outside the brackets. Designed for
    /// <see cref="FindPlaceholders"/> matches like <c>$[___]</c> where the regex
    /// <c>\$?\[…\]</c> captures the leading <c>$</c>: <c>ReplaceInner(match, "0.20")</c>
    /// yields <c>$0.20</c> (not <c>0.20</c>). For matches without any prefix/suffix,
    /// this is equivalent to <see cref="ReplaceMatch"/> with the new inner value.
    /// Returns <see cref="EditErrorCode.MalformedMarkdown"/> if the match text does
    /// not contain balanced brackets.
    /// </summary>
    public EditResult ReplaceInner(TextMatch match, string newInner)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (match is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, "match is null");

        int lb = match.Text.IndexOf('[');
        int rb = match.Text.LastIndexOf(']');
        if (lb < 0 || rb <= lb)
            return EditResult.Fail(EditErrorCode.MalformedMarkdown,
                $"match text has no balanced brackets: '{match.Text}'");

        var prefix = match.Text[..lb];
        var suffix = match.Text[(rb + 1)..];
        return ReplaceMatch(match, prefix + newInner + suffix);
    }

    /// <summary>
    /// Surgical replacement of an exact character range within one block's flat text.
    /// The natural pair to <see cref="Grep"/>: pass the <see cref="TextMatch.EnclosingAnchor"/>'s
    /// id plus the <see cref="TextMatch.Span"/> coordinates to replace one specific match
    /// even when several identical needles share the same paragraph (the template-filling
    /// case where five <c>[___]</c> placeholders each get a different value).
    /// </summary>
    public EditResult ReplaceTextAtSpan(string anchorId, int spanStart, int spanLength, string replace) =>
        ReplaceTextAtSpan(anchorId, spanStart, spanLength, replace, null);

    /// <summary>
    /// <see cref="ReplaceTextAtSpan(string, int, int, string)"/> for a zero-length span next to content
    /// that takes no room in the offsets: tracked deleted text (issue #1290), a picture or a field that
    /// counts no text (issue #1898), a note citation alone at the offset (issue #1940).
    /// <paramref name="deletedTextSide"/> puts the insertion immediately
    /// before or after all such content at the offset, a field whole, so it lands on the side an
    /// editor's caret was on. Range markers between that content and the live text beside it stay
    /// with the live text. With none of it at the offset, or a non-empty span, the side has no effect.
    /// </summary>
    public EditResult ReplaceTextAtSpan(
        string anchorId, int spanStart, int spanLength, string replace, DeletedTextSide deletedTextSide) =>
        ReplaceTextAtSpan(anchorId, spanStart, spanLength, replace, (DeletedTextSide?)deletedTextSide);

    private EditResult ReplaceTextAtSpan(
        string anchorId, int spanStart, int spanLength, string replace, DeletedTextSide? deletedTextSide,
        FormatOp? format = null)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (XmlText.ValidatePayload(replace, anchorId) is { } textError) return EditResult.Fail(textError);
        var target = FindAnchor(anchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        if (target.Anchor.Kind is not ("p" or "h" or "li"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"ReplaceTextAtSpan requires a paragraph/heading/list-item anchor; got kind={target.Anchor.Kind}", anchorId);

        return ReplaceTextSpans(target, new[] { new CharSpan(spanStart, spanLength) },
            MaybeApplySmartQuotes(replace), deletedTextSide, format);
    }

    private EditResult ReplaceTextSpans(
        AnchorTarget target, IReadOnlyList<CharSpan> spans, string replace,
        DeletedTextSide? deletedTextSide, FormatOp? format = null)
    {
        var targets = TextboxTextRepresentations(target);
        if (targets is null)
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                "textbox alternatives have different text or structure; reconcile them before editing", target.Anchor.Id);
        var revisionDate = RevisionDateNow();
        if (targets.Count == 1 && format is null)
            return ReplaceTextSpansCore(target, spans, replace, deletedTextSide, revisionDate, out _);

        // Every physical branch keeps its own runs and revision ids. Roll back all branches
        // if any existing text/format boundary check refuses, and publish only one patch.
        using var transaction = BeginTransaction(fullPackage: false);
        _patchSuppression++;
        try
        {
            foreach (var alias in targets)
            {
                var result = ReplaceTextSpansCore(alias, spans, replace, deletedTextSide, revisionDate, out var placedAt);
                if (!result.Success) return result;
                if (format is not null && replace.Length > 0)
                {
                    // The text may have gone outside a field's code, away from the span (issue #1875).
                    result = ApplyFormat(alias.Anchor.Id, new CharSpan(placedAt ?? spans[0].Start, replace.Length), format);
                    if (!result.Success) return result;
                }
            }
        }
        finally { _patchSuppression--; }
        var success = new EditResult
        {
            Success = true,
            Modified = targets.Select(t => t.Anchor).ToArray(),
            Patch = PatchFor(targets[0]),
        };
        transaction.Commit();
        return success;
    }

    private IReadOnlyList<AnchorTarget>? TextboxTextRepresentations(AnchorTarget target)
    {
        var element = target.Resolve(_doc!);
        var textbox = element?.Ancestors(W.txbxContent).FirstOrDefault();
        var alternate = textbox?.Ancestors(MC.AlternateContent).FirstOrDefault();
        if (alternate is null) return new[] { target };
        if (alternate.Ancestors(MC.AlternateContent).Any() || alternate.Descendants(MC.AlternateContent).Any())
            return null; // A nested alternative has no unambiguous ordinal correspondence across every branch.

        // Match only textboxes directly owned by this AlternateContent. Nested alternatives
        // have their own correspondence; flattening them would pair unrelated shapes.
        XElement[] Boxes(XElement branch) => branch.Descendants(W.txbxContent)
            .Where(b => ReferenceEquals(b.Ancestors(MC.AlternateContent).FirstOrDefault(), alternate)).ToArray();
        XElement[] Paragraphs(XElement box) => box.Descendants(W.p)
            .Where(p => ReferenceEquals(p.Ancestors(W.txbxContent).FirstOrDefault(), box)).ToArray();
        var branch = textbox!.Ancestors().First(e => ReferenceEquals(e.Parent, alternate));
        var boxes = Boxes(branch);
        var boxIndex = Array.IndexOf(boxes, textbox);
        var paragraphs = Paragraphs(textbox);
        var paragraphIndex = Array.IndexOf(paragraphs, element);
        if (boxIndex < 0 || paragraphIndex < 0) return null;

        var index = AnchorIndex().Values.Distinct().ToDictionary(t => (t.PartUri, t.Unid));
        var aliases = new List<(AnchorTarget Target, bool Selected)>();
        foreach (var other in alternate.Elements())
        {
            var otherBoxes = Boxes(other);
            if (otherBoxes.Length != boxes.Length) return null;
            var otherParagraphs = Paragraphs(otherBoxes[boxIndex]);
            if (!paragraphs.Select(p => Internal.RunTextMap.Build(p).FlatText)
                .SequenceEqual(otherParagraphs.Select(p => Internal.RunTextMap.Build(p).FlatText))) return null;
            // Paragraphs in a table or block wrapper cannot be paired with ordinary siblings.
            if (!paragraphs.Select(p => string.Join("/", p.Ancestors().TakeWhile(a => a != textbox).Select(a => a.Name)))
                .SequenceEqual(otherParagraphs.Select(p => string.Join("/", p.Ancestors().TakeWhile(a => a != otherBoxes[boxIndex]).Select(a => a.Name)))))
                return null;
            var paragraph = otherParagraphs[paragraphIndex];
            if (!index.TryGetValue((target.PartUri, (string?)paragraph.Attribute(PtOpenXml.Unid) ?? ""), out var alias))
                return null;
            aliases.Add((alias, WmlToMarkdownConverter.IsSelectedMarkup(paragraph)));
        }
        return aliases.OrderByDescending(a => a.Selected).Select(a => a.Target).ToArray();
    }

    /// <param name="placedAt">Where the replacement text went when it is not the span's start: outside a field's code,
    /// for a span that starts in the code (issue #1875).</param>
    private EditResult ReplaceTextSpansCore(
        AnchorTarget target, IReadOnlyList<CharSpan> spans, string replace, DeletedTextSide? deletedTextSide, string revisionDate,
        out int? placedAt)
    {
        placedAt = null;
        var anchorId = target.Anchor.Id;
        var element = target.Resolve(_doc!);
        if (element is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, "element null", anchorId);

        var map = Internal.RunTextMap.Build(element);
        var parts = new List<(int Start, int Length, string Text, (int Start, int Length)? Span)>(spans.Count);
        foreach (var span in spans.OrderByDescending(s => s.Start))
        {
            var spanStart = span.Start;
            var spanLength = span.Length;
            if (spanStart < 0 || spanLength < 0 || spanStart > map.FlatText.Length
                || spanLength > map.FlatText.Length - spanStart)
                return EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                    $"span {spanStart}+{spanLength} out of [0, {map.FlatText.Length}]", anchorId);
            if (!XmlText.IsCharacterBoundary(map.FlatText, spanStart)
                || !XmlText.IsCharacterBoundary(map.FlatText, spanStart + spanLength))
                return EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                    "span boundaries must not split a UTF-16 surrogate pair", anchorId);

            if (spanLength == 0)
                return InsertTextAtBoundary(target, element, map, spanStart, replace, deletedTextSide);
            var spanParts = PartsOfSpan(element, spanStart, spanLength, replace);
            parts.AddRange(spanParts.Select(p => (p.Start, p.Length, p.Text,
                p.Text.Length > 0 && (p.Start, p.Length) != (spanStart, spanLength) ? ((int, int)?)(spanStart, spanLength) : null)));
        }

        var runsByUnid = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var run in InlineRuns(element))
            if ((string?)run.Attribute(PtOpenXml.Unid) is { } unid) runsByUnid[unid] = run;
        // The text of a span split around addresses it leaves goes where the whole span's would (OutsideFieldCode), not
        // where its first part's would: before a link whose address the span starts at, or before a field from whose code
        // it reaches past the address of a link in the field's result. That field is named by its begin character's
        // position among the paragraph's field characters and found again as the part is applied: a part applied before it
        // can rebuild the run holding that character, as where a generated document writes two links in one run, but never
        // moves it. The span's first run lends the text its formatting, as for a span not split, which a rebuilt run's copy
        // has too.
        var fieldMarks = element.Descendants(W.fldChar).ToList();
        var matches = new List<(TextMatch Match, string Text, (int Mark, bool After, XElement Format)? Placed)>(parts.Count);
        foreach (var (partStart, partLength, text, whole) in parts.OrderByDescending(p => p.Start))
        {
            if (Synthetic(partStart, partLength) is not { } synthetic)
                return EditResult.Fail(EditErrorCode.OffsetOutOfRange, "span resolved to no runs", anchorId);
            if (text.Length > 0 && ReplacementLandsInMove(element, synthetic))
                return MoveDestinationRefusal(anchorId);
            var placed = whole is { } span && Synthetic(span.Start, span.Length) is { } all
                && OutsideFieldCode(element, runsByUnid, all) is { } outside
                ? (fieldMarks.IndexOf(outside.Mark), outside.After, runsByUnid[all.Fragments[0].Unid])
                : ((int, bool, XElement)?)null;
            matches.Add((synthetic, text, placed));
        }

        // A match for [start, start+length): the replacement helpers read only its fragments' Unid and SpanInElement.
        TextMatch? Synthetic(int start, int length)
        {
            var pieces = Internal.RunTextMap.ResolveRange(map, start, length);
            if (pieces.Count == 0) return null;
            return new TextMatch
            {
                Text = map.FlatText.Substring(start, length),
                EnclosingAnchor = target,
                Span = new CharSpan(start, length),
                Fragments = pieces.Select(p => new RunFragment
                {
                    Unid = (string?)p.Segment.Run.Attribute(PtOpenXml.Unid) ?? string.Empty,
                    Text = string.Empty,
                    SpanInElement = new CharSpan(p.OffsetInRun, p.Length),
                    Formatting = new RunFormatting(),
                }).ToList(),
                ContextBefore = string.Empty,
                ContextAfter = string.Empty,
            };
        }

        // An edit that takes all of a field's text takes the whole field, code and field characters too; left empty, the
        // field would show its result again at the next update (issue #1886). Fields are named by position among the
        // paragraph's field characters, which the edit does not change.
        var wholeFields = spans.Where(s => s.Length > 0)
            .SelectMany(s => WholeFieldsIn(element, s.Start, s.Length, replace.Length > 0)).Distinct().ToList();
        bool tracked = _trackedChanges == TrackedChangeMode.RenderInline;

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            foreach (var (match, text, at) in matches)
            {
                (XElement Mark, bool After, XElement Format)? placed = at is { } p
                    ? (element.Descendants(W.fldChar).ElementAt(p.Mark), p.After, p.Format)
                    : null;
                var moved = _trackedChanges == TrackedChangeMode.RenderInline
                    ? ApplyFragmentReplacementTracked(
                        element,
                        match,
                        text,
                        _revisionAuthor ?? "docxodus",
                        revisionDate,
                        placed)
                    : ApplyFragmentReplacement(element, match, text, placed);
                if (moved is not null)
                    placedAt = Internal.RunTextMap.Build(element).Segments.First(s => ReferenceEquals(s.Run, moved)).StartOffsetInBlock;
            }
            if (wholeFields.Count > 0)
                RemoveWholeFields(element, wholeFields, tracked ? new RevisionStamp(_revisionAuthor ?? "docxodus", revisionDate) : null);
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Modified = new[] { target.Anchor },
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>
    /// The zero-length form of <see cref="ReplaceTextAtSpan"/>: insert <paramref name="replace"/>
    /// as a new run, splitting an ordinary text run when the caret is inside it. The
    /// difference matters next to a complex field: a browser editor that types after
    /// <c>Page {PAGE} of {NUMPAGES}</c> must not put its keystrokes inside the NUMPAGES result run,
    /// where Word's next field update would discard them. The new run copies the formatting of
    /// the run it follows (or precedes, at offset 0), minus any revision marker, and lands
    /// OUTSIDE any field whose chrome surrounds the boundary — after the field's <c>end</c> run,
    /// or before its <c>begin</c> — except at a boundary inside a HYPERLINK field's shown text,
    /// where it goes into that text (<see cref="PointInLinkText"/>). Interior insertion accepts runs of text and tabs,
    /// outside fields, directly in the paragraph or inside a tracked insertion the text is not to
    /// join (which is then cut around it), and must not split a UTF-16 surrogate pair. Inside a
    /// move destination it is refused.
    /// </summary>
    private EditResult InsertTextAtBoundary(
        AnchorTarget target, XElement element, Internal.RunTextMap.Map map, int offset, string replace,
        DeletedTextSide? deletedTextSide)
    {
        var anchorId = target.Anchor.Id;
        if (replace.Length == 0)
            return new EditResult { Success = true, Modified = new[] { target.Anchor } };

        // The run whose text ends exactly at `offset` (insert after it), else the run whose text
        // starts there (insert before it). Empty paragraphs and offset 0 with no run resolve to the
        // paragraph itself.
        XElement? after = null;
        XElement? before = null;
        bool splitRun = false;
        int splitAt = 0;
        bool tracked = _trackedChanges == TrackedChangeMode.RenderInline;
        var author = _revisionAuthor ?? "docxodus";
        // Untracked text is nobody's change, so it joins no tracked insertion (issue #1319);
        // tracked text joins only the session author's own: Word never nests one author's
        // insertion in another's (issue #1318).
        Func<XElement, bool> mayJoin = tracked ? envelope => IsOwnInsertion(envelope, author) : _ => false;
        // A generated document can write a picture, or a field that counts no text, between two texts of one run:
        // `<w:t>Lead </w:t><w:drawing/><w:t> tail</w:t>`. With a side asked for, a boundary there is no ordinary
        // character boundary to split at, so the run is cut before that content, and the boundary is between runs, where
        // the side places the text (issue #1898). A field's character there is cut before with no side too, as where a
        // merged link's address and display text share a run: between runs, the fields' edges and a link's shown text
        // place the text (review of issue #1899). The cut belongs to the insertion's undo step, as the cuts below do.
        DocumentSnapshot? preOp = null;
        EditResult Refused(EditResult refusal)
        {
            if (preOp is not null) RestoreSnapshot(preOp);
            return refusal;
        }
        if (map.Segments.FirstOrDefault(s => s.StartOffsetInBlock < offset && offset < s.EndOffsetInBlock) is { Run: { } straddled } within
            && ContentTakingNoRoomAt(straddled, offset - within.StartOffsetInBlock) is { } cutBefore
            // A field's character can come after a mark that takes no room either, as a page-break mark Word leaves.
            && (deletedTextSide is not null || cutBefore.ElementsAfterSelf().Prepend(cutBefore)
                .TakeWhile(c => TakesNoRoomInARun(c) && !IsPicture(c)).Any(c => c.Name == W.fldChar)))
        {
            preOp = TakeSnapshot();
            CutRunBefore(cutBefore);
            map = Internal.RunTextMap.Build(element);
        }
        foreach (var seg in map.Segments)
        {
            if (seg.Length == 0) continue;
            if (seg.EndOffsetInBlock == offset) { after = seg.Run; break; }
            if (seg.StartOffsetInBlock == offset) { before = seg.Run; break; }
            if (seg.StartOffsetInBlock < offset && offset < seg.EndOffsetInBlock)
            {
                if (InsideMoveDestination(seg.Run, element)) return MoveDestinationRefusal(anchorId);
                if (!CanSplitTextRun(seg.Run)
                    || !(ReferenceEquals(seg.Run.Parent, element)
                        || NeedsToLeaveInsertion(element, seg.Run, mayJoin) == true
                        || (tracked && OwnPendingInsertion(seg.Run, author) is not null))
                    || IsInsideComplexField(seg.Run)
                    || !XmlText.IsCharacterBoundary(map.FlatText, offset))
                    return EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                        "interior insertion requires an ordinary character boundary in a run of text and tabs only, outside fields and inline containers", anchorId);
                after = seg.Run;
                splitRun = true;
                splitAt = offset - seg.StartOffsetInBlock;
                break;
            }
        }
        if (after is null && before is null && offset != 0 && map.FlatText.Length != 0)
            return EditResult.Fail(EditErrorCode.OffsetOutOfRange, "span resolved to no runs", anchorId);
        // A boundary inside a link field's shown text, as right after a merged link's hidden address or between two runs
        // of its display text, is no edge of the field: the text goes into the display text there, not past the field's
        // end (issue #1899). `inLink` is the point, as the run child the text goes after; formatting comes from the run
        // before the boundary unless that run is the field's code, as the address is. Only an edge is stepped out of.
        LinkTextPoint? inLink = null;
        var rPrSource = (after ?? before)?.Element(W.rPr);
        if (after is not null && !splitRun
            && map.Segments.FirstOrDefault(seg => seg.Length > 0 && seg.StartOffsetInBlock == offset).Run is { } next
            && PointInLinkText(element, after, next, deletedTextSide) is { } point)
        {
            inLink = point;
            if (point.AfterInCode) rPrSource = next.Element(W.rPr);
        }
        XElement? rPr = null;
        if (rPrSource is not null)
        {
            rPr = new XElement(rPrSource);
            rPr.Elements(W.rPrChange).Remove();
            if (!rPr.HasElements) rPr = null;
        }

        // Step out of an inline container whose EDGE the boundary sits on: `after` the last run
        // of another author's w:ins (or a w:moveTo, hyperlink or smart tag) means after the
        // container, not inside it — text typed at the end of B's tracked insertion with tracking
        // off must not become part of B's change, and Word does not grow a link from text typed
        // at its end. A boundary strictly inside a hyperlink or smart tag stays inside it; one
        // strictly inside an insertion is handled below, and one inside a move refused. Then step out of
        // a complex field: `after` inside a field means "after the field's end run"; `before`
        // inside one means "before its begin run". Containers first, so a field whose result
        // wraps its runs in a hyperlink (every TOC entry does) is still stepped out of.
        var afterBeforeFieldStep = after;
        var beforeBeforeFieldStep = before;
        // A run can hold a field character beside text, as generated documents write `<w:t>Page </w:t><w:fldChar
        // w:fldCharType="begin"/>` or `<w:fldChar w:fldCharType="end"/><w:t> of</w:t>`. A boundary at that text's edge
        // is then inside the run and outside the field, and stepped out of the field whole, the run would carry the text
        // to the field's far side (issue #1886). A picture can share a run with text too, as python-docx writes one; with
        // a side asked for, its run is cut the same way, so the side can put the text beside the picture (issue #1898).
        // `cutAt` is the run's first child past the boundary; the run is cut there once nothing can refuse the insertion.
        XElement? cutAt = null;
        if (inLink is { Child: var child })
        {
            // Cut where the point is inside a run, as between a field character and the display text sharing its run;
            // past a run's last child the text goes after the run, or after removed text the run ends.
            // A simple field the point ends is stepped out of, as at its end elsewhere: its result is no editable text.
            if (child.ElementsAfterSelf().FirstOrDefault() is { } rest) (after, before, cutAt) = (null, child.Parent!, rest);
            else (after, before) = (StepOutOfFieldsAtEnd(OutOfRemovedText(child.Parent!), element), null);
            // Accepting a move deletes all its source range holds, so text the side puts past content there goes past the
            // range's end, as beside such content outside a link, and the side is refused where the range goes on.
            if (deletedTextSide == DeletedTextSide.After)
            {
                var placed = after ?? before!;
                if (OutsideMoveSourceRange(placed, forward: true) is not { } end || (after is null && !ReferenceEquals(end, placed)))
                    return Refused(EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                        "the requested side of a move source is outside this paragraph; resolve the move first", anchorId));
                if (after is not null) after = end;
            }
            // Past a range's end or the last point, the text would still be in removed text that goes on there, as text the
            // move or deletion takes; the side is refused, as where a move's range goes on.
            if ((after ?? before)!.Ancestors().TakeWhile(a => !ReferenceEquals(a, element)).Any(IsRemovedText))
                return Refused(EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                    "the requested side is inside a tracked deletion or move source; resolve it first", anchorId));
            (afterBeforeFieldStep, beforeBeforeFieldStep) = (after, before);
        }
        // A run being split straddles the boundary, so it is no container's edge.
        else if (after is not null && !splitRun)
        {
            var pastText = after.Name == W.r ? after.Elements().LastOrDefault(ShowsText)?.ElementsAfterSelf().FirstOrDefault() : null;
            if (pastText is not null && OutsideEveryField(pastText)
                && ((pastText.ElementsAfterSelf().Prepend(pastText).FirstOrDefault(e => e.Name == W.fldChar) is { } opens
                    && (string?)opens.Attribute(W.fldCharType) == "begin")
                    || (deletedTextSide is not null && pastText.ElementsAfterSelf().Prepend(pastText).TakeWhile(TakesNoRoomInARun).Any(IsPicture))))
                cutAt = pastText;
            else
            {
                after = StepOutOfContainersAtEnd(after, element);
                if (FieldEndAfter(after) is { } closes)
                {
                    after = closes.Parent!;
                    if (closes.ElementsAfterSelf().FirstOrDefault() is { } pastEnd && OutsideEveryField(pastEnd))
                        cutAt = pastEnd;
                }
            }
        }
        if (before is not null && inLink is null)
        {
            var text = before.Name == W.r ? before.Elements().FirstOrDefault(ShowsText) : null;
            if (text is not null && OutsideEveryField(text)
                && (text.ElementsBeforeSelf(W.fldChar).Any()
                    || (deletedTextSide is not null && text.ElementsBeforeSelf().Reverse().TakeWhile(TakesNoRoomInARun).Any(IsPicture))))
                cutAt = text;
            else
            {
                before = StepOutOfContainersAtStart(before, element);
                if (FieldBeginBefore(before) is { } opens)
                {
                    before = opens.Parent!;
                    if (opens.ElementsBeforeSelf().Any(e => e.Name != W.rPr))
                        cutAt = opens;
                }
            }
        }
        // A move destination is atomic, as in SplitParagraph: text cannot go strictly inside one
        // (the resolvers disagree on text there; see docs/ooxml_corner_cases.md). At its edge the
        // text goes past the move's range marker too, so it is outside the moved range.
        if ((after ?? before) is { } edge && InsideMoveDestination(edge, element)) return Refused(MoveDestinationRefusal(anchorId));
        // A tracked insertion does not make a field's cached result an editable text container.
        // At the field's edges the container step above has already moved the anchor outside it.
        if ((after ?? before)?.Ancestors(W.fldSimple).Any() == true)
            return Refused(EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                "text cannot be inserted inside a simple field's result; type before or after the field", anchorId));
        if (after is not null && after.Name == W.moveTo) after = PastMoveRangeMarker(after, forward: true);
        if (before is not null && before.Name == W.moveTo) before = PastMoveRangeMarker(before, forward: false);

        // The cut belongs to the insertion's undo step: the snapshot is taken before it. It comes before the side is
        // looked for, so what takes no room past the cut is beside the boundary.
        if (cutAt is not null)
        {
            preOp ??= TakeSnapshot();
            var tail = CutRunBefore(cutAt);
            if (before is not null) before = beforeBeforeFieldStep = tail;
        }

        // A boundary inside a run being split has nothing that takes no room beside it, and in a link's text the side
        // has picked the point already.
        if (!splitRun && inLink is null && deletedTextSide is { } side)
        {
            // Past the boundary, what takes no room can end in a run with the text after it, as `<w:fldChar
            // w:fldCharType="end"/><w:t> tail</w:t>` or a picture before its run's text. That run is cut before the text, so
            // what takes no room is passed whole.
            if (side == DeletedTextSide.After && after is not null && TextSharingARunPastContentTakingNoRoom(after) is { } shared)
            {
                preOp ??= TakeSnapshot();
                CutRunBefore(shared);
            }
            if (BesideContentTakingNoRoom(element, after, before, side) is not { } beside)
                return Refused(EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                    "the requested side of a move source is outside this paragraph; resolve the move first", anchorId));
            if (!ReferenceEquals(beside.After, after) || !ReferenceEquals(beside.Before, before))
            {
                // A run reached this way was not stepped to out of a field, so it may be extended. At a link's edge the
                // text still goes outside the link, as it does at the edge of the link's text.
                (afterBeforeFieldStep, beforeBeforeFieldStep) = beside;
                after = beside.After is { } last ? StepOutOfContainersAtEnd(last, element) : null;
                before = beside.Before is { } first ? StepOutOfContainersAtStart(first, element) : null;
            }
        }

        // Tracked text typed inside the session author's own pending insertion extends it.
        if (tracked && (after ?? before) is { } own && OwnPendingInsertion(own, author) is not null
            && NeedsToLeaveInsertion(element, own, mayJoin) == false)
            return ExtendOwnInsertion(target, splitRun ? after! : null, splitAt, after, before, rPr, replace, preOp);

        // Coalesce into the adjacent run rather than fragmenting the paragraph. Appending "foo"
        // after a run should extend that run's text, not drop a sibling run beside it: a separate
        // run whose text has a leading or trailing space forces the converter to emit that space
        // as &#160; (a run boundary is where HTML would otherwise collapse it), so a plain typed
        // space came back as a non-breaking one. Merge only into a run we did NOT step out of a
        // field to reach (its identity is unchanged by the step above), that is a direct child of
        // the paragraph holding only text, and only with tracked changes off — a tracked insertion
        // needs its own w:ins run. The rPr already came from this same run, so formatting matches.
        if (!splitRun && _trackedChanges != TrackedChangeMode.RenderInline)
        {
            XElement? mergeInto = null;
            bool appendAtEnd = false;
            if (after is not null && ReferenceEquals(after, afterBeforeFieldStep)
                && ReferenceEquals(after.Parent, element) && IsPlainTextRun(after))
            {
                mergeInto = after;
                appendAtEnd = true;
            }
            else if (before is not null && ReferenceEquals(before, beforeBeforeFieldStep)
                && ReferenceEquals(before.Parent, element) && IsPlainTextRun(before))
            {
                mergeInto = before;
                appendAtEnd = false;
            }

            if (mergeInto is not null)
            {
                _history.RecordPreOp(preOp ?? TakeSnapshot());
                try
                {
                    var text = appendAtEnd
                        ? mergeInto.Elements(W.t).Last()
                        : mergeInto.Elements(W.t).First();
                    SetText(text, appendAtEnd ? text.Value + replace : replace + text.Value);
                    InvalidateProjectionCache();
                    return new EditResult
                    {
                        Success = true,
                        Modified = new[] { target.Anchor },
                        Patch = PatchFor(target),
                    };
                }
                catch (Exception ex)
                {
                    return FailInternal(ex, anchorId);
                }
            }
        }

        _history.RecordPreOp(preOp ?? TakeSnapshot());
        try
        {
            if (splitRun) SplitRunsAtOffset(element, offset, NextRevisionId);
            // A boundary still inside a tracked insertion the text must not join, after the step
            // out of edges above, is strictly inside it: untracked text is nobody's change (issue
            // #1319), so the insertion is cut there and the text goes between the halves. It is cut
            // at the node the boundary resolved to, not by offset, so a field's zero-width end run
            // stays with the field it closes. Inside a content control that sits in the insertion
            // nothing can be cut, and the text stays where it lands, as before.
            if ((after ?? before) is { } placeAt
                && NeedsToLeaveInsertion(element, placeAt, mayJoin) == true
                && OutsideForeignInsertion(element, placeAt, after is not null, mayJoin) is { } placed)
                (after, before) = placed.After ? (placed.Anchor, (XElement?)null) : (null, placed.Anchor);
            var run = new XElement(W.r, rPr, TextContent(replace, W.t));
            XElement node = run;
            if (_trackedChanges == TrackedChangeMode.RenderInline)
            {
                node = CreateRevisionEnvelope(
                    W.ins, _revisionAuthor ?? "docxodus", RevisionDateNow());
                node.Add(run);
            }
            UnidHelper.AssignToSelfAndDescendants(node);
            if (after is not null) after.AddAfterSelf(node);
            else if (before is not null) before.AddBeforeSelf(node);
            else if (element.Elements().FirstOrDefault(e => e.Name != W.pPr) is { } firstContent)
            {
                // No run has any text (a paragraph holding only a field with an empty cached
                // result), so offset 0 matched nothing — but it is still the START of the
                // paragraph, and "Page " typed before a PAGE field belongs before it.
                firstContent.AddBeforeSelf(node);
            }
            else element.Add(node);

            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Modified = new[] { target.Anchor },
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>
    /// Re-anchor a zero-length insertion so it sits immediately on <paramref name="side"/> of the content
    /// that takes no room in the offsets, found among the siblings between <paramref name="after"/> (the
    /// content ending at the offset) and the next content, or before <paramref name="before"/>, or in a
    /// paragraph with no text at all: tracked deleted text (<c>w:del</c>, <c>w:moveFrom</c>), a picture,
    /// a field that counts no text (issue #1898), or a note citation alone at the boundary (issue #1940).
    /// A field goes whole or not at all. Range markers passed over stay beside the live text. Unchanged when
    /// nothing of the kind is there.
    /// </summary>
    private static (XElement? After, XElement? Before)? BesideContentTakingNoRoom(
        XElement paragraph, XElement? after, XElement? before, DeletedTextSide side)
    {
        // Read away from the offset: forward after `after`, backward before `before`.
        bool forward = after is not null || before is null;
        var siblings = after is not null ? after.ElementsAfterSelf()
            : before is not null ? before.ElementsBeforeSelf().Reverse()
            : paragraph.Elements().Where(e => e.Name != W.pPr);
        var content = new List<XElement>();
        var inField = new List<XElement>();
        int depth = 0;
        foreach (var e in siblings)
        {
            // A run that holds nothing but empty text, as a deletion of a run's whole text leaves it, shows nothing: it is
            // passed over as a marker is, so a citation after it is still alone at the boundary (issue #1958).
            if (IsContentless(e) || e.Name == W.moveFromRangeStart || e.Name == W.moveFromRangeEnd) continue;
            if (!TakesNoRoom(e))
            {
                // A note citation takes no room in the offsets either, but it shows its number, so it is content of its
                // own: the side passes one only when it is the one thing of the kind at the boundary, as right after a
                // citation an editor's caret is (issue #1940). Beside other such content, another citation included, a
                // side of two values cannot name a place among them, so it stops before the citation, as before.
                if (content.Count == 0 && inField.Count == 0 && IsNoteCitation(e) && !TakesNoRoomPast(e, forward)) content.Add(e);
                break;
            }
            inField.Add(e);
            // Removed text is passed whole, so a field character in it, of a deleted field that can span paragraphs,
            // opens or closes nothing here, as for OutsideEveryField.
            var marks = (IsRemovedText(e) ? [] : e.Descendants(W.fldChar)).Select(mark => (string?)mark.Attribute(W.fldCharType));
            foreach (var kind in forward ? marks : marks.Reverse())
                depth += kind == (forward ? "begin" : "end") ? 1 : kind == (forward ? "end" : "begin") ? -1 : 0;
            if (depth < 0) break;
            if (depth > 0) continue;
            content.AddRange(inField);
            inField.Clear();
        }
        if (content.Count == 0) return (after, before);
        // In document order, whichever direction the siblings were read in.
        var first = forward ? content[0] : content[^1];
        var last = forward ? content[^1] : content[0];
        // Accepting a native move deletes everything between its source range markers, even
        // plain text or a picture outside w:moveFrom. Stay outside that range, as for a move destination.
        if (side == DeletedTextSide.Before)
        {
            if (OutsideMoveSourceRange(first, forward: false) is not { } start) return null;
            first = start;
        }
        if (side == DeletedTextSide.After)
        {
            if (OutsideMoveSourceRange(last, forward: true) is not { } end) return null;
            last = end;
        }
        // Already adjacent on the requested side: keep the run anchor, which an untracked
        // insertion can extend instead of adding a run beside it.
        if (side == DeletedTextSide.Before && after is not null && ReferenceEquals(after.ElementsAfterSelf().First(), first))
            return (after, before);
        if (side == DeletedTextSide.After && before is not null && ReferenceEquals(before.ElementsBeforeSelf().Last(), last))
            return (after, before);
        if (side == DeletedTextSide.After)
            return last.ElementsAfterSelf().FirstOrDefault() is { } next && IsPlainTextRun(next) ? (null, next) : (last, null);
        return (null, first);
    }

    private static bool IsRemovedText(XElement e) => e.Name == W.del || e.Name == W.moveFrom;

    /// <summary>Whether <paramref name="e"/>, a paragraph's child, is a run holding a footnote's or an endnote's citation
    /// and nothing else that shows, or a tracked insertion holding only such a run, as a note inserted with tracking on
    /// is cited.</summary>
    private static bool IsNoteCitation(XElement e)
    {
        if (e.Name == W.ins)
        {
            if (e.Elements().Where(c => !IsInlineMarker(c)).Take(2).ToList() is not [var run])
                return false;
            e = run;
        }

        // A run can hold several references, a picture or a field alongside a reference. Passing the
        // whole run in those cases would move the insertion past more than the one citation.
        return e.Name == W.r && e.Elements().Where(c => c.Name != W.rPr && c.Name != W.lastRenderedPageBreak &&
            !(c.Name == W.t && c.Value.Length == 0)).Take(2).ToList() is [var only] &&
            (only.Name == W.footnoteReference || only.Name == W.endnoteReference);
    }

    /// <summary>Whether the first of <paramref name="e"/>'s siblings past it (<paramref name="forward"/>: after it), range
    /// markers and emptied runs passed over, takes no room in the offsets or is another note citation.</summary>
    private static bool TakesNoRoomPast(XElement e, bool forward) =>
        (forward ? e.ElementsAfterSelf() : e.ElementsBeforeSelf().Reverse())
            .FirstOrDefault(n => !(IsContentless(n) || n.Name == W.moveFromRangeStart || n.Name == W.moveFromRangeEnd)) is { } next
        && (TakesNoRoom(next) || IsNoteCitation(next));

    /// <summary>
    /// <paramref name="edge"/>, content taking no room, when no move's source range is open beside it; else the markers of
    /// the open ranges just past it (<paramref name="forward"/>: after it), across bookmarks and the like, the last of them
    /// returned; else null, a range going on past this paragraph's content. A range is open when its start is before
    /// <paramref name="edge"/> in the story and its end is not, so a range begun or ended in another paragraph counts.
    /// </summary>
    private static XElement? OutsideMoveSourceRange(XElement edge, bool forward)
    {
        var open = new HashSet<string?>();
        foreach (var e in StoryOf(edge).DescendantsTrimmed(W.txbxContent))
        {
            if (ReferenceEquals(e, edge)) break;
            if (e.Name == W.moveFromRangeStart) open.Add((string?)e.Attribute(W.id));
            else if (e.Name == W.moveFromRangeEnd) open.Remove((string?)e.Attribute(W.id));
        }
        if (open.Count == 0) return edge;
        var closes = forward ? W.moveFromRangeEnd : W.moveFromRangeStart;
        foreach (var e in forward ? edge.ElementsAfterSelf() : edge.ElementsBeforeSelf().Reverse())
        {
            if (e.Name == closes ? !open.Remove((string?)e.Attribute(W.id)) : !IsInlineMarker(e)) break;
            if (open.Count == 0) return e;
        }
        return null;
    }

    /// <summary>
    /// Whether <paramref name="e"/>, a paragraph's child, takes no room in the offsets and shows nothing an insertion's
    /// side passes (<see cref="BesideContentTakingNoRoom"/>): removed text, or a run (or a tracked insertion or simple
    /// field of runs) holding only pictures, empty text and a field's characters and code. A note reference shows its
    /// mark, and is passed only alone (<see cref="BesideContentTakingNoRoom"/>); a comment reference, a content control,
    /// math or a move destination's range marker is not passed.
    /// </summary>
    private static bool TakesNoRoom(XElement e) => IsRemovedText(e)
        || (e.Name == W.r ? e.Elements().All(TakesNoRoomInARun)
            : (e.Name == W.ins || e.Name == W.fldSimple)
                && e.Elements().All(c => c.Name == W.rPr || c.Name == W.fldData || IsInlineMarker(c) || (c.Name == W.r && TakesNoRoom(c))));

    /// <summary>The child of <paramref name="run"/> just past its first <paramref name="length"/> characters of text, when
    /// that child takes no room (<see cref="TakesNoRoomInARun"/>): a picture, a field's characters or code; else null.</summary>
    private static XElement? ContentTakingNoRoomAt(XElement run, int length)
    {
        if (run.Name != W.r) return null;
        int seen = 0;
        foreach (var child in run.Elements())
        {
            if (seen == length && child.Name != W.rPr && !HoldsText(child)) return TakesNoRoomInARun(child) ? child : null;
            seen += TextOf(child).Length;
            if (seen > length) return null;
        }
        return null;
    }

    /// <summary>Whether a run's child <paramref name="c"/> holds text that takes room in the offsets: unlike
    /// <see cref="HoldsText"/>, an empty text does not, so it is not the edge of the run's text.</summary>
    private static bool ShowsText(XElement c) => TextOf(c).Length > 0;

    private static bool TakesNoRoomInARun(XElement c) => c.Name == W.rPr || IsPicture(c) || c.Name == W.fldChar
        || c.Name == W.instrText || c.Name == W.delInstrText || c.Name == W.lastRenderedPageBreak
        || (c.Name == W.t && c.Value.Length == 0);

    /// <summary>
    /// The text in the first of <paramref name="after"/>'s following siblings that does not take no room, when that sibling
    /// is a run whose text follows content taking no room in it, outside every field; else null.
    /// </summary>
    private static XElement? TextSharingARunPastContentTakingNoRoom(XElement after) =>
        after.ElementsAfterSelf().FirstOrDefault(e => !(IsInlineMarker(e) || e.Name == W.moveFromRangeStart
            || e.Name == W.moveFromRangeEnd || TakesNoRoom(e))) is { } next && next.Name == W.r
        && next.Elements().FirstOrDefault(c => !TakesNoRoomInARun(c)) is { } text
        && text.ElementsBeforeSelf().Any(c => c.Name != W.rPr) && OutsideEveryField(text) ? text : null;

    /// <summary>Whether a run's child <paramref name="e"/> is a picture: a drawing, VML, an embedded object, or markup
    /// compatibility content holding one.</summary>
    private static bool IsPicture(XElement e) =>
        e.Name == W.drawing || e.Name == W.pict || e.Name == W._object || e.Name == MC.AlternateContent;

    /// <summary>
    /// True when <paramref name="run"/> is an ordinary text run — a <c>w:r</c> carrying only its
    /// optional <c>w:rPr</c> and one or more <c>w:t</c>, with no field char, break, tab, drawing,
    /// symbol or other run content. Only such a run can safely absorb inserted text by extending
    /// a <c>w:t</c>; anything else keeps the insertion in its own sibling run.
    /// </summary>
    private static bool IsPlainTextRun(XElement? run) =>
        run is not null && run.Name == W.r
        && run.Elements().All(e => e.Name == W.rPr || e.Name == W.t)
        && run.Elements(W.t).Any();

    // A run of text and tabs only: SplitRunsAtOffset cuts it in order, and a tab is a character.
    private static bool CanSplitTextRun(XElement run) =>
        run.Name == W.r && run.Elements().Where(e => e.Name != W.rPr).All(HoldsText);

    private static bool IsInsideComplexField(XElement run) => !OutsideEveryField(run);

    /// <summary>Whether no complex field is open just before <paramref name="node"/> (a run, or a run's child) in its
    /// story. Complex fields can cross paragraphs. Text boxes, notes and comments have separate stories.</summary>
    private static bool OutsideEveryField(XElement node)
    {
        int depth = 0;
        foreach (var element in StoryOf(node).DescendantsTrimmed(e =>
            e.Name == W.txbxContent || e.Name == W.del || e.Name == W.moveFrom))
        {
            if (ReferenceEquals(element, node)) break;
            if (element.Name != W.fldChar) continue;
            var kind = (string?)element.Attribute(W.fldCharType);
            if (kind == "begin") depth++;
            else if (kind == "end" && depth > 0) depth--;
        }
        return depth == 0;
    }

    /// <summary>The story <paramref name="node"/> is in: its text box, note or comment, else its part's root.</summary>
    private static XElement StoryOf(XElement node) =>
        node.Ancestors().FirstOrDefault(e => e.Name == W.txbxContent || e.Name == W.footnote || e.Name == W.endnote || e.Name == W.comment)
        ?? node.Ancestors().Last();

    /// <summary>If the end of <paramref name="run"/>'s text sits inside a complex field (between a <c>begin</c> and its
    /// <c>end</c> <c>w:fldChar</c> among its siblings), the <c>end</c> character that closes the outermost such field;
    /// else null. Every field character of a run counts, in order: a run can hold several (issue #1886), as in a generated
    /// "Page X of Y" whose <c>&lt;w:fldChar end/&gt;&lt;w:t&gt; of &lt;/w:t&gt;&lt;w:fldChar begin/&gt;</c> is one run.</summary>
    private static XElement? FieldEndAfter(XElement run)
    {
        var lastText = run.Elements().LastOrDefault(HoldsText);
        int depth = 0;
        void Count(XElement mark)
        {
            var kind = (string?)mark.Attribute(W.fldCharType);
            if (kind == "begin") depth++;
            else if (kind == "end" && depth > 0) depth--;
        }
        foreach (var mark in run.ElementsBeforeSelf(W.r).SelectMany(r => r.Elements(W.fldChar)))
            Count(mark);
        foreach (var mark in run.Elements(W.fldChar).Where(m => lastText is null || m.IsBefore(lastText)))
            Count(mark);
        if (depth == 0) return null;
        foreach (var mark in run.Elements(W.fldChar).Where(m => lastText is not null && m.IsAfter(lastText))
            .Concat(run.ElementsAfterSelf(W.r).SelectMany(r => r.Elements(W.fldChar))))
        {
            var kind = (string?)mark.Attribute(W.fldCharType);
            if (kind == "begin") depth++;
            else if (kind == "end" && --depth == 0) return mark;
        }
        return null;
    }

    /// <summary>A point in a link field's shown text (<see cref="PointInLinkText"/>): text goes right after
    /// <paramref name="Child"/>, a run's child; <paramref name="AfterInCode"/> when the text before the boundary is a
    /// field's code, as a merged link's address is.</summary>
    private readonly record struct LinkTextPoint(XElement Child, bool AfterInCode);

    /// <summary>
    /// Where text inserted at the boundary between <paramref name="after"/>'s text and <paramref name="next"/>'s goes when
    /// the boundary lies inside fields and is in a HYPERLINK field's shown result (issue #1899): right after a merged
    /// link's hidden address (past the nested field's end and the link's separate character, before its display text),
    /// between two runs of its display text, or beside a field nested in that text (before its begin, after its end).
    /// The fields open at the boundary are read from the field characters before it, in document order, through tracked
    /// insertions and other containers, removed text skipped; those between the two texts are walked run child by run
    /// child, a point after each but a run's properties. A point is in the link's shown result when every open field shows
    /// its result and is a HYPERLINK: a link in another field's result, as an entry in a table of contents or an IF's
    /// result, is in text that updating the field replaces. Of several such points (removed text or a picture between
    /// them), <paramref name="side"/> <see cref="DeletedTextSide.After"/> picks the last, else the first: the one before
    /// what lies between, or the one after it all. Null when the boundary is a field's edge (a point between the texts is
    /// in no field) or no point is in a link's shown result, as inside a field's code or another field's result: the
    /// caller steps out of the field there, as before. The paragraph is read first, and only a point found there is checked
    /// against the fields open from earlier paragraphs, so the story is walked only for a boundary in a link's text; a
    /// link field begun in an earlier paragraph is not seen, and stepped out of. Null at once in a paragraph with no field
    /// character.
    /// </summary>
    private static LinkTextPoint? PointInLinkText(XElement paragraph, XElement after, XElement next, DeletedTextSide? side)
    {
        if (!paragraph.Descendants(W.fldChar).Any()
            || after.Elements().LastOrDefault(ShowsText) is not { } from
            || next.Elements().FirstOrDefault(ShowsText) is not { } to)
            return null;
        // Each run child from `after`'s text up to `next`'s, but a run's properties: a point after them would cut the run
        // before its first content, leaving an empty run. The texts are the last and first that count a character: an
        // empty text beside a field character in the same run is walked past like the field character.
        var children = from.ElementsAfterSelf()
            .Concat(paragraph.DescendantsTrimmed(e => e.Name == W.txbxContent || IsPicture(e)).Where(e => e.Name == W.r
                && e.IsAfter(after) && e.IsBefore(next)).SelectMany(r => r.Elements()))
            .Concat(to.ElementsBeforeSelf())
            .Where(e => e.Name != W.rPr)
            .ToList();
        if (PointFrom(paragraph) is null) return null;
        var root = paragraph.Ancestors().FirstOrDefault(e => e.Name == W.txbxContent
            || e.Name == W.footnote || e.Name == W.endnote || e.Name == W.comment)
            ?? paragraph.Ancestors().LastOrDefault() ?? paragraph;
        return PointFrom(root);

        // The point, reading the fields open at the boundary from the start of `scope`.
        LinkTextPoint? PointFrom(XElement scope)
        {
            // The fields open at a point, outermost first: each with whether the point is in its code, and its code so far.
            var open = new List<(bool InCode, StringBuilder Code)>();
            void Step(XElement child)
            {
                if (child.Name == W.instrText && open.Count > 0 && open[^1].InCode) open[^1].Code.Append(child.Value);
                if (child.Name != W.fldChar) return;
                switch ((string?)child.Attribute(W.fldCharType))
                {
                    case "begin": open.Add((true, new StringBuilder())); break;
                    case "separate" when open.Count > 0: open[^1] = (false, open[^1].Code); break;
                    case "end" when open.Count > 0: open.RemoveAt(open.Count - 1); break;
                }
            }
            bool InLinkText() => open.Count > 0 && open.All(f => !f.InCode
                && f.Code.ToString().TrimStart().StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase));
            // The state at the boundary's start: everything up to the end of `after`'s text.
            foreach (var element in scope.DescendantsTrimmed(e => e.Name == W.txbxContent || IsRemovedText(e)))
            {
                Step(element);
                if (ReferenceEquals(element, from)) break;
            }
            if (open.Count == 0) return null;
            var afterInCode = open.Any(f => f.InCode);
            // Then each run child up to `next`'s text, a point after each, up to content that shows something, as a note
            // or comment reference, which the side does not pass (as in BesideContentTakingNoRoom).
            var points = new List<XElement>();
            if (InLinkText()) points.Add(from);
            var passable = true;
            foreach (var child in children)
            {
                Step(child);
                if (open.Count == 0) return null;
                passable = passable && (TakesNoRoomInARun(child) || child.Ancestors().Any(IsRemovedText));
                if (passable && InLinkText()) points.Add(child);
            }
            if (points.Count == 0) return null;
            return new LinkTextPoint(side == DeletedTextSide.After ? points[^1] : points[0], afterInCode);
        }
    }

    /// <summary><paramref name="node"/>, or the outermost simple field (<c>w:fldSimple</c>) short of
    /// <paramref name="paragraph"/> it is the last content of, through any container between them it also ends, as a
    /// tracked insertion holding the simple field's result.</summary>
    private static XElement StepOutOfFieldsAtEnd(XElement node, XElement paragraph)
    {
        var stepped = node;
        for (var at = node; at.Parent is { } parent && !ReferenceEquals(parent, paragraph)
            && !at.ElementsAfterSelf().Any(e => !IsInlineMarker(e)); at = parent)
            if (parent.Name == W.fldSimple) stepped = parent;
        return stepped;
    }

    /// <summary><paramref name="run"/>, or the removed text (a tracked deletion or move source) it is the last content of,
    /// climbing while it is: text placed after a run of removed text goes after the removal, not into it.</summary>
    private static XElement OutOfRemovedText(XElement run)
    {
        var node = run;
        while (node.Parent is { } parent && IsRemovedText(parent) && !node.ElementsAfterSelf().Any(e => !IsInlineMarker(e)))
            node = parent;
        return node;
    }

    /// <summary>Range markers and proofing marks — siblings that do not make a run anything but
    /// the container's first or last content.</summary>
    private static bool IsInlineMarker(XElement e) =>
        e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd
        || e.Name == W.commentRangeStart || e.Name == W.commentRangeEnd
        || e.Name == W.permStart || e.Name == W.permEnd
        || e.Name == W.proofErr;

    /// <summary>Climb from <paramref name="node"/> through every <see cref="BoundaryContainers"/>
    /// ancestor or simple field (short of <paramref name="paragraph"/>) in which it is the last content, so an
    /// insert "after" it lands after the container.</summary>
    private static XElement StepOutOfContainersAtEnd(XElement node, XElement paragraph)
    {
        while (node.Parent is { } parent && !ReferenceEquals(parent, paragraph)
            && (BoundaryContainers.Contains(parent.Name) || parent.Name == W.fldSimple)
            && !node.ElementsAfterSelf().Any(e => !IsInlineMarker(e)))
            node = parent;
        return node;
    }

    /// <summary>The mirror of <see cref="StepOutOfContainersAtEnd"/> for an insert "before"
    /// the container's first content.</summary>
    private static XElement StepOutOfContainersAtStart(XElement node, XElement paragraph)
    {
        while (node.Parent is { } parent && !ReferenceEquals(parent, paragraph)
            && (BoundaryContainers.Contains(parent.Name) || parent.Name == W.fldSimple)
            && !node.ElementsBeforeSelf().Any(e => !IsInlineMarker(e)))
            node = parent;
        return node;
    }

    /// <summary>The mirror of <see cref="FieldEndAfter"/>: if the start of <paramref name="run"/>'s text sits inside a
    /// complex field, the <c>begin</c> character that opens the outermost such field; else null.</summary>
    private static XElement? FieldBeginBefore(XElement run)
    {
        var firstText = run.Elements().FirstOrDefault(HoldsText);
        int depth = 0;
        void Count(XElement mark)
        {
            var kind = (string?)mark.Attribute(W.fldCharType);
            if (kind == "end") depth++;
            else if (kind == "begin" && depth > 0) depth--;
        }
        foreach (var mark in run.ElementsAfterSelf(W.r).SelectMany(r => r.Elements(W.fldChar)).Reverse())
            Count(mark);
        foreach (var mark in run.Elements(W.fldChar).Where(m => firstText is null || m.IsAfter(firstText)).Reverse())
            Count(mark);
        if (depth == 0) return null;
        foreach (var mark in run.Elements(W.fldChar).Where(m => firstText is not null && m.IsBefore(firstText)).Reverse()
            .Concat(run.ElementsBeforeSelf(W.r).Reverse().SelectMany(r => r.Elements(W.fldChar).Reverse())))
        {
            var kind = (string?)mark.Attribute(W.fldCharType);
            if (kind == "end") depth++;
            else if (kind == "begin" && --depth == 0) return mark;
        }
        return null;
    }

    /// <summary>The field whose code (between its begin and separate characters) holds <paramref name="node"/> (a
    /// run, or a run's text, after any field character before it in the run), the outermost such field, as its begin
    /// character, with how many fields are open from it inward there; null when the node is in no field's code. Text
    /// there is code, such as a nested field's cached result, which Word does not show.</summary>
    private static (XElement Begin, int Depth)? CodeField(XElement node)
    {
        var root = node.Ancestors().FirstOrDefault(e => e.Name == W.txbxContent
            || e.Name == W.footnote || e.Name == W.endnote || e.Name == W.comment)
            ?? node.Ancestors().Last();
        var open = new List<(XElement Begin, bool InCode)>();
        foreach (var element in root.DescendantsTrimmed(e =>
            e.Name == W.txbxContent || e.Name == W.del || e.Name == W.moveFrom))
        {
            if (ReferenceEquals(element, node)) break;
            if (element.Name != W.fldChar) continue;
            switch ((string?)element.Attribute(W.fldCharType))
            {
                case "begin": open.Add((element, true)); break;
                case "separate" when open.Count > 0: open[^1] = (open[^1].Begin, false); break;
                case "end" when open.Count > 0: open.RemoveAt(open.Count - 1); break;
            }
        }
        var field = open.FindIndex(f => f.InCode);
        return field < 0 ? null : (open[field].Begin, open.Count - field);
    }

    /// <summary>
    /// Where text replacing a span from <paramref name="first"/>'s run to <paramref name="last"/>'s goes so that it
    /// shows, when the span starts in a field's code and reaches past it, as typing over an editor's field atom does
    /// (issue #1875): before the field's begin character, when it is in <paramref name="paragraph"/>; else, for a
    /// field begun in an earlier paragraph, after its separate character here, or after its end here. Null for a span
    /// wholly in one field's code (an agent replacing part of a merged address edits it in place), for one that
    /// starts in no field's code, and when the field shows nothing in this paragraph.
    /// </summary>
    private static (XElement Mark, bool After)? OutsideFieldCode(XElement paragraph, XElement first, XElement last)
    {
        if (CodeField(first) is not { } field
            || (CodeField(last) is { } lastField && ReferenceEquals(lastField.Begin, field.Begin)))
            return null;
        if (field.Begin.Parent is { } begin && begin.Name == W.r
            && ReferenceEquals(begin.Ancestors(W.p).FirstOrDefault(), paragraph))
            return (field.Begin, false);
        int depth = field.Depth;
        foreach (var mark in paragraph.Descendants(W.fldChar).Where(m => m.IsAfter(first)
            && !m.Ancestors().TakeWhile(a => !ReferenceEquals(a, paragraph)).Any(IsRemovedText)))
        {
            var kind = (string?)mark.Attribute(W.fldCharType);
            if (kind == "begin") depth++;
            else if (kind == "separate" && depth == 1) return (mark, true);
            else if (kind == "end" && --depth == 0) return (mark, true);
        }
        return null;
    }

    /// <summary><see cref="OutsideFieldCode(XElement, XElement, XElement)"/> for a match, from the text holding its
    /// first character to the text holding its last: a run can hold a field character between two texts, as a
    /// generated document's <c>&lt;w:fldChar separate/&gt;&lt;w:t&gt;some&lt;/w:t&gt;</c> puts a result in the run
    /// that ends the code.</summary>
    private static (XElement Mark, bool After)? OutsideFieldCode(XElement paragraph,
        IReadOnlyDictionary<string, XElement> runsByUnid, TextMatch match)
    {
        if (match.Fragments.Count == 0 || !runsByUnid.TryGetValue(match.Fragments[0].Unid, out var first)
            || !runsByUnid.TryGetValue(match.Fragments[^1].Unid, out var last))
            return null;
        var end = match.Fragments[^1].SpanInElement;
        return OutsideFieldCode(paragraph, TextAt(first, match.Fragments[0].SpanInElement.Start),
            TextAt(last, Math.Max(end.Start, end.Start + end.Length - 1)));

        // The text node holding a run's character at an offset (its last one, past them all).
        static XElement TextAt(XElement run, int offset)
        {
            var texts = run.Elements().Where(HoldsText).ToList();
            foreach (var text in texts)
            {
                if (offset < TextOf(text).Length) return text;
                offset -= TextOf(text).Length;
            }
            return texts.LastOrDefault() ?? run;
        }
    }

    /// <summary>Put <paramref name="node"/>, new text, just before (or, with <c>After</c>, after) the field character
    /// at <paramref name="at"/>, once the replacement's deletions are made: the field character is found again by
    /// its place among the paragraph's (a tracked deletion rewrites runs as copies), its run is cut there when it
    /// holds other content on that side (a generated document puts a begin character in the run of the text before
    /// it), and the text goes out of every container that run is the first (last) content of, and out of a tracked
    /// insertion <paramref name="mayJoin"/> rejects. <paramref name="wrap"/> gives what goes there for the parent
    /// the text lands in (a tracked insertion's envelope, unless that parent is the author's own insertion).</summary>
    /// <summary>Cut <paramref name="child"/>'s run in two before it: the child and every child after it go to a new run,
    /// with a copy of the run's properties, right after the run, which keeps the rest. Returns the new run.</summary>
    private XElement CutRunBefore(XElement child)
    {
        var run = child.Parent!;
        var tail = new XElement(W.r, run.Attributes().Where(a => a.Name != PtOpenXml.Unid),
            run.Element(W.rPr) is { } rPr ? new XElement(rPr) : null);
        foreach (var e in child.ElementsAfterSelf().Prepend(child).ToList()) { e.Remove(); tail.Add(e); }
        UnidHelper.AssignToSelfAndDescendants(tail);
        Internal.RevisionOps.RenumberCopiedRevisions(tail, NextRevisionId);
        run.AddAfterSelf(tail);
        return tail;
    }

    /// <summary>
    /// The complex fields of <paramref name="paragraph"/> an edit of the span [<paramref name="start"/>,
    /// <paramref name="start"/>+<paramref name="length"/>) takes whole, outermost only, as the positions of their begin
    /// and end characters among the paragraph's field characters (issue #1886). An edit takes a field whole when the span
    /// holds all of its text and the field keeps none of the edit's text: the edit is a deletion (not
    /// <paramref name="replacing"/>), or its text goes before the field because the span starts before the field's text or
    /// in its code and reaches past it (<see cref="OutsideFieldCode(XElement, XElement, XElement)"/>). A replacement
    /// written into a field's result (a link's display text, a page number) or wholly in its code keeps the field. The
    /// field must begin and end in the paragraph, and not be in another field's code, so a span wholly in a field's code
    /// (part of a merged address) is edited in place (issue #1875). A form field is never taken: its result is the form's
    /// value. Nor is a field holding anything besides its text, code, nested fields and markers (a note or comment
    /// reference, a picture, an equation, a permission range, a tracked change, a simple field, a form field): only its
    /// text goes, as before, so nothing it holds is lost and no field character is deleted on one side of what stays, where
    /// review would restore one side at a time. A field nested in another field's code keeps its field too: the edit takes
    /// only its text.
    /// </summary>
    private static List<(int Begin, int End)> WholeFieldsIn(XElement paragraph, int start, int length, bool replacing)
    {
        var chars = paragraph.Descendants(W.fldChar).ToList();
        var whole = ReadFields(paragraph)
            .Where(field => !field.InOthersCode && field.Covered(start, length) && !field.Kept(paragraph)
                && (!replacing || start < field.First || (field.FirstInCode && start + length > field.CodeEnd)))
            .Select(field => (Begin: chars.IndexOf(field.Begin), End: chars.IndexOf(field.End))).ToList();
        return whole.Where(f => !whole.Exists(o => o.Begin < f.Begin && f.End < o.End)).ToList();
    }

    /// <summary>
    /// The parts of the span [<paramref name="start"/>, <paramref name="start"/>+<paramref name="length"/>) an edit
    /// takes, each with the text that takes its place: the span, less the merged address of every link field it takes the
    /// address of but leaves, as one whose display text it leaves some of, or one it takes all the text of but must keep
    /// (<see cref="FieldText.Kept"/>), as a link holding a note reference: taken, the address would leave the link that
    /// stays going nowhere. The address is the code's text, a nested merge field's result; a span wholly in it is the
    /// link's own to edit (issue #1875). <paramref name="replace"/> takes the place of the first part, where the whole
    /// span's text would go (<see cref="OutsideFieldCode(XElement, XElement, XElement)"/>): when the span starts at such a
    /// link's address, before the link, as text typed over a field from its code goes (issue #1875).
    /// </summary>
    private static List<(int Start, int Length, string Text)> PartsOfSpan(XElement paragraph, int start, int length, string replace)
    {
        var parts = new List<(int Start, int Length, string Text)>();
        int from = start;
        foreach (var field in ReadFields(paragraph).Where(field => field.FirstInCode && field.IsLink && !field.InOthersCode
            && start <= field.First && start + length >= field.CodeEnd && (start < field.First || start + length > field.CodeEnd)
            && (!field.Covered(start, length) || field.Kept(paragraph))).OrderBy(field => field.First))
        {
            if (field.First > from) parts.Add((from, field.First - from, parts.Count == 0 ? replace : string.Empty));
            from = Math.Max(from, field.CodeEnd);
        }
        // A span of nothing but such addresses edits them, as a span of exactly one does (issue #1875); one ending at an
        // address it keeps leaves nothing after it to take.
        if (parts.Count == 0 && from >= start + length) return [(start, length, replace)];
        if (from < start + length) parts.Add((from, start + length - from, parts.Count == 0 ? replace : string.Empty));
        return parts;
    }

    /// <summary>The complex fields that begin and end in <paramref name="paragraph"/>, each with where its text starts and
    /// ends, its code, where its code's text ends, and what it holds (<see cref="FieldText"/>).</summary>
    private static List<FieldText> ReadFields(XElement paragraph)
    {
        var fields = new List<FieldText>();
        var open = new List<FieldText>();
        int offset = 0;
        foreach (var run in InlineRuns(paragraph))
            foreach (var child in run.Elements())
            {
                if (child.Name == W.fldChar)
                {
                    switch ((string?)child.Attribute(W.fldCharType))
                    {
                        case "begin":
                            open.Add(new FieldText(child, open.Exists(f => f.InCode) || CodeField(child) is not null));
                            break;
                        case "separate" when open.Count > 0:
                            open[^1].InCode = false;
                            open[^1].CodeEnd = offset;
                            break;
                        case "end" when open.Count > 0:
                            var field = open[^1];
                            open.RemoveAt(open.Count - 1);
                            if (field.CodeEnd < 0) field.CodeEnd = offset;
                            field.End = child;
                            fields.Add(field);
                            break;
                    }
                    continue;
                }
                if (child.Name == W.instrText && open.Count > 0 && open[^1].InCode) open[^1].Code.Append(child.Value);
                int textLength = TextOf(child).Length;
                if (textLength == 0)
                {
                    if (!IsFieldChrome(child))
                        open.ForEach(field => field.HoldsOther = true);
                    continue;
                }
                foreach (var field in open)
                {
                    if (field.First < 0)
                    {
                        field.First = offset;
                        field.FirstInCode = field.InCode;
                    }
                    field.Last = offset + textLength;
                }
                offset += textLength;
            }
        return fields;
    }

    /// <summary>Whether a tracked change (a formatting change too), a form field or other inline content lies between a
    /// field's begin and end characters, or holds them; an edit takes such a field's text alone
    /// (<see cref="WholeFieldsIn"/>). Inline content is anything beside the runs but the markers revision review reads
    /// past (<see cref="Internal.RevisionOps.IsIgnorableBetween"/>): a bookmark stays where it is when the field goes, but
    /// a permission range, an equation or a simple field would part the field's deleted characters into revisions that
    /// review restores one at a time.</summary>
    private static bool HoldsKeptContent(XElement paragraph, XElement begin, XElement end)
    {
        bool IsKept(XElement e) => e.Name == W.ins || e.Name == W.del || e.Name == W.moveFrom || e.Name == W.moveTo
            || e.Name == W.rPrChange || e.Name == W.fldSimple || e.Name == W.ffData
            || (e.Parent is { } parent && (parent == paragraph || parent.Name == W.hyperlink || parent.Name == W.smartTag)
                && e.Name != W.r && e.Name != W.hyperlink && !Internal.RevisionOps.IsIgnorableBetween(e));
        return paragraph.Descendants().SkipWhile(e => e != begin).TakeWhile(e => e != end).Any(IsKept)
            || begin.Ancestors().Concat(end.Ancestors()).TakeWhile(a => a != paragraph).Any(IsKept)
            || begin.Parent?.Element(W.rPr)?.Element(W.rPrChange) is not null;
    }

    /// <summary>A field read by <see cref="ReadFields"/>: where its text starts and ends, its code, where its code's text
    /// ends, and whether it holds anything besides text and code.</summary>
    private sealed class FieldText(XElement begin, bool inOthersCode)
    {
        public XElement Begin { get; } = begin;
        public XElement End { get; set; } = begin;
        public bool InOthersCode { get; } = inOthersCode;
        public bool InCode { get; set; } = true;
        public int First { get; set; } = -1;
        public bool FirstInCode { get; set; }
        public int Last { get; set; } = -1;
        public int CodeEnd { get; set; } = -1;
        public bool HoldsOther { get; set; }
        public StringBuilder Code { get; } = new();

        public bool IsLink => Code.ToString().TrimStart().StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase);

        /// <summary>Whether the span [<paramref name="start"/>, <paramref name="start"/>+<paramref name="length"/>) holds
        /// all of the field's text.</summary>
        public bool Covered(int start, int length) => First >= 0 && First >= start && Last <= start + length;

        /// <summary>Whether an edit taking all of the field's text leaves the field (<see cref="WholeFieldsIn"/>): it is a
        /// form field, or holds anything besides its text, code, nested fields and markers.</summary>
        public bool Kept(XElement paragraph) =>
            HoldsOther || Begin.Element(W.ffData) is not null || HoldsKeptContent(paragraph, Begin, End);
    }

    /// <summary>A field character, field code, empty text or a run's properties: what is left of a field's runs once an
    /// edit took its text. A run holding only these is the field's to take.</summary>
    private static bool IsFieldChrome(XElement e) => e.Name == W.rPr || e.Name == W.fldChar || e.Name == W.instrText
        || e.Name == W.delInstrText || e.Name == W.lastRenderedPageBreak || (e.Name == W.t && e.Value.Length == 0);

    /// <summary>Take out whole each field of <paramref name="paragraph"/> named by the positions of its begin and end
    /// characters (see <see cref="WholeFieldsIn"/>): every run from the begin character to the end character that holds
    /// only field characters and code (<see cref="IsFieldChrome"/>) goes, or with <paramref name="stamp"/> is deleted as a
    /// tracked change, once a run holding text beside either character is cut there so the text stays. A field holding
    /// other content is never taken (<see cref="WholeFieldsIn"/>).</summary>
    private void RemoveWholeFields(XElement paragraph, IReadOnlyList<(int Begin, int End)> fields, RevisionStamp? stamp)
    {
        var chars = paragraph.Descendants(W.fldChar).ToList();
        foreach (var (beginAt, endAt) in fields.OrderByDescending(f => f.Begin))
        {
            var (begin, end) = (chars[beginAt], chars[endAt]);
            if (begin.ElementsBeforeSelf().Any(e => e.Name != W.rPr)) CutRunBefore(begin);
            if (end.ElementsAfterSelf().FirstOrDefault() is { } past) CutRunBefore(past);
            var story = begin.Ancestors(W.p).First();
            var runs = paragraph.Descendants(W.r).Where(r => ReferenceEquals(r.Ancestors(W.p).First(), story))
                .SkipWhile(r => !ReferenceEquals(r, begin.Parent)).ToList();
            foreach (var run in runs.Take(runs.IndexOf(end.Parent!) + 1).Where(run => run.Elements().All(IsFieldChrome)))
            {
                if (stamp is { } revision)
                {
                    DeleteInlineElementInPlace(run, revision, keepMarkers: false);
                    continue;
                }
                var parent = run.Parent;
                run.Remove();
                while (parent is not null && (parent.Name == W.ins || parent.Name == W.del || parent.Name == W.hyperlink)
                    && !parent.HasElements)
                {
                    var emptied = parent;
                    parent = emptied.Parent;
                    emptied.Remove();
                }
            }
        }
    }

    private void PlaceBesideFieldMark(XElement paragraph, int markIndex, bool after, Func<XElement, bool> mayJoin,
        Func<XElement, XElement> wrap)
    {
        var mark = paragraph.Descendants(W.fldChar).ElementAt(markIndex);
        var run = mark.Parent!;
        if (after && mark.ElementsAfterSelf().FirstOrDefault() is { } next) CutRunBefore(next);
        else if (!after && mark.ElementsBeforeSelf().Any(e => e.Name != W.rPr)) run = CutRunBefore(mark);
        var anchor = after ? StepOutOfContainersAtEnd(run, paragraph) : StepOutOfContainersAtStart(run, paragraph);
        var (target, behind) = NeedsToLeaveInsertion(paragraph, anchor, mayJoin) == true
            && OutsideForeignInsertion(paragraph, anchor, after, mayJoin) is { } placed ? placed : (anchor, after);
        var node = wrap(target.Parent!);
        if (behind) target.AddAfterSelf(node);
        else target.AddBeforeSelf(node);
    }

    /// <summary>
    /// Enumerate the template placeholders in the document. A thin classifier over
    /// <see cref="Grep"/> that distinguishes <c>[___]</c> value blanks, <c>[bracketed
    /// alternative clauses]</c>, and <c>[insert X]</c> / <c>[*italic hint*]</c>
    /// instruction placeholders — the three families a template-filling agent treats
    /// differently. See <see cref="PlaceholderKind"/> for the taxonomy.
    /// </summary>
    /// <remarks>
    /// Nested brackets resolve to the INNERMOST bracket. A construct like
    /// <c>[under the name [Bluth Co.]]</c> produces a placeholder for the inner
    /// <c>[Bluth Co.]</c> only — usually what an agent cares about — but the outer
    /// optional-clause bracket isn't reported separately. Use <see cref="Grep"/> with
    /// a balanced-bracket regex if you need both.
    /// </remarks>
    public IReadOnlyList<TemplatePlaceholder> FindPlaceholders(
        PlaceholderKinds kinds = PlaceholderKinds.All,
        ProjectionScopes scope = ProjectionScopes.Body,
        int contextChars = DefaultContextChars,
        ContextBoundary boundary = ContextBoundary.Char,
        PageCitationRequest? citationRequest = null)
    {
        ThrowIfDisposed();
        if (kinds == 0) return Array.Empty<TemplatePlaceholder>();

        // Single bracket-or-dollar-bracket scan; classify by content after the match.
        // Non-greedy inner content + negated character class keeps the regex from
        // crossing into a sibling bracket pair on the same line.
        var matches = Grep(@"\$?\[[^\[\]]+\]",
            System.Text.RegularExpressions.RegexOptions.None, scope,
            contextChars, WhitespaceMode.Preserve, boundary, citationRequest);
        var results = new List<TemplatePlaceholder>(matches.Count);
        foreach (var m in matches)
        {
            var (classified, alternatives) = Classify(m.Text);
            if (classified is not PlaceholderKind kind) continue;
            if (!kinds.HasFlag(KindToFlag(kind))) continue;
            results.Add(new TemplatePlaceholder
            {
                Match = m,
                Kind = kind,
                Hint = kind == PlaceholderKind.Instruction ? ExtractHint(m.Text) : null,
                AlternativeKinds = alternatives,
            });
        }
        return results;

        static (PlaceholderKind? Primary, IReadOnlyList<PlaceholderKind> Alternatives) Classify(string text)
        {
            var inner = text.StartsWith('$') ? text[2..^1] : text[1..^1];

            // BlankFill: 2+ underscores anywhere inside (so "[__]" director-count slots,
            // "[___ times]" unit-suffix slots, and "[________ __, 20__]" date-shaped
            // slots all qualify). Tighter than "any underscore" to avoid false positives
            // on quoted identifiers like "[a_b]". Trade-off in writeup at the FindPlaceholders
            // section of docs/architecture/docx_mutation_api.md.
            bool isBlankFill = inner.Count(c => c == '_') >= 2;

            // Instruction: italicized (asterisk-wrapped) text, or starts with the
            // drafter verbs "insert" / "specify". Conservative leading-word check
            // so general prose in brackets doesn't mis-classify.
            bool isInstruction = false;
            if (inner.StartsWith('*') && inner.EndsWith('*') && inner.Length > 2) isInstruction = true;
            else
            {
                var firstWord = inner.TakeWhile(char.IsLetter).ToArray();
                var w = new string(firstWord).ToLowerInvariant();
                if (w is "insert" or "specify") isInstruction = true;
            }

            // Secondary classification: long-clause-with-blanks. When BlankFill fires but
            // the inner text reads like a multi-word clause (4+ spaces between words),
            // the placeholder is plausibly an AlternativeClause with an embedded blank.
            // Caller can detect via AlternativeKinds and strip the outer brackets, then
            // separately fill the inner _______ run.
            bool looksClause = inner.Count(c => c == ' ') >= 4;

            // Primary classification keeps the original priority order:
            //   BlankFill → Instruction → AlternativeClause
            if (isBlankFill)
            {
                var alts = looksClause ? new[] { PlaceholderKind.AlternativeClause } : Array.Empty<PlaceholderKind>();
                return (PlaceholderKind.BlankFill, alts);
            }
            if (isInstruction)
                return (PlaceholderKind.Instruction, Array.Empty<PlaceholderKind>());
            return (PlaceholderKind.AlternativeClause, Array.Empty<PlaceholderKind>());
        }

        static string ExtractHint(string text)
        {
            var inner = text.StartsWith('$') ? text[2..^1] : text[1..^1];
            // Strip a single pair of surrounding asterisks (italic markers from the projector).
            if (inner.StartsWith('*') && inner.EndsWith('*') && inner.Length > 2)
                inner = inner[1..^1];
            return inner.Trim();
        }

        static PlaceholderKinds KindToFlag(PlaceholderKind k) => k switch
        {
            PlaceholderKind.BlankFill => PlaceholderKinds.BlankFill,
            PlaceholderKind.AlternativeClause => PlaceholderKinds.AlternativeClause,
            PlaceholderKind.Instruction => PlaceholderKinds.Instruction,
            _ => 0,
        };
    }

    /// <summary>
    /// Thin discoverability alias for <see cref="FindPlaceholders"/>. Same return
    /// shape; the rename exists because "what's remaining?" reads more naturally
    /// at agent call sites than "find the placeholders."
    /// </summary>
    public IReadOnlyList<TemplatePlaceholder> RemainingPlaceholders(
        PlaceholderKinds kinds = PlaceholderKinds.All) =>
        FindPlaceholders(kinds);

    /// <summary>
    /// Picker-driven template fill. For every placeholder matching
    /// <see cref="FillOptions.Kinds"/>, calls <paramref name="picker"/>; if the picker
    /// returns a non-null string, the placeholder is replaced (with optional
    /// <c>$</c>-prefix preservation per <see cref="FillOptions.PreserveDollarPrefix"/>).
    /// Iterates until no more placeholders match (or until <see cref="FillOptions.MaxPasses"/>
    /// is reached, or a pass makes zero state changes) — important when
    /// <see cref="FillOptions.Kinds"/> includes <see cref="PlaceholderKinds.AlternativeClause"/>
    /// and the doc has nested brackets that surface only after the inner ones are stripped.
    /// Replacements within a paragraph are applied in reverse-offset order automatically.
    /// The picker may be invoked more than once for the same logical placeholder
    /// when <see cref="FillOptions.Kinds"/> includes <see cref="PlaceholderKinds.AlternativeClause"/>
    /// and inner brackets are stripped between passes; pickers must therefore be
    /// deterministic on <c>p.Match.Text</c> (return the same result for the same
    /// input text). Non-deterministic pickers can produce inconsistent fills.
    /// </summary>
    public BulkEditResult FillPlaceholders(
        Func<TemplatePlaceholder, string?> picker,
        FillOptions? options = null)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(picker);
        var opts = options ?? new FillOptions();
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(opts.MaxPasses);

        int filled = 0;
        int workPasses = 0;
        var errors = new List<EditError>();
        var unfilled = new List<TemplatePlaceholder>();
        var seenSkipKeys = new HashSet<(string AnchorId, int Start, int Length)>();

        for (int pass = 1; pass <= opts.MaxPasses; pass++)
        {
            var placeholders = FindPlaceholders(opts.Kinds, opts.Scope, opts.ContextChars, opts.Boundary)
                .OrderByDescending(p => p.Match.EnclosingAnchor.Anchor.Id, StringComparer.Ordinal)
                .ThenByDescending(p => p.Match.Span.Start)
                .ToList();
            if (placeholders.Count == 0) break;

            int passChanges = 0;
            foreach (var p in placeholders)
            {
                var pick = picker(p);
                if (pick is null)
                {
                    // Count each skip exactly once per placeholder lifetime.
                    var key = (p.Match.EnclosingAnchor.Anchor.Id, p.Match.Span.Start, p.Match.Span.Length);
                    if (seenSkipKeys.Add(key))
                        unfilled.Add(p);
                    continue;
                }

                if (opts.PreserveDollarPrefix && p.Match.Text.StartsWith("$") && !pick.StartsWith("$"))
                    pick = "$" + pick;

                var r = opts.CoalesceWhitespaceAroundEmptyFill && pick.Length == 0
                    ? ReplaceMatchCoalescingNeighbors(p.Match)
                    : ReplaceMatch(p.Match, pick);
                if (r.Success)
                {
                    filled++;
                    passChanges++;
                }
                else if (r.Error is { } err)
                {
                    errors.Add(err);
                }
            }

            // Record this pass only if it did real work — observation alone
            // (placeholders found but all skipped or all errored) doesn't count.
            if (passChanges > 0)
                workPasses = pass;

            // If this pass made no changes, the picker is steady-state — stop iterating.
            if (passChanges == 0) break;
        }

        int stillPresent = FindPlaceholders(opts.Kinds, opts.Scope).Count;

        return new BulkEditResult
        {
            Filled = filled,
            Skipped = unfilled.Count,
            StillPresent = stillPresent,
            Passes = workPasses,
            Unfilled = unfilled,
            Errors = errors,
        };
    }

    /// <summary>
    /// Helper for <see cref="FillPlaceholders"/>'s
    /// <see cref="FillOptions.CoalesceWhitespaceAroundEmptyFill"/> path: deletes the
    /// match's span and, based on the chars immediately adjacent in the enclosing
    /// block's flat text, also absorbs surrounding whitespace / leading-space-before-punctuation
    /// / matched-brackets. See the option's docs for the exact rules. Falls back
    /// to a literal <see cref="ReplaceMatch"/> with empty string when no neighbor
    /// pattern matches.
    /// </summary>
    private EditResult ReplaceMatchCoalescingNeighbors(TextMatch match)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);

        var anchorId = match.EnclosingAnchor.Anchor.Id;
        var target = FindAnchor(anchorId);
        if (target is null) return ReplaceMatch(match, string.Empty);
        var element = target.Resolve(_doc!);
        if (element is null) return ReplaceMatch(match, string.Empty);

        var flat = Internal.RunTextMap.Build(element).FlatText;
        int start = match.Span.Start;
        int end = start + match.Span.Length;
        if (start < 0 || end > flat.Length) return ReplaceMatch(match, string.Empty);

        char? leftChar = start > 0 ? flat[start - 1] : null;
        char? rightChar = end < flat.Length ? flat[end] : null;

        // Fold the Unicode whitespace variants Word documents commonly use
        // (NBSP, narrow NBSP, thin space) to ASCII space for the rules below so
        // an NBSP-on-either-side still gets coalesced like a regular space.
        static char? Fold(char? c) => c switch
        {
            ' ' or ' ' or ' ' => ' ',
            _ => c,
        };
        char? l = Fold(leftChar);
        char? r = Fold(rightChar);

        // A tab is layout, not word spacing: it is never absorbed (issue #1387).
        static bool IsAsciiSpace(char? c) => c is ' ';
        static bool IsClauseTerminator(char? c) => c is '.' or ',' or ';' or ':' or '!' or '?';
        static bool IsOpenBracket(char? c) => c is '(' or '[' or '{';
        static bool IsCloseBracket(char? c) => c is ')' or ']' or '}';

        int extendLeft = 0;
        int extendRight = 0;

        if (IsAsciiSpace(l) && IsAsciiSpace(r))
        {
            // " [x] " → consume the trailing space, leaving one space.
            extendRight = 1;
        }
        else if (IsAsciiSpace(l) && IsClauseTerminator(r))
        {
            // " [x]." / " [x]," → drop the leading space.
            extendLeft = 1;
        }
        else if (IsOpenBracket(l) && IsCloseBracket(r))
        {
            // "([x])" / "[[x]]" → drop both surrounding brackets.
            extendLeft = 1;
            extendRight = 1;
        }

        if (extendLeft == 0 && extendRight == 0)
            return ReplaceMatch(match, string.Empty);

        return ReplaceTextAtSpan(
            anchorId,
            start - extendLeft,
            match.Span.Length + extendLeft + extendRight,
            string.Empty);
    }

    /// <summary>
    /// Apply <paramref name="match"/>'s fragment list to the live element, inserting
    /// <paramref name="replace"/> into the first fragment's run and removing each
    /// subsequent fragment's slice from its run (preserving each run's rPr).
    /// </summary>
    /// <param name="placement">The field character <paramref name="replace"/> goes beside, and the run whose formatting it
    /// takes, for the part of a split span holding the span's text (<see cref="PartsOfSpan"/>): where the whole span's
    /// would go. Null puts it where this match's would.</param>
    /// <returns>The run holding <paramref name="replace"/> when it went outside a field's code, else null.</returns>
    private XElement? ApplyFragmentReplacement(XElement blockElement, TextMatch match, string replace,
        (XElement Mark, bool After, XElement Format)? placement = null)
    {
        if (match.Fragments.Count == 0) return null;

        // Build a unid → XElement run lookup once. The run XElements are the live
        // descendants of `blockElement` (walking hyperlink/sdt containers too).
        var runsByUnid = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var run in InlineRuns(blockElement))
        {
            var unid = (string?)run.Attribute(PtOpenXml.Unid);
            if (unid is not null) runsByUnid[unid] = run;
        }

        // Text replacing a span that starts in a field's code and reaches past it (an editor's field atom typed
        // over) would be code too: it goes in its own run outside the code (issue #1875), once the span is deleted.
        var outside = replace.Length == 0 ? null
            : placement is { } at ? (at.Mark, at.After) : OutsideFieldCode(blockElement, runsByUnid, match);
        var markIndex = outside is { } field ? blockElement.Descendants(W.fldChar).ToList().IndexOf(field.Mark) : -1;
        XElement? inserted = null;

        for (int i = 0; i < match.Fragments.Count; i++)
        {
            var fragment = match.Fragments[i];
            if (!runsByUnid.TryGetValue(fragment.Unid, out var run)) continue;

            var concat = RunText(run);
            var start = fragment.SpanInElement.Start;
            var len = fragment.SpanInElement.Length;
            if (start < 0 || start + len > concat.Length) continue;

            if (i == 0 && markIndex >= 0)
            {
                var rPr = (placement?.Format ?? run).Element(W.rPr) is { } source ? new XElement(source) : null;
                rPr?.Elements(W.rPrChange).Remove();
                inserted = new XElement(W.r, rPr is { HasElements: true } ? rPr : null, TextContent(replace, W.t));
                UnidHelper.AssignToSelfAndDescendants(inserted);
                ReplaceRunTextRange(run, start, len, string.Empty);
                continue;
            }
            // Untracked text joins no tracked insertion (issue #1319): a replacement that would
            // land in one's run goes in its own run, outside the insertion, at the same place.
            if (i == 0 && replace.Length > 0
                && NeedsToLeaveInsertion(blockElement, run, _ => false) == true)
            {
                PlaceReplacementOutsideInsertion(blockElement, run, start, len, replace);
                continue;
            }
            ReplaceRunTextRange(run, start, len, i == 0 ? replace : string.Empty);
        }
        if (inserted is not null)
            PlaceBesideFieldMark(blockElement, markIndex, outside!.Value.After, _ => false, _ => inserted);
        return inserted;
    }

    /// <summary>Tracked typing strictly inside the session author's own pending insertion: the
    /// text joins the run it lands in (<paramref name="split"/> at <paramref name="splitAt"/>, or
    /// the end of <paramref name="after"/> / start of <paramref name="before"/> when that is a
    /// plain text run), else a new run without an envelope goes beside it in the insertion.</summary>
    /// <param name="preOp">The snapshot taken before the caller cut a run at the boundary, if it did.</param>
    private EditResult ExtendOwnInsertion(AnchorTarget target, XElement? split, int splitAt,
        XElement? after, XElement? before, XElement? rPr, string replace, DocumentSnapshot? preOp)
    {
        _history.RecordPreOp(preOp ?? TakeSnapshot());
        try
        {
            // A run carrying a pending formatting change (another reviewer's, perhaps) does not
            // absorb the text: that change is not the typist's. The text gets its own run, with
            // the run's formatting minus the change.
            static bool Absorbs(XElement? run) => run is not null && run.Element(W.rPr)?.Element(W.rPrChange) is null;
            if (split is not null && Absorbs(split)) ReplaceRunTextRange(split, splitAt, 0, replace);
            else if (split is null && IsPlainTextRun(after) && Absorbs(after))
                SetText(after!.Elements(W.t).Last(), after.Elements(W.t).Last().Value + replace);
            else if (split is null && after is null && IsPlainTextRun(before) && Absorbs(before))
                SetText(before!.Elements(W.t).First(), replace + before.Elements(W.t).First().Value);
            else
            {
                if (split is not null) SplitRunAtText(split, splitAt);
                var run = new XElement(W.r, rPr, TextContent(replace, W.t));
                UnidHelper.AssignToSelfAndDescendants(run);
                if (after is not null) after.AddAfterSelf(run);
                else before!.AddBeforeSelf(run);
            }
            foreach (var t in (split ?? after ?? before)!.Elements(W.t))
                t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            InvalidateProjectionCache();
            return new EditResult { Success = true, Modified = new[] { target.Anchor }, Patch = PatchFor(target) };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, target.Anchor.Id);
        }
    }

    /// <summary>Whether <paramref name="node"/> sits inside a tracked move destination below
    /// <paramref name="paragraph"/>.</summary>
    private static bool InsideMoveDestination(XElement node, XElement paragraph) =>
        node.Ancestors().TakeWhile(a => !ReferenceEquals(a, paragraph)).Any(a => a.Name == W.moveTo);

    /// <summary>Whether a replacement for <paramref name="match"/> would put new text inside a
    /// move destination: any slice it replaces is in one.</summary>
    private static bool ReplacementLandsInMove(XElement paragraph, TextMatch match)
    {
        var runs = InlineRuns(paragraph).ToDictionary(r => (string?)r.Attribute(PtOpenXml.Unid) ?? string.Empty, r => r);
        return match.Fragments.Any(f => runs.TryGetValue(f.Unid, out var run) && InsideMoveDestination(run, paragraph));
    }

    private static EditResult MoveDestinationRefusal(string anchorId) =>
        EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
            "text cannot be inserted inside a tracked move destination (w:moveTo); type before or after the moved text, or resolve the move first",
            anchorId);

    /// <summary>The source or destination range end (<paramref name="forward"/>) or
    /// start just past <paramref name="move"/>, across range markers only, so
    /// text placed beside the move lands outside its range; else the move itself.</summary>
    private static XElement PastMoveRangeMarker(XElement move, bool forward)
    {
        var name = move.Name == W.moveFrom
            ? (forward ? W.moveFromRangeEnd : W.moveFromRangeStart)
            : (forward ? W.moveToRangeEnd : W.moveToRangeStart);
        var siblings = forward ? move.ElementsAfterSelf() : move.ElementsBeforeSelf().Reverse();
        foreach (var sibling in siblings)
        {
            if (sibling.Name == name) return sibling;
            if (!IsInlineMarker(sibling)) break;
        }
        return move;
    }

    /// <summary>Take <paramref name="length"/> characters at <paramref name="start"/> of
    /// <paramref name="run"/>'s text, which sits in a tracked insertion, out of it, and put
    /// <paramref name="replace"/> in their place in a run of its own (the run's formatting, without
    /// its formatting revision) outside that insertion. The run is cut where the text was, keeping
    /// every tab, break or reference on the side of the cut it was on.</summary>
    private void PlaceReplacementOutsideInsertion(XElement paragraph, XElement run, int start, int length, string replace)
    {
        var slice = SplitRunAtText(run, start);
        var tail = SplitRunAtText(slice, length);
        slice.Elements().Where(HoldsText).Remove();
        // The pieces left with no content go, with any envelope that leaves empty (an insertion
        // left holding only range markers is unwrapped). The emptied slice stays for now: it marks
        // where the replacement goes.
        foreach (var piece in new[] { run, tail })
            if (IsContentless(piece)) RemoveContentlessRun(piece);

        var rPr = run.Element(W.rPr) is { } source ? new XElement(source) : null;
        rPr?.Elements(W.rPrChange).Remove();
        var inserted = new XElement(W.r, rPr is { HasElements: true } ? rPr : null, TextContent(replace, W.t));
        UnidHelper.AssignToSelfAndDescendants(inserted);
        var placed = NeedsToLeaveInsertion(paragraph, slice, _ => false) == true
            ? OutsideForeignInsertion(paragraph, slice, true, _ => false)!.Value
            : (Anchor: slice, After: true);
        if (placed.After) placed.Anchor.AddAfterSelf(inserted);
        else placed.Anchor.AddBeforeSelf(inserted);
        RemoveContentlessRun(slice);
    }

    private static void RemoveContentlessRun(XElement run)
    {
        if (run.Parent is null) return;
        if (run.Ancestors().FirstOrDefault(a => a.Name == W.ins || a.Name == W.moveTo) is { } envelope)
            RemoveFromInsertion(run, envelope);
        else run.Remove();
    }

    /// <summary>Cut <paramref name="run"/> at <paramref name="offset"/> of its <c>w:t</c> text:
    /// the children before the cut stay, the text node holding it is split, and the rest move, in
    /// order, to a new run with the same properties placed right after. Returns the new run.</summary>
    private XElement SplitRunAtText(XElement run, int offset)
    {
        var tail = new XElement(W.r, run.Attributes().Where(a => a.Name != PtOpenXml.Unid),
            run.Element(W.rPr) is { } rPr ? new XElement(rPr) : null);
        MoveRunContentFrom(run, offset, tail);
        UnidHelper.AssignToSelfAndDescendants(tail);
        Internal.RevisionOps.RenumberCopiedRevisions(tail, NextRevisionId);
        run.AddAfterSelf(tail);
        return tail;
    }

    /// <summary>
    /// Tracked-change counterpart to <see cref="ApplyFragmentReplacement"/>. Each selected
    /// run slice becomes a formatting-preserving <c>w:r/w:delText</c> inside one or more
    /// <c>w:del</c> envelopes, while the replacement is a single <c>w:r/w:t</c> inside
    /// <c>w:ins</c> and inherits the first affected run's <c>w:rPr</c>. A slice of the session
    /// author's own pending insertion is the exception: it is removed outright, and a replacement
    /// starting in one is written into it, as <see cref="DeleteInlineElementInPlace"/> does for
    /// whole runs. Runs are split at
    /// the selection boundaries so untouched prefixes/suffixes remain ordinary text.
    /// Zero-width siblings (bookmarks, comment ranges, note-reference runs, proofing markers)
    /// are never moved into revision envelopes; when one separates selected runs it simply
    /// splits the deletion into adjacent Word-style envelopes around that marker.
    /// </summary>
    /// <param name="placement">Where <paramref name="replace"/> goes and the run whose formatting it takes, as for
    /// <see cref="ApplyFragmentReplacement"/>.</param>
    /// <returns>The run holding <paramref name="replace"/> when it went outside a field's code, else null.</returns>
    private XElement? ApplyFragmentReplacementTracked(
        XElement blockElement,
        TextMatch match,
        string replace,
        string author,
        string date,
        (XElement Mark, bool After, XElement Format)? placement = null)
    {
        if (match.Fragments.Count == 0) return null;

        var runsByUnid = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var run in InlineRuns(blockElement))
        {
            var unid = (string?)run.Attribute(PtOpenXml.Unid);
            if (unid is not null) runsByUnid[unid] = run;
        }

        var deletedRuns = new List<XElement>(match.Fragments.Count);
        XElement? insertedRun = null;
        // A span that starts in a field's code and reaches past it puts its replacement outside the code (see
        // ApplyFragmentReplacement).
        var outside = replace.Length == 0 ? null
            : placement is { } at ? (at.Mark, at.After) : OutsideFieldCode(blockElement, runsByUnid, match);
        var markIndex = outside is { } field ? blockElement.Descendants(W.fldChar).ToList().IndexOf(field.Mark) : -1;

        for (int i = 0; i < match.Fragments.Count; i++)
        {
            var fragment = match.Fragments[i];
            if (!runsByUnid.TryGetValue(fragment.Unid, out var run))
                throw new InvalidOperationException(
                    $"tracked replacement run no longer exists: {fragment.Unid}");

            var concat = RunText(run);
            var start = fragment.SpanInElement.Start;
            var len = fragment.SpanInElement.Length;
            if (start < 0 || len <= 0 || start + len > concat.Length)
                throw new InvalidOperationException(
                    $"tracked replacement slice {start}+{len} is outside run text length {concat.Length}");

            if (i == 0 && outside is not null)
                insertedRun = CloneRunWithRevisionText(placement?.Format ?? run, W.t, replace);

            // The session author's own pending insertion is a draft, as in Word: text removed
            // from it is cut out with no trace, and a replacement that starts in it joins it
            // (issue #1316). A run it empties goes, with any envelope that leaves empty.
            if (OwnPendingInsertion(run, author) is { } ownInsertion)
            {
                var inserted = i == 0 && outside is null ? replace : string.Empty;
                if (concat.Length - len + inserted.Length == 0 && !HasNonTextRunContent(run))
                    RemoveFromInsertion(run, ownInsertion);
                else
                    ReplaceRunTextRange(run, start, len, inserted);
                continue;
            }

            // Snapshot the original formatting before changing/reusing the live run.
            if (i == 0 && replace.Length > 0 && outside is null)
                insertedRun = CloneRunWithRevisionText(run, W.t, replace);

            var replacementNodes = new List<XElement>();
            var untouched = new List<XElement>();
            void FlushUntouched()
            {
                if (untouched.Count == 0) return;
                replacementNodes.Add(CloneRunWithContent(run, untouched));
                untouched.Clear();
            }
            int consumed = 0;
            foreach (var child in run.Elements().Where(e => e.Name != W.rPr))
            {
                if (!HoldsText(child))
                {
                    untouched.Add(new XElement(child));
                    continue;
                }
                var value = TextOf(child);
                int cutFrom = Math.Clamp(start - consumed, 0, value.Length);
                int cutTo = Math.Clamp(start + len - consumed, 0, value.Length);
                consumed += value.Length;
                if (cutFrom == cutTo)
                {
                    untouched.Add(new XElement(child));
                    continue;
                }
                if (cutFrom > 0) untouched.AddRange(TextContent(value[..cutFrom], W.t));
                FlushUntouched();
                var deletedSlice = child.Name == W.t
                    ? CloneRunWithRevisionText(run, W.delText, value[cutFrom..cutTo])
                    : CloneRunWithContent(run, new[] { child });
                replacementNodes.Add(deletedSlice);
                deletedRuns.Add(deletedSlice);
                if (cutTo < value.Length) untouched.AddRange(TextContent(value[cutTo..], W.t));
            }
            FlushUntouched();
            // Range replacement visits matches right to left. Its earlier matches still name
            // this original run, whose untouched prefix now occupies the first piece.
            replacementNodes[0].SetAttributeValue(PtOpenXml.Unid, run.Attribute(PtOpenXml.Unid)?.Value);
            run.ReplaceWith(replacementNodes);
        }

        // Coalesce adjacent deleted slices under the same inline parent. This is the
        // shape Word emits for a replacement spanning differently formatted runs:
        // one w:del containing each original rPr-bearing run, followed by one w:ins.
        // A semantic marker or container boundary naturally starts another envelope.
        var deletionEnvelopes = new List<XElement>();
        XElement? currentEnvelope = null;
        foreach (var deletedRun in deletedRuns)
        {
            if (currentEnvelope is not null
                && ReferenceEquals(currentEnvelope.Parent, deletedRun.Parent)
                && ReferenceEquals(deletedRun.PreviousNode, currentEnvelope))
            {
                deletedRun.Remove();
                currentEnvelope.Add(deletedRun);
                continue;
            }

            currentEnvelope = CreateRevisionEnvelope(W.del, author, date);
            deletedRun.AddBeforeSelf(currentEnvelope);
            deletedRun.Remove();
            currentEnvelope.Add(deletedRun);
            deletionEnvelopes.Add(currentEnvelope);
        }

        if (markIndex >= 0 && insertedRun is not null)
        {
            // Inside the author's own pending insertion the text joins it, as typing there does; anywhere else it is
            // a tracked insertion of its own.
            PlaceBesideFieldMark(blockElement, markIndex, outside!.Value.After, e => IsOwnInsertion(e, author), parent =>
            {
                if (parent.AncestorsAndSelf().TakeWhile(a => !ReferenceEquals(a, blockElement))
                    .Any(a => a.Name == W.ins && IsOwnInsertion(a, author)))
                    return insertedRun;
                var envelope = CreateRevisionEnvelope(W.ins, author, date);
                envelope.Add(insertedRun);
                return envelope;
            });
            return insertedRun;
        }
        if (insertedRun is null || deletionEnvelopes.Count == 0) return null;

        // A marker between deletion slices stays outside their envelopes. Put replacement
        // text at the first selected slice, before any such marker, just as the untracked path does.
        var firstEnvelope = deletionEnvelopes[0];
        var insertionAnchor = firstEnvelope;
        var insertionEnvelope = CreateRevisionEnvelope(W.ins, author, date);
        insertionEnvelope.Add(insertedRun);
        // Not inside another author's insertion: Word cuts theirs around the new one (#1318).
        if (NeedsToLeaveInsertion(blockElement, insertionAnchor, e => IsOwnInsertion(e, author)) == true
            && OutsideForeignInsertion(blockElement, insertionAnchor, true, e => IsOwnInsertion(e, author)) is { } placed)
        {
            if (placed.After) placed.Anchor.AddAfterSelf(insertionEnvelope);
            else placed.Anchor.AddBeforeSelf(insertionEnvelope);
            return null;
        }
        insertionAnchor.AddAfterSelf(insertionEnvelope);
        return null;
    }

    /// <summary>Create native revision markup and keep Word's document-level recording flag in
    /// sync. The flag does not make existing revisions render; it tells Word to track subsequent
    /// interactive edits after the generated document is opened.</summary>
    /// <summary>The author/date pair one tracked operation stamps on every mark it writes.
    /// Word stamps one action with one time; the registry relies on that when it folds a
    /// wrapper's payload marks into the wrapper's own envelope entry, so a stamp is taken
    /// once per operation and threaded through, never re-read from the clock per element.</summary>
    private readonly record struct RevisionStamp(string Author, string Date);

    private RevisionStamp NewRevisionStamp() => new(_revisionAuthor ?? "docxodus", RevisionDateNow());

    /// <summary>A stamp whose date is unique per call (<see cref="NextTrackedFormatRevisionDate"/>),
    /// so two quick same-author operations stay two separately reviewable revisions.</summary>
    private RevisionStamp NewDistinctRevisionStamp() =>
        new(_revisionAuthor ?? "docxodus", NextTrackedFormatRevisionDate());

    /// <summary>The <c>w:date</c> of a revision recorded now, formatted under the invariant
    /// culture. A culture-sensitive format swaps the time separator (fi-FI writes
    /// <c>14.27.09</c>) or the calendar (th-TH writes year 2569), neither of which is the
    /// <c>xsd:dateTime</c> the schema and every reader expect.</summary>
    private static string RevisionDateNow() => Internal.CommentOps.FormatDate(DateTime.UtcNow);

    /// <summary>
    /// The one rule for a tracked edit to properties that can hold a single pending change
    /// (<c>w:rPrChange</c>, <c>w:pPrChange</c> and their siblings; issue #1295):
    /// <list type="bullet">
    /// <item>a <paramref name="pending"/> change the edit brought back to its baseline is
    /// resolved, since accepting and rejecting it would give the same properties;</item>
    /// <item>an edit that <paramref name="changed"/> nothing leaves everything as it was;</item>
    /// <item>otherwise a pending change keeps its baseline, so a reject still returns to the
    /// original properties, and is credited to this edit: its date becomes the edit's, and
    /// another author's change also takes this author and a fresh id, since it now records a
    /// different person's revision (the same author's keeps its id);</item>
    /// <item>without a pending change, <paramref name="before"/> is recorded as a new one.</item>
    /// </list>
    /// A change is always the last child of its properties element.
    /// </summary>
    private void SettlePropertyChange(XElement properties, XName changeName, XElement? pending,
        XElement before, RevisionStamp stamp, bool changed, bool atBaseline)
    {
        if (pending is not null && atBaseline)
        {
            pending.Remove();
            return;
        }
        if (!changed) return;
        if (pending is null)
        {
            properties.Add(CreateRevisionEnvelope(changeName, stamp, before));
            return;
        }
        EnsureTrackRevisionsEnabled();
        if (!IsOwnRevisionAuthor((string?)pending.Attribute(W.author), stamp.Author))
        {
            pending.SetAttributeValue(W.id, NextRevisionId());
            pending.SetAttributeValue(W.author, stamp.Author);
        }
        pending.SetAttributeValue(W.date, stamp.Date);
    }

    private XElement CreateRevisionEnvelope(
        XName name, RevisionStamp stamp, params object[] content) =>
        CreateRevisionEnvelope(name, stamp.Author, stamp.Date, content);

    private XElement CreateRevisionEnvelope(
        XName name, string author, string date, params object[] content)
    {
        EnsureTrackRevisionsEnabled();
        var envelope = new XElement(name,
            new XAttribute(W.id, NextRevisionId()));
        // CT_TblGridChange extends CT_Markup, which permits only w:id. Attribution comes
        // from the associated cell/table property revisions when the registry groups the edit.
        if (name != W.tblGridChange)
            envelope.Add(new XAttribute(W.author, author), new XAttribute(W.date, date));
        envelope.Add(content);
        return envelope;
    }

    private void EnsureTrackRevisionsEnabled()
    {
        var main = _doc!.MainDocumentPart
            ?? throw new InvalidOperationException("document has no main document part");
        RecordRevisionIdentity(_revisionAuthor ?? "docxodus");
        var settingsPart = main.DocumentSettingsPart ?? main.AddNewPart<DocumentSettingsPart>();
        var xDoc = settingsPart.GetXDocument();
        var root = xDoc.Root;
        if (root is null)
        {
            root = new XElement(W.settings, new XAttribute(XNamespace.Xmlns + "w", W.w));
            xDoc.Add(root);
        }

        if (root.Element(W.trackRevisions) is { } existing)
        {
            // Bare CT_OnOff is the canonical enabled form. In particular, do not leave an
            // inherited w:val="false" in place after this session has emitted a revision.
            if (existing.Attribute(W.val) is { } disabledOrExplicit)
            {
                disabledOrExplicit.Remove();
                settingsPart.PutXDocument();
            }
            return;
        }

        if (WordprocessingMLUtil.EnsureSettingsChildInOrder(
                root, new XElement(W.trackRevisions)))
            settingsPart.PutXDocument();
    }

    /// <summary>Create a text-only run that retains the source run's formatting/rsid
    /// attributes but gets its own internal Unid and revision ids. <paramref name="textName"/> is
    /// <c>w:t</c> for ordinary/inserted text and <c>w:delText</c> for deletions.</summary>
    private XElement CloneRunWithRevisionText(XElement source, XName textName, string text) =>
        CloneRunWithContent(source, TextContent(text, textName));

    private XElement CloneRunWithContent(XElement source, IEnumerable<XElement> content)
    {
        var clone = new XElement(W.r,
            source.Attributes()
                .Where(a => a.Name != PtOpenXml.Unid)
                .Select(a => new XAttribute(a)),
            source.Element(W.rPr) is { } rPr ? new XElement(rPr) : null,
            content);
        UnidHelper.AssignToSelfAndDescendants(clone);
        Internal.RevisionOps.RenumberCopiedRevisions(clone, NextRevisionId);
        return clone;
    }

    /// <summary>Replace <paramref name="length"/> characters at <paramref name="start"/> of
    /// <paramref name="run"/>'s text with <paramref name="replacement"/>, editing only the text
    /// nodes and tabs the range overlaps; the replacement goes where the one holding
    /// <paramref name="start"/> is. A tab the range covers goes, a tab in the replacement is written
    /// as one, a break or reference between two text nodes keeps its place, and a text node left
    /// empty is removed.</summary>
    private static void ReplaceRunTextRange(XElement run, int start, int length, string replacement)
    {
        int consumed = 0;
        foreach (var node in run.Elements().Where(HoldsText).ToList())
        {
            var value = TextOf(node);
            int from = consumed;
            consumed += value.Length;
            int cutFrom = Math.Clamp(start - from, 0, value.Length);
            int cutTo = Math.Clamp(start + length - from, 0, value.Length);
            bool holdsStart = start >= from && start < from + value.Length;
            if (cutFrom == cutTo && (!holdsStart || replacement.Length == 0)) continue;
            var inserted = holdsStart ? replacement : string.Empty;
            if (node.Name == W.t) SetText(node, value[..cutFrom] + inserted + value[cutTo..]);
            else if (cutFrom == cutTo) node.AddBeforeSelf(TextContent(inserted, W.t));
            else if (inserted.Length == 0) node.Remove();
            else node.ReplaceWith(TextContent(inserted, W.t));
        }
    }

    private static bool HasNonTextRunContent(XElement run) =>
        run.Elements().Any(e => e.Name != W.rPr && !HoldsText(e));

    /// <summary>
    /// When <see cref="DocxSessionSettings.SmartQuotes"/> is on, replace ASCII <c>"</c>
    /// and <c>'</c> with typographic curly quotes. Heuristic: open quote at the start
    /// of the string, after whitespace, or after an open-bracket-like character;
    /// close quote everywhere else. 1:1 character substitution preserves offsets so
    /// downstream span math stays correct.
    /// </summary>
    private string MaybeApplySmartQuotes(string text)
    {
        if (!_settings.SmartQuotes || string.IsNullOrEmpty(text)) return text;
        var sb = new System.Text.StringBuilder(text.Length);
        for (int i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c != '"' && c != '\'') { sb.Append(c); continue; }

            // Look at the previous character (default to "start of string" = whitespace).
            char prev = i == 0 ? ' ' : text[i - 1];
            bool open = char.IsWhiteSpace(prev) || prev is '(' or '[' or '{' or '<';

            sb.Append(c switch
            {
                '"' => open ? '“' : '”',
                '\'' => open ? '‘' : '’',
                _ => c,
            });
        }
        return sb.ToString();
    }

    /// <summary>
    /// Maps the Unicode whitespace variants Word documents commonly use (NBSP, narrow
    /// NBSP, thin space) to ASCII space. Each substitution is one-character-for-one,
    /// so character offsets in the result map 1:1 to the input.
    /// </summary>
    private static string NormalizeWhitespace(string text)
    {
        if (string.IsNullOrEmpty(text)) return text;
        var sb = new System.Text.StringBuilder(text.Length);
        foreach (var c in text)
        {
            sb.Append(c switch
            {
                ' ' => ' ', // non-breaking space
                ' ' => ' ', // narrow no-break space
                ' ' => ' ', // thin space
                _ => c,
            });
        }
        return sb.ToString();
    }

    /// <summary>
    /// Walks outward from a match span by character, stopping at either the
    /// <c>contextChars</c> cap or the nearest character that qualifies as a
    /// boundary under <paramref name="boundary"/>. Returns the <c>(before, after)</c>
    /// text slices. Used by both <see cref="Grep"/> and <see cref="GrepCrossBlock"/>.
    /// </summary>
    private static (string Before, string After) WalkContext(
        string text, int matchStart, int matchLength, int contextChars, ContextBoundary boundary)
    {
        int matchEnd = matchStart + matchLength;

        int leftCap = Math.Max(0, matchStart - contextChars);
        int leftStop = matchStart;
        while (leftStop > leftCap)
        {
            if (IsBoundary(text[leftStop - 1], boundary)) break;
            leftStop--;
        }

        int rightCap = Math.Min(text.Length, matchEnd + contextChars);
        int rightStop = matchEnd;
        while (rightStop < rightCap)
        {
            if (IsBoundary(text[rightStop], boundary)) break;
            rightStop++;
        }

        return (text.Substring(leftStop, matchStart - leftStop),
                text.Substring(matchEnd, rightStop - matchEnd));
    }

    private static bool IsBoundary(char c, ContextBoundary mode) => mode switch
    {
        ContextBoundary.Char => false,
        ContextBoundary.Bracket => c is '[' or ']',
        ContextBoundary.Sentence => c is '.' or '!' or '?' or ':' or ';',
        ContextBoundary.Comma => c is ',',
        _ => false,
    };

    private static bool ScopeMatches(string anchorScope, ProjectionScopes filter)
    {
        // Anchor scopes are strings ("body", "hdr1", "ftr2", "fn", "en", "cmt").
        // ProjectionScopes is a flags enum over the same categories.
        if (anchorScope == "body") return filter.HasFlag(ProjectionScopes.Body);
        if (anchorScope.StartsWith("hdr", StringComparison.Ordinal)) return filter.HasFlag(ProjectionScopes.Headers);
        if (anchorScope.StartsWith("ftr", StringComparison.Ordinal)) return filter.HasFlag(ProjectionScopes.Footers);
        if (anchorScope == "fn") return filter.HasFlag(ProjectionScopes.Footnotes);
        if (anchorScope == "en") return filter.HasFlag(ProjectionScopes.Endnotes);
        if (anchorScope == "cmt") return filter.HasFlag(ProjectionScopes.Comments);
        return false;
    }

    private OpenXmlPart? ResolvePart(string partUri) =>
        EnumerateProjectedParts().FirstOrDefault(p => p.Uri.ToString() == partUri)
        ?? RevisionStoryParts().Select(story => story.Part)
            .FirstOrDefault(part => part.Uri.ToString() == partUri);

    private static RunFormatting ExtractFormatting(XElement run, OpenXmlPart? ownerPart)
    {
        var rPr = run.Element(W.rPr);
        string? hyperlinkUrl = null;
        for (var p = run.Parent; p is not null; p = p.Parent)
        {
            if (p.Name == W.hyperlink)
            {
                var rid = (string?)p.Attribute(R.id);
                if (!string.IsNullOrEmpty(rid) && ownerPart is not null)
                {
                    var rel = ownerPart.HyperlinkRelationships.FirstOrDefault(x => x.Id == rid);
                    if (rel is not null) hyperlinkUrl = PackageOpenRepair.TargetText(rel.Uri);
                }
                break;
            }
        }

        return new RunFormatting
        {
            Bold = rPr?.Element(W.b) is not null,
            Italic = rPr?.Element(W.i) is not null,
            Underline = rPr?.Element(W.u) is not null,
            Strike = rPr?.Element(W.strike) is not null,
            Code = string.Equals((string?)rPr?.Element(W.rStyle)?.Attribute(W.val), "Code", StringComparison.Ordinal),
            Color = (string?)rPr?.Element(W.color)?.Attribute(W.val),
            HyperlinkUrl = hyperlinkUrl,
            RunStyle = (string?)rPr?.Element(W.rStyle)?.Attribute(W.val),
        };
    }

    // ─── Tier A: text CRUD ────────────────────────────────────────────────

    public EditResult ReplaceText(string anchorId, string markdownPayload)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        var target = FindAnchor(anchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        if (target.Anchor.Kind is not ("p" or "h" or "li"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"ReplaceText requires a paragraph/heading/list-item anchor; got kind={target.Anchor.Kind}", anchorId);

        var element = target.Resolve(_doc!);
        if (element is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);
        if (_trackedChanges == TrackedChangeMode.RenderInline
            && element.Descendants().Any(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd))
            return EditResult.Fail(EditErrorCode.TrackedOperationUnsupported,
                "tracked whole-paragraph replacement containing bookmark markers is unsupported; use a surgical span replacement or switch recording mode",
                anchorId);
        if (_trackedChanges == TrackedChangeMode.RenderInline
            && FirstUnrecordableInlineContent(new[] { element }) is { } unrecordable)
            return EditResult.Fail(EditErrorCode.IncompatibleElementType,
                $"Tracked whole-paragraph replacement does not support {unrecordable} inside a paragraph; no changes were made.",
                anchorId);
        // Strip a leading auto-number prefix from the payload before parsing. The
        // projector emits "## Fourth The total number…" — auto-number from numPr
        // plus a space separator plus the run text — so an agent that echoes the
        // visible heading back as its replacement payload otherwise gets the
        // prefix applied twice (Word renders the auto-number AND the run text now
        // begins with "Fourth"). See DS091.
        markdownPayload = StripResolvedAutoNumberPrefix(element, markdownPayload);
        markdownPayload = MaybeApplySmartQuotes(markdownPayload);

        var parsed = Internal.MarkdownPayloadParser.Parse(markdownPayload);
        if (!parsed.Success)
            return EditResult.Fail(parsed.Error!.Code, parsed.Error.Message, anchorId);
        // The anchor addresses exactly one block. Truncating a multi-block payload to
        // its first block and reporting success was silent data loss (#570).
        if (parsed.Blocks.Count > 1)
            return EditResult.Fail(EditErrorCode.UnsupportedMarkdownSyntax,
                $"payload parses to {parsed.Blocks.Count} markdown blocks but ReplaceText replaces exactly one; " +
                "join lines with soft breaks (two trailing spaces before the newline), or add blocks with InsertParagraph",
                anchorId);
        if (ValidatePendingHyperlinks(parsed.Blocks.SelectMany(b => b.RunElements), anchorId) is { } linkError)
            return linkError;

        // An UNESCAPED block marker declares block semantics under the projector-symmetric
        // contract (the projector emits literal hashes escaped, as "\#\# x"), so honor it the
        // way InsertParagraph does instead of consuming the marker and applying nothing (#570).
        // A plain payload leaves the paragraph mark untouched, exactly as before.
        var declaredStyle = parsed.Blocks.Count == 1
            ? DeclaredBlockStyleId(parsed.Blocks[0].Kind)
            : null;
        // A list marker on a paragraph that is not yet a list item promotes it, exactly as
        // ApplyListFormat would; on an existing list item the marker is the projection's own
        // spelling echoed back and the numbering is left alone.
        var declaredList = parsed.Blocks.Count == 1
            && parsed.Blocks[0].Kind
                is Internal.ParserBlockKind.BulletItem or Internal.ParserBlockKind.OrderedItem
            && ((int?)element.Element(W.pPr)?.Element(W.numPr)?.Element(W.numId)?.Attribute(W.val) ?? 0) == 0
            && ResolveStyleNumbering(element).numId is null
            ? parsed.Blocks[0]
            : null;
        XElement? oldPPr = null;
        if (declaredStyle is not null || declaredList is not null)
        {
            if (RefuseNestedTrackedParagraphPropertyChange(element, anchorId) is { } pending) return pending;
            if (declaredStyle is not null
                && _trackedChanges == TrackedChangeMode.RenderInline
                && !Internal.StyleFactory.HasParagraphStyle(_doc!, declaredStyle))
                return TrackedStructureUnsupported(
                    $"ReplaceText payload requiring synthesis of style '{declaredStyle}'", anchorId);
        }

        var hyperlinkOwner = Internal.OwnedPartRelationships.FindOwner(_doc!, element);
        var oldHyperlinkIds = element.Descendants(W.hyperlink)
            .Select(h => (string?)h.Attribute(R.id)).Where(id => !string.IsNullOrEmpty(id)).Cast<string>().ToList();

        var replacement = _trackedChanges == TrackedChangeMode.RenderInline ? null
            : new XElement(W.p, parsed.Blocks.Count == 0 ? null : parsed.Blocks[0].RunElements.Select(e => new XElement(e)));
        var retainedControls = replacement is null ? null : RetainedInlineControls(element, replacement);
        if (replacement is not null && retainedControls is null)
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                "Whole-paragraph replacement cannot safely align unchanged content controls; use span edits or the content-control APIs.", anchorId);

        // Snapshot before style synthesis, so undo/rollback restores the styles part too
        // (same ordering as SetParagraphStyle).
        var preOp = TakeSnapshot();
        if (declaredStyle is not null)
        {
            if (!Internal.StyleFactory.EnsureParagraphStyle(_doc!, declaredStyle))
                return EditResult.Fail(EditErrorCode.UnknownStyle, $"style id not found: {declaredStyle}", anchorId);
        }
        if (declaredStyle is not null || declaredList is not null)
            oldPPr = new XElement(element.Element(W.pPr) ?? new XElement(W.pPr));

        // A replacement can drop a note's only reference: an untracked one removes a run that
        // mixes text with the reference, a tracked one un-inserts such a run inside the author's
        // own insertion. Baseline the referenced notes so the orphaned definition goes too.
        var referencedNotesBefore = element.Descendants()
            .Any(d => d.Name == W.footnoteReference || d.Name == W.endnoteReference)
            ? ReferencedNoteIds()
            : ((HashSet<int> Footnotes, HashSet<int> Endnotes)?)null;
        _history.RecordPreOp(preOp);
        try
        {
            if (_trackedChanges == TrackedChangeMode.RenderInline)
            {
                ApplyReplaceTextTracked(element,
                    parsed.Blocks.Count == 0 ? Array.Empty<XElement>() : parsed.Blocks[0].RunElements,
                    NewRevisionStamp());
            }
            else
            {
                ApplyReplaceTextAccept(element, replacement!, retainedControls!);
            }
            var removed = new List<Anchor>();
            if (referencedNotesBefore is { } notesBefore)
                AppendPrunedNoteAnchors(PruneOrphanedNotes(notesBefore), removed, new HashSet<string>(StringComparer.Ordinal));
            if (declaredStyle is not null)
            {
                var pPr = element.Element(W.pPr);
                if (pPr is null) { pPr = new XElement(W.pPr); element.AddFirst(pPr); }
                pPr.Element(W.pStyle)?.Remove();
                pPr.AddFirst(new XElement(W.pStyle, new XAttribute(W.val, declaredStyle)));
                // Same suppressor rule as BuildParagraphFromParsedBlock, so a heading
                // authored through ReplaceText carries the identical paragraph mark (#572).
                if (HeadingNumberingSuppressor(declaredStyle) is { } suppressor)
                    SetPPrChildInOrder(pPr, suppressor);
                if (_trackedChanges == TrackedChangeMode.RenderInline)
                    TrackPropertyMutation(pPr, oldPPr!, W.pPrChange,
                        _revisionAuthor ?? "docxodus", NextTrackedFormatRevisionDate(), W.rPr, W.sectPr);
            }
            if (declaredList is not null)
            {
                AssignPayloadListNumbering(element, declaredList, new PayloadListState(parsed.Blocks)
                {
                    PrecedingNeighbor = element.ElementsBeforeSelf().LastOrDefault(),
                    FollowingNeighbor = element.ElementsAfterSelf().FirstOrDefault(),
                });
                TrackListPropertyMutation(element, oldPPr!, insertedNumPr: true);
            }
            // (only what this payload names: the paragraph may have named a missing style already)
            foreach (var run in parsed.Blocks.SelectMany(b => b.RunElements))
                Internal.StyleFactory.EnsureReferencedStyles(_doc!, run);
            PromoteHyperlinkRelationships(element);
            if (hyperlinkOwner is { } owner)
            {
                foreach (var relationshipId in oldHyperlinkIds)
                    Internal.OwnedPartRelationships.DeleteReferenceRelationshipIfOrphaned(owner.Part, relationshipId, R.id);
                Internal.OwnedPartRelationships.SweepOrphanedImages(owner.Part);
            }

            if (target.Anchor.Scope == "cmt") CommentsVersion++;
            InvalidateProjectionCache();
            // A declared style or list can flip the anchor kind (p → h, p → li); report the
            // fresh identity.
            var updated = declaredStyle is not null || declaredList is not null
                ? AnchorForUnid(target.Unid, target.PartUri) ?? target.Anchor
                : target.Anchor;
            return new EditResult
            {
                Success = true,
                Modified = new[] { updated },
                Removed = removed,
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>
    /// The paragraph style a parsed markdown block explicitly declares — the same mapping
    /// <see cref="BuildParagraphFromParsedBlock"/> writes for InsertParagraph. Null for plain
    /// paragraphs and for list items, whose declaration is numbering rather than a style
    /// (see <see cref="AssignPayloadListNumbering"/>).
    /// </summary>
    private string? DeclaredBlockStyleId(Internal.ParserBlockKind kind) => kind switch
    {
        Internal.ParserBlockKind.Heading1 or Internal.ParserBlockKind.Heading2
            or Internal.ParserBlockKind.Heading3 or Internal.ParserBlockKind.Heading4
            or Internal.ParserBlockKind.Heading5 or Internal.ParserBlockKind.Heading6 =>
            $"Heading{(int)kind - (int)Internal.ParserBlockKind.Heading1 + 1}",
        Internal.ParserBlockKind.Quote => "Quote",
        Internal.ParserBlockKind.Code => Internal.StyleFactory.CodeBlockStyleFor(_doc),
        _ => null,
    };

    public EditResult DeleteBlock(string anchorId)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        var target = FindAnchor(anchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        if (target.Anchor.Kind is not ("p" or "h" or "li" or "tbl" or "fn" or "en" or "cmt"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"DeleteBlock requires a block-level/footnote/endnote/comment anchor; got kind={target.Anchor.Kind}", anchorId);

        var element = target.Resolve(_doc!);
        if (element is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);

        // Word reserves the TYPED footnote/endnote definitions (separator, continuationSeparator,
        // continuationNotice) for page-rendering scaffolding; they carry no user content and
        // removing one corrupts the document. Same predicate the projector filters on, so the two
        // can't drift over which types count as reserved.
        if (target.Anchor.Kind is "fn" or "en" && WmlToMarkdownConverter.IsBoilerplateNote(element))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"cannot delete a Word-reserved {target.Anchor.Kind} of type='{(string?)element.Attribute(W.type)}'",
                anchorId);

        // Use the range deleter for exactly this block so recording includes paragraph
        // marks and table rows, preserves anchors, and shares its pre-mutation guards.
        // fn/en/cmt are definitions in their own parts and retain structural deletion.
        if (_trackedChanges == TrackedChangeMode.RenderInline
            && target.Anchor.Kind is "p" or "h" or "li" or "tbl")
            return DeleteSiblingRangeCore(target, element, element.ElementsAfterSelf().FirstOrDefault());

        if (ValidateBookmarkRemoval(new[] { element }, anchorId) is { } bookmarkError)
            return bookmarkError;

        var hyperlinkOwner = Internal.OwnedPartRelationships.FindOwner(_doc!, element);
        var referencedNotesBefore = ReferencedNoteIds();
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            // For fn/en/cmt: also remove every cross-reference (footnoteReference,
            // endnoteReference, commentReference/RangeStart/RangeEnd) anywhere in
            // the package that points at this definition's id. Otherwise Word
            // renders broken superscript references for the orphaned ids.
            if (target.Anchor.Kind is "fn" or "en" or "cmt")
            {
                var elementId = (string?)element.Attribute(W.id);
                if (!string.IsNullOrEmpty(elementId))
                    RemoveCrossReferences(target.Anchor.Kind, elementId);

                // For comments, also prune Word's threading metadata (commentsExtended /
                // commentsIds entries keyed by the definition paragraphs' w14:paraId) so a
                // removed comment leaves no dangling reply/resolve state. Lives here — not in
                // RemoveComment — so the generic DeleteBlock path gets it too.
                if (target.Anchor.Kind == "cmt")
                {
                    var paraIds = element.Elements(W.p)
                        .Select(p => (string?)p.Attribute(W14.paraId))
                        .Where(pid => !string.IsNullOrEmpty(pid))
                        .Select(pid => pid!)
                        .ToList();
                    Internal.CommentOps.PruneThreadingMetadata(_doc!, paraIds);
                }
            }

            // Collect descendant anchors before removal so the caller knows what's gone.
            var index = AnchorIndex();
            var removed = new List<Anchor> { target.Anchor };
            foreach (var d in element.Descendants())
            {
                var unid = (string?)d.Attribute(PtOpenXml.Unid);
                if (unid is null) continue;
                foreach (var kv in index)
                {
                    if (kv.Value.Unid == unid && kv.Value.Unid != target.Unid)
                        removed.Add(kv.Value.Anchor);
                }
            }
            element.Remove();
            AppendPrunedNoteAnchors(
                PruneOrphanedNotes(referencedNotesBefore),
                removed,
                new HashSet<string>(removed.Select(a => a.Id), StringComparer.Ordinal));
            if (hyperlinkOwner is { } owner)
                SweepOrphanedStoryRelationships(owner.Part);
            if (target.Anchor.Kind == "cmt") CommentsVersion++;
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Removed = removed,
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>
    /// Deletes every top-level block-level element between <paramref name="fromAnchorId"/>
    /// (inclusive) and <paramref name="toAnchorIdExclusive"/> (exclusive) in document order.
    /// Both anchors must be block-level kinds (<c>p</c>, <c>h</c>, <c>li</c>, <c>tbl</c>),
    /// live in the same package part, and share a direct parent (no spanning into table
    /// cells or other nested containers). Records a single undo snapshot so
    /// <see cref="Undo"/> restores the entire range together.
    /// </summary>
    /// <remarks>
    /// In <see cref="TrackedChangeMode.RenderInline"/>, each paragraph in the range has
    /// its runs wrapped in <c>w:del</c> and its paragraph-mark marked deleted via
    /// <c>w:pPr/w:rPr/w:del</c>; each table row gets a <c>w:trPr/w:del</c> marker with
    /// its cell paragraphs wrapped recursively. Anchors stay live (<see cref="EditResult.Modified"/>
    /// instead of <see cref="EditResult.Removed"/>) so callers can re-address the same
    /// blocks before changes are accepted. Block-level <c>w:sdt</c> content controls and
    /// <c>w:customXml</c> wrappers use paired <c>w:customXmlDelRangeStart</c>/<c>End</c>
    /// ranges for their envelopes plus recursively tracked payload blocks (issues #473,
    /// #764). Locked and data-bound controls use the same shape: their metadata — and a
    /// custom-XML wrapper's <c>w:customXmlPr</c> — remains untouched until the revision is
    /// resolved. A paragraph containing run-level <c>w:customXml</c> is rejected with
    /// <see cref="EditErrorCode.IncompatibleElementType"/> before mutation because the
    /// paragraph deleter marks only direct-child runs and would leave that wrapper's text
    /// undeleted. Any other structural fall-through is reported in
    /// <see cref="EditResult.Removed"/> rather than silently disappearing.
    /// </remarks>
    public EditResult DeleteRange(string fromAnchorId, string toAnchorIdExclusive)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);

        var fromTarget = FindAnchor(fromAnchorId);
        if (fromTarget is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"from anchor not found: {fromAnchorId}", fromAnchorId);
        var toTarget = FindAnchor(toAnchorIdExclusive);
        if (toTarget is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"to anchor not found: {toAnchorIdExclusive}", toAnchorIdExclusive);

        // Scope (package-part) check first — different parts can't form a contiguous
        // sibling range under any circumstance, even if the kinds look block-level.
        if (fromTarget.Anchor.Scope != toTarget.Anchor.Scope)
            return EditResult.Fail(EditErrorCode.AnchorsNotAdjacent,
                $"DeleteRange anchors must live in the same package part; from={fromTarget.Anchor.Scope} to={toTarget.Anchor.Scope}",
                fromAnchorId);

        if (fromTarget.Anchor.Kind is not ("p" or "h" or "li" or "tbl"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"DeleteRange requires block-level anchors; from kind={fromTarget.Anchor.Kind}", fromAnchorId);
        if (toTarget.Anchor.Kind is not ("p" or "h" or "li" or "tbl"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"DeleteRange requires block-level anchors; to kind={toTarget.Anchor.Kind}", toAnchorIdExclusive);

        var fromElement = fromTarget.Resolve(_doc!);
        var toElement = toTarget.Resolve(_doc!);
        if (fromElement is null || toElement is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", fromAnchorId);
        if (fromElement.Parent != toElement.Parent)
            return EditResult.Fail(EditErrorCode.AnchorsNotAdjacent,
                "DeleteRange anchors must share a direct parent (no spanning into nested containers)",
                fromAnchorId);

        return DeleteSiblingRangeCore(fromTarget, fromElement, toElement);
    }

    /// <summary>
    /// Deletes a heading and every block-level sibling under it, up to (but not including)
    /// the next heading at the same or higher level. If no such next heading exists, the
    /// section extends to the end of the parent (the heading and everything after it).
    /// </summary>
    /// <param name="headingAnchorId">Anchor id of the heading paragraph (kind must be <c>h</c>).</param>
    /// <remarks>
    /// "Level" is the same notion <see cref="WmlToMarkdownConverter"/> uses for the projection:
    /// <c>Heading1</c> = 1, <c>Heading2</c> = 2, etc.; <c>Title</c> = 1, <c>Subtitle</c> = 2.
    /// Tracked-change mode inherits <see cref="DeleteRange"/>'s behavior via the shared
    /// <c>DeleteSiblingRangeCore</c> helper, including native <c>w:sdt</c>/<c>w:customXml</c>
    /// envelope deletion, anchor accounting, and the pre-mutation refusal of run-level
    /// <c>w:customXml</c>.
    /// </remarks>
    public EditResult DeleteSection(string headingAnchorId)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);

        var headingTarget = FindAnchor(headingAnchorId);
        if (headingTarget is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"heading anchor not found: {headingAnchorId}", headingAnchorId);
        if (headingTarget.Anchor.Kind != "h")
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"DeleteSection requires a heading anchor (kind=h); got kind={headingTarget.Anchor.Kind}",
                headingAnchorId);

        var headingElement = headingTarget.Resolve(_doc!);
        if (headingElement is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "heading element resolved null", headingAnchorId);

        int level = WmlToMarkdownConverter.HeadingLevel(headingElement);

        // Scan forward siblings for the next heading at level <= ours. If none, toElement
        // stays null and DeleteSiblingRangeCore will delete to the end of the parent.
        XElement? toElement = null;
        foreach (var sibling in headingElement.ElementsAfterSelf())
        {
            if (sibling.Name == W.p && WmlToMarkdownConverter.IsHeading(sibling)
                && WmlToMarkdownConverter.HeadingLevel(sibling) <= level)
            {
                toElement = sibling;
                break;
            }
        }

        return DeleteSiblingRangeCore(headingTarget, headingElement, toElement);
    }

    /// <summary>
    /// Shared core for <see cref="DeleteRange"/>, <see cref="DeleteSection"/>, and
    /// tracked <see cref="DeleteBlock"/>.
    /// Takes resolved XElement endpoints — <paramref name="toElementExclusive"/> may be
    /// <c>null</c> to mean "delete to the end of the parent". Records one snapshot and
    /// returns a single <see cref="EditResult"/> aggregating every removed anchor.
    /// </summary>
    private EditResult DeleteSiblingRangeCore(
        AnchorTarget anchorForPatchScope,
        XElement fromElement,
        XElement? toElementExclusive)
    {
        // Walk siblings from `fromElement` forward, accumulating elements to remove.
        var toRemove = new List<XElement>();
        var current = (XElement?)fromElement;
        while (current is not null && current != toElementExclusive)
        {
            toRemove.Add(current);
            current = current.ElementsAfterSelf().FirstOrDefault();
        }
        if (toElementExclusive is not null && current != toElementExclusive)
            return EditResult.Fail(EditErrorCode.InvalidPosition,
                "'to' anchor does not follow 'from' in document order",
                anchorForPatchScope.Anchor.Id);

        bool trackedChanges = _trackedChanges == TrackedChangeMode.RenderInline;
        if (trackedChanges && FirstUnrecordableInlineContent(toRemove) is { } unrecordable)
        {
            return EditResult.Fail(
                EditErrorCode.IncompatibleElementType,
                $"Tracked block deletion does not support {unrecordable} inside a paragraph; no changes were made.",
                anchorForPatchScope.Anchor.Id);
        }

        // A live non-body container must end in a paragraph (the rule InsertTable keeps). When
        // the deletion would leave it empty or ending in a table, record the content deletion
        // without deleting the final pilcrow, so every review engine keeps the same paragraph
        // and formatting rather than synthesizing one or emptying the story entirely.
        XElement? retainedParagraph = null;
        if (trackedChanges && fromElement.Parent is { } parent && parent.Name != W.body
            && toRemove.LastOrDefault(el => el.Name == W.p) is { } lastParagraph)
        {
            var lastSurvivor = parent.Elements().Except(toRemove)
                .LastOrDefault(IsSurvivingParagraphContainerBlock);
            if (lastSurvivor is null || (lastSurvivor.Name == W.tbl && lastSurvivor.IsBefore(lastParagraph)))
                retainedParagraph = lastParagraph;
        }

        // Paragraph markers normally migrate to a surviving following paragraph. Tables,
        // inline controls, and terminal paragraphs instead lose their bookmark endpoints.
        // References inside any selected block are being deleted too, even when its
        // paragraph shell survives, and must not cause a false BookmarkInUse refusal.
        var removedParagraphs = trackedChanges
            ? ParagraphsRemovedOnAcceptance(toRemove, retainedParagraph)
            : new HashSet<XElement>();
        var structuralRoots = trackedChanges
            ? toRemove.Where(el => el.Name != W.p || removedParagraphs.Contains(el))
                .Concat(removedParagraphs.Except(toRemove))
                .Concat(toRemove.Where(el => el.Name == W.p).SelectMany(el =>
                    el.Descendants(W.sdt).Where(IsInlineControl))).ToList()
            : toRemove;
        if (ValidateBookmarkRemoval(structuralRoots, anchorForPatchScope.Anchor.Id, toRemove) is { } bookmarkError)
            return bookmarkError;

        // Content the session author inserted is un-inserted outright rather than marked (see
        // DeleteInlineElementInPlace), which can orphan the notes, hyperlinks and images it
        // carried, so a deletion that removes own content sweeps like a structural removal.
        // A mere own paragraph mark or row mark removes nothing and must not trigger the
        // whole-part sweep that would take unrelated pre-existing orphan relationships with it.
        var author = _revisionAuthor ?? "docxodus";
        bool structurallyRemoves = !trackedChanges || toRemove.Any(el =>
            (el.Name != W.p && el.Name != W.tbl && el.Name != W.sdt && el.Name != W.customXml)
            || (el.Name == W.p && el != retainedParagraph && IsWhollyOwnInsertion(el, author))
            || HasOwnInsertedContent(el, author));
        var hyperlinkOwner = structurallyRemoves
            ? Internal.OwnedPartRelationships.FindOwner(_doc!, fromElement) : null;
        var referencedNotesBefore = structurallyRemoves ? ReferencedNoteIds()
            : ((HashSet<int> Footnotes, HashSet<int> Endnotes)?)null;
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            var index = AnchorIndex();
            if (trackedChanges)
            {
                // Tracked-change path: mark each block with w:del markup rather than
                // removing it. Anchors stay live in the document tree so callers can
                // re-address the same blocks before changes are accepted. Ordinary
                // paragraphs/tables retain DeleteBlock's single top-level-anchor
                // contract. Structured wrappers and every descendant anchor they keep
                // live are reported as Modified. A remaining
                // structural fall-through is a real removal and is reported as such.
                var modified = new List<Anchor>();
                var trackedRemoved = new List<Anchor>();
                var modifiedIds = new HashSet<string>(StringComparer.Ordinal);
                var trackedRemovedIds = new HashSet<string>(StringComparer.Ordinal);
                var stamp = NewRevisionStamp();
                foreach (var el in toRemove)
                {
                    if (el.Name == W.p)
                    {
                        if (el != retainedParagraph && IsWhollyOwnInsertion(el, stamp.Author))
                        {
                            // The author's own pending paragraph, text and pilcrow alike: Word
                            // removes it outright rather than recording a deletion of an
                            // insertion that nobody could reject into anything.
                            CollectAnchors(el, includeDescendants: true, index, anchorForPatchScope, trackedRemoved, trackedRemovedIds);
                            el.Remove();
                            continue;
                        }
                        CollectAnchors(el, includeDescendants: false, index, anchorForPatchScope, modified, modifiedIds);
                        MarkParagraphAsTrackedDeleted(el, stamp, preserveParagraphMark: el == retainedParagraph);
                    }
                    else if (el.Name == W.tbl)
                    {
                        CollectAnchors(el, includeDescendants: false, index, anchorForPatchScope, modified, modifiedIds);
                        MarkTableAsTrackedDeleted(el, stamp);
                    }
                    else if (el.Name == W.sdt || el.Name == W.customXml)
                    {
                        CollectAnchors(el, includeDescendants: true, index, anchorForPatchScope, modified, modifiedIds);
                        MarkStructuredBlockAsTrackedDeleted(el, stamp);
                    }
                    else
                    {
                        CollectAnchors(
                            el,
                            includeDescendants: true,
                            index,
                            anchorForPatchScope,
                            trackedRemoved,
                            trackedRemovedIds);
                        el.Remove();
                    }
                }
                if (referencedNotesBefore is { } before)
                    AppendPrunedNoteAnchors(PruneOrphanedNotes(before), trackedRemoved, trackedRemovedIds);
                if (hyperlinkOwner is { } trackedOwner)
                    SweepOrphanedStoryRelationships(trackedOwner.Part);
                InvalidateProjectionCache(sweepOrphanedImages: structurallyRemoves);
                return new EditResult
                {
                    Success = true,
                    Modified = modified,
                    Removed = trackedRemoved,
                    Patch = PatchFor(anchorForPatchScope),
                };
            }

            var removed = new List<Anchor>();
            var removedIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (var el in toRemove)
            {
                // Collect this element's anchor plus every descendant anchor.
                CollectAnchors(el, includeDescendants: true, index, anchorForPatchScope, removed, removedIds);
                el.Remove();
            }
            AppendPrunedNoteAnchors(PruneOrphanedNotes(referencedNotesBefore!.Value), removed, removedIds);
            if (hyperlinkOwner is { } owner)
                SweepOrphanedStoryRelationships(owner.Part);
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Removed = removed,
                Patch = PatchFor(anchorForPatchScope),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorForPatchScope.Anchor.Id);
        }
    }

    private static void CollectAnchors(
        XElement el,
        bool includeDescendants,
        IReadOnlyDictionary<string, AnchorTarget> index,
        AnchorTarget scope,
        List<Anchor> destination,
        HashSet<string> seenIds)
    {
        var candidates = includeDescendants ? el.DescendantsAndSelf() : new[] { el };
        foreach (var candidate in candidates)
        {
            var unid = (string?)candidate.Attribute(PtOpenXml.Unid);
            if (unid is null) continue;
            // The known target needs no reverse scan. Every other lookup is part-scoped:
            // identical header/footer content can legitimately share the same Unid.
            var anchor = unid == scope.Unid ? scope.Anchor
                : index.Values.FirstOrDefault(target => target.PartUri == scope.PartUri && target.Unid == unid)?.Anchor;
            if (anchor is { } found && seenIds.Add(found.Id))
                destination.Add(found);
        }
    }

    /// <summary>A paragraph whose mark an earlier revision already deletes or moves away.</summary>
    private static bool IsTrackedDeletedParagraph(XElement paragraph) =>
        paragraph.Element(W.pPr)?.Element(W.rPr) is { } mark
        && (mark.Element(W.del) is not null || mark.Element(W.moveFrom) is not null);

    /// <summary>An inline content control: one inside a paragraph's own run content, as opposed
    /// to a block control reached through a text box anchored in that paragraph.</summary>
    private static bool IsInlineControl(XElement sdt) =>
        sdt.Ancestors().TakeWhile(a => a.Name != W.txbxContent).Any(a => a.Name == W.p);

    private static bool IsBlockSibling(XElement element) =>
        element.Name == W.p || element.Name == W.tbl || element.Name == W.sdt
        || element.Name == W.customXml || element.Name == W.altChunk;

    /// <summary>Whether a container child still holds a block once every pending deletion is
    /// accepted: a paragraph whose mark survives, a table with a surviving row, or a wrapper
    /// holding such a block — the removal both review engines perform.</summary>
    private static bool IsSurvivingParagraphContainerBlock(XElement element) =>
        element.Name == W.p ? !IsTrackedDeletedParagraph(element)
        : element.Name == W.tbl ? WordprocessingMLUtil.TableRows(element)
            .Any(row => row.Element(W.trPr)?.Element(W.del) is null)
        : element.Name == W.sdt ? element.Element(W.sdtContent)?.Elements()
            .Any(IsSurvivingParagraphContainerBlock) == true
        : element.Name == W.customXml ? element.Elements().Any(IsSurvivingParagraphContainerBlock)
        : element.Name == W.altChunk;

    /// <summary>Paragraph content the tracked deleter cannot mark: a run-level custom-XML
    /// wrapper (no reversible envelope), a simple field with no result run (nothing for a
    /// <c>w:del</c> to hold), or a subdocument reference. Text-box content rides inside its
    /// anchoring run and is exempt. Returns what to name in the refusal, or null.</summary>
    private static string? UnrecordableInlineContentKind(XElement element)
    {
        var kind = element.Name == W.customXml ? "run-level w:customXml"
            : element.Name == W.fldSimple && !element.Descendants(W.r).Any() ? "an empty w:fldSimple"
            : element.Name == W.subDoc ? "w:subDoc"
            : null;
        return kind is not null
            && element.Ancestors().Any(a => a.Name == W.p)
            && !element.Ancestors().Any(a => a.Name == W.txbxContent)
            ? kind : null;
    }

    /// <summary>The first content under <paramref name="roots"/> a tracked deletion cannot mark,
    /// named for the refusal, or null. Shared by block deletion and whole-paragraph replacement
    /// so both refuse the same shapes before mutating anything.</summary>
    private static string? FirstUnrecordableInlineContent(IEnumerable<XElement> roots) =>
        roots.SelectMany(root => root.DescendantsAndSelf())
            .Select(UnrecordableInlineContentKind)
            .FirstOrDefault(kind => kind is not null);

    /// <summary>
    /// The paragraphs a tracked deletion of <paramref name="range"/> removes outright on
    /// acceptance, whose bookmark endpoints therefore cannot migrate: every paragraph in the
    /// range other than <paramref name="retained"/> whose following block is not a paragraph
    /// that keeps its markers (live, or removed with markers migrating further — through
    /// paragraphs an earlier revision already deleted as well), plus the already-deleted
    /// paragraphs immediately before the range that were migrating into its first paragraph.
    /// One backward pass over the contiguous sibling range.
    /// </summary>
    private static HashSet<XElement> ParagraphsRemovedOnAcceptance(
        IReadOnlyList<XElement> range, XElement? retained)
    {
        var removed = new HashSet<XElement>();
        bool markersSurvive = false;
        for (var next = range[^1].ElementsAfterSelf().FirstOrDefault(IsBlockSibling);
             next is not null && next.Name == W.p;
             next = next.ElementsAfterSelf().FirstOrDefault(IsBlockSibling))
        {
            if (IsTrackedDeletedParagraph(next)) continue;
            markersSurvive = true;
            break;
        }

        var precedingDeleted = range[0].Name == W.p
            ? range[0].ElementsBeforeSelf().Reverse().Where(IsBlockSibling)
                .TakeWhile(sibling => sibling.Name == W.p && IsTrackedDeletedParagraph(sibling))
            : Enumerable.Empty<XElement>();
        foreach (var element in range.Reverse().Concat(precedingDeleted))
        {
            if (element.Name == W.p)
            {
                bool isRemoved = element != retained && !markersSurvive;
                if (isRemoved) removed.Add(element);
                markersSurvive = !isRemoved;
            }
            else if (IsBlockSibling(element)) markersSurvive = false;
        }
        return removed;
    }

    /// <summary>
    /// Strips every cross-reference pointing at the named footnote/endnote/comment id
    /// from every part of the package that can hold one. For footnotes/endnotes that's
    /// just <c>w:footnoteReference</c>/<c>w:endnoteReference</c>; for comments it's the
    /// triple <c>w:commentReference</c> + <c>w:commentRangeStart</c> + <c>w:commentRangeEnd</c>
    /// — leaving any of the three behind makes Word render a broken comment marker.
    /// </summary>
    private void RemoveCrossReferences(string kind, string elementId)
    {
        XName referenceName = kind switch
        {
            "fn" => W.footnoteReference,
            "en" => W.endnoteReference,
            "cmt" => W.commentReference,
            _ => null!,
        };
        if (referenceName is null) return;

        foreach (var part in EnumerateProjectedParts())
        {
            var root = part.GetXDocument().Root;
            if (root is null) continue;
            bool any = false;
            foreach (var refEl in root.Descendants(referenceName)
                .Where(r => (string?)r.Attribute(W.id) == elementId).ToList())
            {
                var parentRun = refEl.Parent;
                refEl.Remove();
                any = true;
                // The reference was the only meaningful child of its <w:r> wrapper:
                // strip the run too so we don't leave behind an empty <w:r> with a
                // FootnoteReference run style (which Word renders as an empty styled
                // span — invisible but untidy and confusing to downstream tooling).
                RemoveEmptyRunIfNeeded(parentRun);
            }
            if (kind == "cmt")
            {
                foreach (var rangeEl in root.Descendants(W.commentRangeStart)
                    .Concat(root.Descendants(W.commentRangeEnd))
                    .Where(r => (string?)r.Attribute(W.id) == elementId).ToList())
                {
                    rangeEl.Remove();
                    any = true;
                }
            }
            if (any) part.PutXDocument();
        }
    }

    /// <summary>
    /// If <paramref name="run"/> is a <c>&lt;w:r&gt;</c> whose only remaining children
    /// are properties (<c>w:rPr</c>) — no text, no breaks, no fields, no other content —
    /// remove the run. Avoids leaving orphaned styled-empty spans after the meaningful
    /// child (a footnote/endnote reference) was stripped.
    /// </summary>
    private static void RemoveEmptyRunIfNeeded(XElement? run)
    {
        if (run is null || run.Name != W.r) return;
        foreach (var child in run.Elements())
        {
            if (child.Name == W.rPr) continue;
            return; // has meaningful content — keep the run
        }
        run.Remove();
    }
}
