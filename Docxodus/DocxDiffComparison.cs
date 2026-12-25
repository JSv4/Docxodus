#nullable enable

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Docxodus.Internal;
using Docxodus.Ir;
using Docxodus.Ir.Diff;
using Docxodus.Verification;

namespace Docxodus;

/// <summary>
/// A memoized comparison of one document pair (issue #594): the expensive alignment work —
/// input normalization, the IR reads, and the edit-script build — runs at most once, and every
/// data product (<see cref="ToRedline"/>, <see cref="GetRevisions"/>,
/// <see cref="GetEditScriptJson"/>, <see cref="GetSemanticChanges"/>) is served from that single
/// pass. Created by <see cref="DocxDiff.CreateComparison"/>; the stateless
/// <see cref="DocxDiff"/> statics delegate to a single-use instance, so each product here is
/// exactly what the corresponding static returns for the same inputs and settings.
/// </summary>
/// <remarks>
/// <para><b>Snapshot semantics.</b> The comparison captures the two <see cref="WmlDocument"/>
/// instances at creation; every product observes that one consistent snapshot, unlike three
/// sequential stateless calls, which could in principle observe different bytes if the caller
/// swaps inputs in between.</para>
/// <para><b>Laziness.</b> Nothing is computed at creation. Each product materializes on first
/// request and is cached — repeated calls return the same instance. Compatibility preflight
/// (<see cref="DocxDiffSettings.OnCompatibilityWarning"/>/
/// <see cref="DocxDiffSettings.ThrowOnCompatibilityWarning"/>) therefore fires on the first
/// product call, exactly as it fires inside each stateless static.</para>
/// <para><b>Semantic products.</b> With no explicit options, the comparison's own
/// <see cref="DocxDiffSettings"/> flow into the semantic pass (as
/// <see cref="SemanticDiffOptions.DiffSettings"/>) and the result is memoized. Passing explicit
/// <see cref="SemanticDiffOptions"/> bypasses the memo and runs the semantic pipeline with those
/// options verbatim. The semantic pipeline keeps its own package-preflighted read, so it shares the
/// snapshot but not the IR pass.</para>
/// <para><b>Memory.</b> The instance retains the input packages and every materialized product
/// for its lifetime; scope it to the pipeline run that needs the products. What it retains includes
/// the two IR snapshots, once a product has forced them. Those are read with provenance retained, so
/// that the markup renderer can clone source elements out of them rather than re-reading both
/// documents — which means they pin the parsed <c>XDocument</c> of every story on both sides, not
/// only the IR values. That is the price of reading each input once instead of four times: bounded
/// by the inputs, but not small, and one more reason not to hold a comparison beyond the run that
/// uses it.</para>
/// <para><b>Thread-safety.</b> All memoization is <see cref="LazyThreadSafetyMode.ExecutionAndPublication"/>;
/// concurrent product calls are safe.</para>
/// </remarks>
public sealed class DocxDiffComparison
{
    private readonly DocxDiffSnapshot _left;
    private readonly DocxDiffSnapshot _right;
    private readonly WmlDocument _originalLeft;
    private readonly WmlDocument _originalRight;
    private readonly DocxDiffSettings _settings;

    private readonly Lazy<(WmlDocument Left, WmlDocument Right)> _preflighted;
    private readonly Lazy<(IrDocument Left, IrDocument Right)> _ir;
    private readonly Lazy<IrBlockAlignment> _alignment;
    private readonly Lazy<IrPreservedSources?> _preservedSources;
    private readonly Lazy<IrEditScript> _markupBuild;
    private readonly Lazy<(IrEditScript Data, IrEditScript? Markup)> _scripts;
    private readonly Lazy<WmlDocument> _redline;
    private readonly Lazy<IReadOnlyList<DocxDiffRevision>> _revisions;
    private readonly Lazy<string> _editScriptJson;
    private readonly Lazy<SemanticChangeSet> _semanticChanges;
    private readonly Lazy<string> _semanticChangesJson;

    internal DocxDiffComparison(WmlDocument left, WmlDocument right, DocxDiffSettings? settings)
        : this(
            new DocxDiffSnapshot(left, DocxDiffSnapshot.AcceptsInputRevisions(settings ?? new DocxDiffSettings())),
            new DocxDiffSnapshot(right, DocxDiffSnapshot.AcceptsInputRevisions(settings ?? new DocxDiffSettings())),
            settings)
    {
    }

    internal DocxDiffComparison(DocxDiffSnapshot left, DocxDiffSnapshot right, DocxDiffSettings? settings)
    {
        _left = left;
        _right = right;
        _originalLeft = left.Document;
        _originalRight = right.Document;
        _settings = settings ?? new DocxDiffSettings();

        // PreAccept re-reads and can rewrite the whole package (strict-namespace normalization,
        // mc:AlternateContent resolution, optional accept-flatten). The two sides never look at each
        // other, so they run concurrently where the runtime has threads (see ParallelWork); the
        // preflight that DOES span both runs after the join.
        _preflighted = new(() =>
        {
            var (preLeft, preRight) = ParallelWork.Pair(
                () => _left.PreAccepted,
                () => _right.PreAccepted);
            DocxDiff.PreflightCompatibility(_settings, preLeft, preRight);
            if (_settings.UntrackedFormattingSource == DocxDiffFormattingSource.Revised)
                preLeft = UntrackedFormatting.TakeFrom(preLeft, preRight);
            return (preLeft, BookmarkIds.AlignIds(preLeft, CommentOps.AlignIds(preLeft, new[] { preRight }))[0]);
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        // One read per aligned side serves every product, including the markup renderer's clone-from-provenance
        // pass — hence DocxDiff.RenderReadOpts (RetainSources ON) rather than DocxDiff.ReadOpts. Provenance
        // is equality-neutral (see IrProvenance), so this snapshot is node-for-node value-equal to the
        // retention-off one and the edit script built over it is unchanged; what it buys is the renderer's
        // two full re-reads of these same documents, which on a heavyweight document dominate the compare.
        // The two sides are independent pure reads, so they run concurrently.
        // The joint preflight is forced first so it still fires on the first product call even when
        // both sides arrive already read: a reused snapshot must not turn a caller's
        // OnCompatibilityWarning subscription into silence.
        _ir = new(() =>
        {
            // A side the preflight had to change is read again; an unchanged one keeps its snapshot's read.
            static IrDocument Read(DocxDiffSnapshot side, WmlDocument document) => ReferenceEquals(document, side.PreAccepted)
                ? side.Ir : IrReader.Read(document, DocxDiff.RenderReadOpts);
            var (leftDocument, rightDocument) = _preflighted.Value;
            return ParallelWork.Pair(() => Read(_left, leftDocument), () => Read(_right, rightDocument));
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        // One block alignment serves every script: the aligner never reads CrossParagraphTokenDiff, the one
        // setting in which the data and markup builds differ.
        _alignment = new(() =>
        {
            var (irLeft, irRight) = _ir.Value;
            return IrBlockAligner.Align(irLeft, irRight, DataSettings());
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        // With the inputs' own revisions kept, the redline replaces whole each kept block whose revision holds
        // tracked changes; the header and footer section map counts both copies of such a block's section break
        // (issue #1809).
        _preservedSources = new(() =>
        {
            if (!_settings.PreserveInputRevisions)
                return null;
            var (left, right) = _preflighted.Value;
            var (irLeft, irRight) = _ir.Value;
            return IrPreservedSources.Read(irLeft, irRight, left, right);
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        // The fused MARKUP build, before relocation pairing (only built when the redline fuses runs).
        _markupBuild = new(() =>
        {
            var (irLeft, irRight) = _ir.Value;
            return IrEditScriptBuilder.Build(irLeft, irRight, IrSettings(), alignment: _alignment.Value);
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        // The DATA script (CrossParagraphTokenDiff forced off, exactly as GetRevisions and GetEditScriptJson
        // force it — it is a markup-only refinement), and, when the redline fuses runs and pairing touches
        // the body, the markup script paired jointly with it (issue #930): a relocation half inside a fused
        // paragraph pairs only where the run can draw it, so both surfaces report the same moves. When no
        // relocation touches a body paragraph, no fused paragraph can be part of one (only body paragraphs
        // fuse, and a candidate that paired nothing unconstrained pairs nothing constrained), so the markup
        // script pairs on its own, as before, and only when the redline is asked for.
        _scripts = new(() =>
        {
            var diff = DataSettings();
            var (irLeft, irRight) = _ir.Value;
            var script = IrEditScriptBuilder.Build(irLeft, irRight, diff, alignment: _alignment.Value);
            var paired = IrRelocationPairer.Apply(script, irLeft, irRight, diff);
            if (!_settings.CrossParagraphTokenDiff)
            {
                paired = FinalizeStories(paired, diff);
                return (paired, paired);
            }
            if (!IrRelocationPairer.TouchesBody(paired))
                return (FinalizeStories(paired, diff), null);
            var (data, markup) = IrRelocationPairer.ApplyToBoth(script, _markupBuild.Value, irLeft, irRight, diff);
            return (FinalizeStories(data, diff), FinalizeStories(markup, IrSettings()));
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        _redline = new(BuildRedline, LazyThreadSafetyMode.ExecutionAndPublication);

        _revisions = new(() =>
        {
            // Byte-identical packages have nothing to report, and proving that by running the whole
            // pipeline costs as much as a real comparison. This is the same guard ToRedline uses, for
            // the same reason and with the same exception: an explicit accept-all request rewrites the
            // input even when the two sides match, so it is not a no-op. Note the edit script has no
            // equivalent shortcut — its all-Equal operations are the answer callers asked for.
            //
            // The shortcut skips the WORK, never the compatibility preflight. That preflight is a
            // property of the inputs, not of whether they differ: a caller who asked to be told about
            // an under-tested construct is asking about THIS document, and gets the same answer
            // whether or not the other side happens to be byte-identical. ToRedline's identical-bytes
            // path runs it for exactly that reason, and this class documents the preflight as firing
            // on the first product call; dropping it here would silently make GetRevisions the one
            // product that never warns.
            if (DocxCompare.HasIdenticalPackageBytes(_originalLeft, _originalRight) &&
                !(_settings.PreAcceptInputRevisions && !_settings.PreserveInputRevisions))
            {
                RunGatedPreflight();
                return Array.Empty<DocxDiffRevision>();
            }

            var diff = IrSettings() with { CrossParagraphTokenDiff = false };
            var (irLeft, irRight) = _ir.Value;
            return IrRevisionRenderer.Render(_scripts.Value.Data, irLeft, irRight, diff)
                .Select(DocxDiffRevision.FromIr).ToList();
        }, LazyThreadSafetyMode.ExecutionAndPublication);

        _editScriptJson = new(
            () => IrEditScriptJson.Write(_scripts.Value.Data),
            LazyThreadSafetyMode.ExecutionAndPublication);

        _semanticChanges = new(
            () => SemanticDiff.Compare(_originalLeft, _originalRight, DefaultSemanticOptions()),
            LazyThreadSafetyMode.ExecutionAndPublication);

        _semanticChangesJson = new(
            () => _semanticChanges.Value.ToJson(indented: true),
            LazyThreadSafetyMode.ExecutionAndPublication);
    }

    /// <summary>
    /// The native tracked-changes redline — what <see cref="DocxDiff.Compare"/> returns for the
    /// same inputs and settings, memoized. Repeated calls return the same instance.
    /// </summary>
    public WmlDocument ToRedline() => _redline.Value;

    /// <summary>
    /// The consumer revision list — what <see cref="DocxDiff.GetRevisions"/> returns for the same
    /// inputs and settings, memoized. Repeated calls return the same list instance.
    /// </summary>
    public IReadOnlyList<DocxDiffRevision> GetRevisions() => _revisions.Value;

    /// <summary>
    /// The edit script as JSON — what <see cref="DocxDiff.GetEditScriptJson"/> returns for the
    /// same inputs and settings, memoized.
    /// </summary>
    public string GetEditScriptJson() => _editScriptJson.Value;

    /// <summary>
    /// The semantic change set. With <paramref name="options"/> null, the comparison's own
    /// settings flow into the pass and the result is memoized; explicit options run the semantic
    /// pipeline with those options verbatim (unmemoized).
    /// </summary>
    public SemanticChangeSet GetSemanticChanges(SemanticDiffOptions? options = null) =>
        options is null
            ? _semanticChanges.Value
            : SemanticDiff.Compare(_originalLeft, _originalRight, options);

    /// <summary>
    /// JSON counterpart of <see cref="GetSemanticChanges"/>. The default (no options, indented)
    /// is memoized; any other shape serializes from the corresponding change set.
    /// </summary>
    public string GetSemanticChangesJson(SemanticDiffOptions? options = null, bool indented = true) =>
        options is null
            ? indented ? _semanticChangesJson.Value : _semanticChanges.Value.ToJson(indented: false)
            : SemanticDiff.Compare(_originalLeft, _originalRight, options).ToJson(indented);

    private SemanticDiffOptions DefaultSemanticOptions() => new() { DiffSettings = _settings };

    /// <summary>Replicates <see cref="DocxDiff.Compare"/>'s exact structure, product-shared:
    /// both identical-bytes fast paths (including the gated preflight on the first), then the
    /// markup render — reusing the memoized data script when the fused and data settings agree.</summary>
    private WmlDocument BuildRedline()
    {
        var s = _settings;
        // Exact identity is a no-op even for revision-bearing packages; an explicit accept-all
        // request is the exception. A STRICT no-op still normalizes to transitional on the way out
        // (Word converts on open no matter what the compare finds); transitional inputs stay
        // byte-identical.
        if (DocxCompare.HasIdenticalPackageBytes(_originalLeft, _originalRight) &&
            !(s.PreAcceptInputRevisions && !s.PreserveInputRevisions))
        {
            RunGatedPreflight();
            var normalized = StrictOoxmlNormalizer.NormalizeToTransitional(_originalLeft);
            return ReferenceEquals(normalized, _originalLeft) ? new WmlDocument(_originalLeft) : normalized;
        }

        var (left, right) = _preflighted.Value;
        if (DocxCompare.HasIdenticalPackageBytes(left, right))
            return new WmlDocument(left);

        var diff = IrSettings();
        var (irLeft, irRight) = _ir.Value;
        // Without a cross-paragraph run the markup build has no fused paragraph, so pairing it on its own is
        // exactly the joint pairing — and skips building the data script for a redline-only caller.
        IrEditScript script;
        if (!diff.CrossParagraphTokenDiff)
            script = _scripts.Value.Data;
        else if (!_markupBuild.Value.Operations.Any(op => op.Kind == IrEditOpKind.CrossParagraphRunBlock))
            script = FinalizeStories(IrRelocationPairer.Apply(_markupBuild.Value, irLeft, irRight, diff), diff);
        else
            script = _scripts.Value.Markup ?? FinalizeStories(IrRelocationPairer.Apply(_markupBuild.Value, irLeft, irRight, diff), diff);
        return IrMarkupRenderer.Render(script, left, right, diff, irLeft, irRight, _preservedSources.Value);
    }

    // Only two-way comparisons track field instructions in place.
    private IrDiffSettings IrSettings() => _settings.ToIrDiffSettings() with { DrawFieldCodeChangesInPlace = true };

    private IrDiffSettings DataSettings() => IrSettings() with { CrossParagraphTokenDiff = false };

    private IrEditScript FinalizeStories(IrEditScript script, IrDiffSettings settings)
    {
        if (!settings.CompareHeadersFooters) return script;
        var (left, right) = _ir.Value;
        return IrEditScriptBuilder.FinalizeHeaderFooterOps(script, left, right, settings, _preservedSources.Value?.ReplacementAnchors);
    }

    /// <summary>
    /// The compatibility preflight a product's identical-bytes shortcut still owes its caller, run
    /// only when the caller actually asked for it. Both shortcuts (<see cref="BuildRedline"/> and the
    /// revision list) route through here so they cannot drift apart again: the pre-accept pair is
    /// built the same way <c>_preflighted</c> builds it, but nothing else on the shortcut path needs
    /// those documents, so they are not memoized.
    /// </summary>
    private void RunGatedPreflight()
    {
        var s = _settings;
        if (s.OnCompatibilityWarning == null && !s.ThrowOnCompatibilityWarning)
            return;
        var preflightLeft = DocxDiff.PreAccept(s, _originalLeft);
        var preflightRight = DocxDiff.PreAccept(s, _originalRight);
        DocxDiff.PreflightCompatibility(s, preflightLeft, preflightRight);
    }

}
