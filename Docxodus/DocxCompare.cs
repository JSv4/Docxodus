#nullable enable

using System;
using System.Collections.Generic;
using System.Linq;

namespace Docxodus;

/// <summary>
/// The shared front door for DOCX comparison — two-way (<see cref="Compare"/>) and N-way
/// (<see cref="Consolidate"/>). The CLI (<c>tools/redline</c>), the WASM
/// bridge (<c>DocumentComparer</c>), and — transitively — the npm wrappers all route their
/// "compare these two documents → redlined DOCX" call through <see cref="Compare"/>, so the
/// comparison POLICY lives in exactly one place (mirroring the single-owner facade pattern used by
/// <see cref="Internal.DocxDiffOps"/> / <c>HtmlConversionOps</c>).
///
/// <para><b>Front door vs. raw engine.</b> <see cref="DocxDiff.Compare"/> is the engine; this is the
/// product. The difference is the input-revision policy: the front door always compares on the
/// ACCEPTED view, because that is what Word's Compare does. The raw <see cref="DocxDiff"/> API keeps
/// that flag at its opt-in default for callers who want the engine's unopinionated behavior. Calling
/// <see cref="DocxDiff.Compare"/> directly with a fresh <see cref="DocxDiffSettings"/> is therefore
/// NOT equivalent to calling this — see <see cref="ApplyFrontDoorRevisionPolicy"/>.</para>
///
/// <para>N-way consolidation (<see cref="Consolidate"/>) follows the same policy: the base and every
/// reviewer copy are compared on their accepted view (issue #1020). The transports' consolidate ops
/// (<see cref="Internal.DocxDiffOps"/>) route through <see cref="ApplyFrontDoorConsolidatePolicy"/>.</para>
///
/// <para>Before v11.0.0 this type also owned the one <c>WmlComparer</c>-vs-<c>DocxDiff</c> engine
/// branch in the codebase. The legacy engine is gone; what remains is the policy it used to share.</para>
/// </summary>
public static class DocxCompare
{
    /// <summary>
    /// Compare <paramref name="left"/> against <paramref name="right"/> and return the redlined
    /// document, with the front-door input-revision policy applied on top of
    /// <paramref name="settings"/>. Byte-identical inputs follow that policy like any other pair: when
    /// they carry pending tracked changes, the result is their accepted view (issue #1894). When they
    /// carry none, a TRANSITIONAL input comes back as a detached exact clone without reserialization —
    /// a no-op must not rewrite a valid package merely because it passed through the comparison API —
    /// and a STRICT input is normalized to transitional.
    /// </summary>
    /// <param name="left">The earlier / original document.</param>
    /// <param name="right">The later / revised document.</param>
    /// <param name="settings">Comparison settings; <c>null</c> takes <see cref="DocxDiffSettings"/> defaults.</param>
    public static WmlDocument Compare(
        WmlDocument left,
        WmlDocument right,
        DocxDiffSettings? settings = null)
    {
        ArgumentNullException.ThrowIfNull(left);
        ArgumentNullException.ThrowIfNull(right);

        var policy = ApplyFrontDoorRevisionPolicy(settings);
        return ExactNoOpResult(left, right, policy) ?? DocxDiff.Compare(left, right, policy);
    }

    /// <summary>
    /// Consolidate N reviewer copies of <paramref name="baseDocument"/> into one redline, with the
    /// front-door input-revision policy applied on top of <paramref name="settings"/>: the base and
    /// every reviewer copy are compared on their ACCEPTED view, as <see cref="Compare"/> compares two
    /// documents.
    ///
    /// <para>The raw <see cref="DocxDiff.Consolidate"/> already diffs the accepted body, but copies the
    /// parts no reviewer changed — headers, footers, unchanged notes — from the base verbatim, so a base
    /// that carries pending tracked changes there leaks that markup into the redline under its original
    /// author. Accepting every input first makes the whole output describe one accepted starting point.
    /// Word's Combine instead keeps the inputs' revisions; the consolidate renderer cannot carry them
    /// through faithfully, so the front door takes the same accepted-view policy as Compare.
    /// <see cref="DocxDiffSettings.PreserveInputRevisions"/> still wins over the pre-accept, as the
    /// engine documents; for consolidate that only turns the pre-accept off.</para>
    /// </summary>
    /// <param name="baseDocument">The shared original every reviewer edited.</param>
    /// <param name="reviewers">The reviewer copies, each with the author its changes are attributed to.</param>
    /// <param name="settings">Consolidation settings; <c>null</c> takes <see cref="DocxDiffConsolidateSettings"/> defaults.</param>
    public static WmlDocument Consolidate(
        WmlDocument baseDocument,
        IReadOnlyList<DocxDiffReviewer> reviewers,
        DocxDiffConsolidateSettings? settings = null) =>
        DocxDiff.Consolidate(baseDocument, reviewers, ApplyFrontDoorConsolidatePolicy(settings));

    /// <summary>
    /// The front door's redline for an exact same-package comparison, or <c>null</c> when the engine
    /// must run. <paramref name="policy"/> is the caller's settings with the front-door policy already
    /// applied (<see cref="ApplyFrontDoorRevisionPolicy"/>). Shared with the transports' multi-product
    /// front-door calls (<see cref="Internal.DocxDiffOps.CompareFrontDoorProducts"/>), so every front
    /// door returns the same bytes for identical inputs.
    /// </summary>
    internal static WmlDocument? ExactNoOpResult(WmlDocument left, WmlDocument right, DocxDiffSettings policy)
    {
        // An exact same-package comparison has no revisions to produce; return a detached clone so
        // the result remains safe for callers to mutate/save independently of the input. A STRICT
        // package is still normalized to transitional on the way out — Word converts on open no
        // matter what the compare finds, and strict bytes break downstream consumers (LibreOffice
        // renders them poorly, python-docx rejects them). Transitional inputs stay byte-identical.
        if (!HasIdenticalPackageBytes(left, right))
            return null;

        var normalized = StrictOoxmlNormalizer.NormalizeToTransitional(left);
        if (!CanReturnExactNoOp(normalized, policy))
            return null;
        return ReferenceEquals(normalized, left) ? new WmlDocument(left) : normalized;
    }

    /// <summary>Whether two documents are the exact same package bytes, not merely semantically equal.</summary>
    internal static bool HasIdenticalPackageBytes(WmlDocument left, WmlDocument right) =>
        left.DocumentByteArray.AsSpan().SequenceEqual(right.DocumentByteArray);

    /// <summary>
    /// Whether a comparison of <paramref name="document"/> (transitional) with an exact copy of itself can
    /// skip the engine: always, unless <paramref name="policy"/> accepts input revisions and the document
    /// has pending ones to accept. Then the inputs are not a no-op. Returning the copy would keep pending
    /// changes that any other comparison resolves as accepted, so the engine runs and returns the accepted
    /// view, exactly as it does when the two inputs differ (issue #1894).
    ///
    /// <para>Through v10 this additionally refused the shortcut for documents carrying tracked-revision
    /// wrappers inside an Office Math run — schema-invalid markup that <c>WmlComparer</c>'s
    /// preprocessing repaired as a side effect, so routing through the engine was strictly better than
    /// cloning. <see cref="DocxDiff"/> performs no such repair: on that input it returns the source
    /// bytes unchanged, with the same validation error. The guard therefore bought nothing but a full
    /// comparison, and was removed with the engine that motivated it. Preserving that invalid input
    /// rather than silently rewriting it is a decided position, not an oversight — see "Office Math:
    /// revision wrappers nested inside <c>m:r</c>" in <c>docs/ooxml_corner_cases.md</c> (issue #642).
    /// Such a wrapper is still a pending revision, though, so the front door accepts it as it accepts
    /// any other.</para>
    /// </summary>
    internal static bool CanReturnExactNoOp(WmlDocument document, DocxDiffSettings policy) =>
        !DocxDiffSnapshot.AcceptsInputRevisions(policy) || !RevisionProcessor.HasRevisionsToAccept(document);

    /// <summary>
    /// Layer the front-door input-revision policy onto the caller's settings.
    ///
    /// <para>The DIFF runs over the ACCEPTED view. Word's Compare dialog says it outright — "Word will
    /// treat them as accepted" — and its outputs confirm it: text an input had struck through is absent
    /// from the compare result entirely, the surviving text is re-detected as the compare author's own
    /// insertions, and the output collapses to a single revision author. Without the pre-accept,
    /// revision-bearing inputs diff their raw surface and emit whole-document churn.</para>
    ///
    /// <para>Earlier releases ALSO preserved the inputs' own markup here — Word's COMBINE behavior,
    /// decoded from a batch of oracle documents that turned out to be Combine-shaped. Compare is the
    /// operation this surface models, so only the pre-accept flatten runs. Callers who want the inputs'
    /// revisions carried through set <see cref="DocxDiffSettings.PreserveInputRevisions"/>, which wins over
    /// the pre-accept here as on the raw <see cref="DocxDiff"/> API; the <c>redline</c> CLI sets it for
    /// <c>--preserve-input-revisions</c>.</para>
    ///
    /// <para>This is unconditional, exactly as the pre-v11 settings mapping was: it is the front door's
    /// defining behavior, not a default a caller is expected to opt into. A caller who wants the
    /// engine's opt-in defaults should call <see cref="DocxDiff.Compare"/> directly.</para>
    /// </summary>
    internal static DocxDiffSettings ApplyFrontDoorRevisionPolicy(DocxDiffSettings? settings)
    {
        var result = settings is null ? new DocxDiffSettings() : settings.Clone();
        result.PreAcceptInputRevisions = true;
        return result;
    }

    /// <summary>
    /// Whether <see cref="Compare"/> accepts the pending tracked changes in <paramref name="left"/> and
    /// <paramref name="right"/> before it compares them. It does, unless
    /// <see cref="DocxDiffSettings.PreserveInputRevisions"/> is set or the inputs are the same package,
    /// which the exact no-op returns as it came. The <c>redline</c> CLI asks this to tell its user when
    /// an input's pending changes were accepted.
    /// </summary>
    internal static bool PreAcceptsInputRevisions(WmlDocument left, WmlDocument right, DocxDiffSettings? settings) =>
        settings?.PreserveInputRevisions != true && !CanReturnExactNoOp(left, right);

    /// <summary>
    /// Layer the front-door input-revision policy (<see cref="ApplyFrontDoorRevisionPolicy"/>)
    /// onto N-way consolidation settings. Returns a new settings object; the caller's is not modified. A
    /// <c>null</c> <see cref="DocxDiffConsolidateSettings.Diff"/> is passed through for the engine to reject,
    /// exactly as the raw <see cref="DocxDiff.Consolidate"/> rejects it.
    /// </summary>
    internal static DocxDiffConsolidateSettings ApplyFrontDoorConsolidatePolicy(DocxDiffConsolidateSettings? settings)
    {
        if (settings is null)
            return new DocxDiffConsolidateSettings { Diff = ApplyFrontDoorRevisionPolicy(null) };

        return new DocxDiffConsolidateSettings
        {
            Diff = settings.Diff is null ? null! : ApplyFrontDoorRevisionPolicy(settings.Diff),
            ConflictResolution = settings.ConflictResolution,
        };
    }
}
