using System.Xml.Linq;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Which paragraph content that takes no room in the offsets goes to when <see cref="DocxSession.SplitParagraph(string, int)"/>
/// splits right beside it (issue #1958): a note citation, tracked deleted text, a picture, a field that counts no text. The
/// offset names both of its sides, so the split takes a side: with none, or <see cref="DeletedTextSide.Before"/>, that
/// content goes into the new paragraph with the text after it, as before; with <see cref="DeletedTextSide.After"/> it stays
/// at the end of the first paragraph, as Enter right after a footnote's citation keeps it in Word.
/// </summary>
public class DocxSessionSplitSideTests
{
    private const string Date = "2026-05-01T09:00:00Z";

    private static XElement Run(string text) => new(W.r, new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text));

    private static XElement Citation(int id = 1) => new(W.r,
        new XElement(W.rPr, new XElement(W.vertAlign, new XAttribute(W.val, "superscript"))),
        new XElement(W.footnoteReference, new XAttribute(W.id, id)));

    private static XElement Deleted(string text) => new(W.del, new XAttribute(W.id, 9), new XAttribute(W.author, "A"),
        new XAttribute(W.date, Date), new XElement(W.r, new XElement(W.delText, new XAttribute(XNamespace.Xml + "space", "preserve"), text)));

    private static XElement Picture() => new(W.r, new XElement(W.drawing));

    private static XElement FieldChar(string type) => new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, type)));

    private static XElement FieldCode(string code) =>
        new(W.r, new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), code));

    private static XElement Bookmark(XName marker) => marker == W.bookmarkStart
        ? new XElement(marker, new XAttribute(W.id, 10), new XAttribute(W.name, "Rest"))
        : new XElement(marker, new XAttribute(W.id, 10));

    private static (DocxSession Session, string Anchor) Open(TrackedChangeMode tracking, params object[] content)
    {
        var session = new DocxSession(DocxSessionSpanRevisionTests.Build(content),
            new DocxSessionSettings { TrackedChanges = tracking, RevisionAuthor = "Pat" });
        return (session, session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id);
    }

    private static EditResult Split(DocxSession session, string anchor, int offset, DeletedTextSide? side) =>
        side is { } s ? session.SplitParagraph(anchor, offset, s) : session.SplitParagraph(anchor, offset);

    /// <summary>The body's paragraphs in order, each as its text with <c>^n</c> a note citation, <c>▣</c> a picture,
    /// <c>-[…]</c>/<c>+[…]</c> tracked deleted/inserted text, <c>{code|result}</c> a field and <c>⟦</c>/<c>⟧</c> a
    /// bookmark's start and end.</summary>
    private static string[] Paragraphs(DocxSession session) =>
        DocxSessionClonedRevisionTests.Body(session).Elements(W.p).Select(Flat).ToArray();

    private static string Flat(XElement container) => string.Concat(container.Elements().Select(e =>
        e.Name == W.ins ? "+[" + Flat(e) + "]"
        : e.Name == W.del ? "-[" + Flat(e) + "]"
        : e.Name == W.bookmarkStart ? "⟦" : e.Name == W.bookmarkEnd ? "⟧"
        : e.Name == W.r ? string.Concat(e.Elements().Select(c =>
            c.Name == W.t || c.Name == W.delText || c.Name == W.instrText ? c.Value
            : c.Name == W.drawing ? "▣"
            : c.Name == W.footnoteReference ? "^" + (string?)c.Attribute(W.id)
            : c.Name == W.fldChar ? (string?)c.Attribute(W.fldCharType) switch { "begin" => "{", "separate" => "|", _ => "}" }
            : ""))
        : e.Name == W.pPr ? "" : Flat(e)));

    [Theory]
    [InlineData(null, "Keep this.", "^1")]
    [InlineData(DeletedTextSide.Before, "Keep this.", "^1")]
    [InlineData(DeletedTextSide.After, "Keep this.^1", "")]
    public void SplitAtTheEndOfAParagraphEndingInACitation_KeepsItOnTheRequestedSide(DeletedTextSide? side, string first, string second)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, Run("Keep this."), Citation());

        var split = Split(session, p, 10, side);

        Assert.True(split.Success, split.Error?.Message);
        Assert.Equal(new[] { first, second }, Paragraphs(session));
    }

    [Theory]
    [InlineData(null, "Keep this", "^1 rest")]
    [InlineData(DeletedTextSide.After, "Keep this^1", " rest")]
    public void SplitRightAfterACitationMidParagraph_KeepsItWithTheTextBeforeItOnTheAfterSide(DeletedTextSide? side, string first, string second)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, Run("Keep this"), Citation(), Run(" rest"));

        Assert.True(Split(session, p, 9, side).Success);

        Assert.Equal(new[] { first, second }, Paragraphs(session));
    }

    [Fact]
    public void TheAfterSide_KeepsEveryItemAtTheOffset_SeveralCitationsIncluded()
    {
        // Unlike an insertion's side, which cannot name a place between two citations, a split's after side passes them
        // all: an editor asks for it only with the caret after every one of them.
        var (session, p) = Open(TrackedChangeMode.RenderInline,
            Run("Lead"), Citation(1), Citation(2), Deleted(" gone"), Picture(), Run(" rest"));

        Assert.True(session.SplitParagraph(p, 4, DeletedTextSide.After).Success);

        Assert.Equal(new[] { "Lead^1^2-[ gone]▣", " rest" }, Paragraphs(session));
    }

    [Fact]
    public void TheAfterSide_LeavesRangeMarkersPastTheContentWithTheTextAfterIt()
    {
        var (session, p) = Open(TrackedChangeMode.Accept,
            Run("Lead"), Citation(), Bookmark(W.bookmarkStart), Run(" rest"), Bookmark(W.bookmarkEnd));

        Assert.True(session.SplitParagraph(p, 4, DeletedTextSide.After).Success);

        Assert.Equal(new[] { "Lead^1", "⟦ rest⟧" }, Paragraphs(session));
    }

    [Fact]
    public void TheAfterSide_KeepsAFieldThatShowsNothingWhole()
    {
        var (session, p) = Open(TrackedChangeMode.Accept,
            Run("Page "), FieldChar("begin"), FieldCode(" PAGE "), FieldChar("separate"), FieldChar("end"), Run("next"));

        Assert.True(session.SplitParagraph(p, 5, DeletedTextSide.After).Success);

        Assert.Equal(new[] { "Page { PAGE |}", "next" }, Paragraphs(session));
    }

    [Fact]
    public void Control_AFieldThatShowsTextAtTheOffset_GoesWholeWithTheTextAfterIt()
    {
        // Its text takes room, so it is not content beside the offset: the side does not keep its first characters.
        var (session, p) = Open(TrackedChangeMode.Accept,
            Run("See "), FieldChar("begin"), FieldCode(" REF x "), FieldChar("separate"), Run("Clause"), FieldChar("end"), Run(" now"));

        Assert.True(session.SplitParagraph(p, 4, DeletedTextSide.After).Success);

        Assert.Equal(new[] { "See ", "{ REF x |Clause} now" }, Paragraphs(session));
    }

    [Theory]
    [InlineData(null, "", "▣Caption")]
    [InlineData(DeletedTextSide.After, "▣", "Caption")]
    public void APictureSharingARunWithTheTextAfterIt_IsCutFromItOnTheAfterSide(DeletedTextSide? side, string first, string second)
    {
        var (session, p) = Open(TrackedChangeMode.Accept,
            new XElement(W.r, new XElement(W.drawing), new XElement(W.t, "Caption")));

        Assert.True(Split(session, p, 0, side).Success);

        Assert.Equal(new[] { first, second }, Paragraphs(session));
    }

    [Theory]
    [InlineData(null, "Lead▣", "")]
    [InlineData(DeletedTextSide.Before, "Lead", "▣")]
    public void APictureSharingARunWithTheTextBeforeIt_IsCutFromItOnTheBeforeSide(DeletedTextSide? side, string first, string second)
    {
        var (session, p) = Open(TrackedChangeMode.Accept,
            new XElement(W.r, new XElement(W.t, "Lead"), new XElement(W.drawing)));

        Assert.True(Split(session, p, 4, side).Success);

        Assert.Equal(new[] { first, second }, Paragraphs(session));
    }

    [Fact]
    public void Tracked_SplitAfterADeletion_KeepsItAndRejectGivesBackTheParagraph()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, Run("Keep this"), Deleted(" tail"));

        Assert.True(session.SplitParagraph(p, 9, DeletedTextSide.After).Success);
        Assert.Equal(new[] { "Keep this-[ tail]", "" }, Paragraphs(session));

        Assert.True(session.RejectAllRevisions().Success);
        Assert.Equal(new[] { "Keep this tail" }, Paragraphs(session));
    }

    [Fact]
    public void Undo_GivesBackTheParagraphAsItWas()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, Run("Keep this."), Citation());
        var before = DocxSessionClonedRevisionTests.Body(session).ToString();

        Assert.True(session.SplitParagraph(p, 10, DeletedTextSide.After).Success);
        Assert.True(session.Undo());

        Assert.Equal(before, DocxSessionClonedRevisionTests.Body(session).ToString());
    }

    [Fact]
    public void TheAfterSide_OfAMoveSourceWhoseRangeGoesOn_IsRefusedWithoutChanges()
    {
        // Accepting the move deletes everything inside its source range, so the side cannot keep the moved text there.
        var mark = (XName name) => new XElement(name, new XAttribute(W.id, 5), new XAttribute(W.name, "move1"),
            new XAttribute(W.author, "A"), new XAttribute(W.date, Date));
        var moved = new XElement(W.moveFrom, new XAttribute(W.id, 6), new XAttribute(W.author, "A"), new XAttribute(W.date, Date),
            new XElement(W.r, new XElement(W.delText, "old")));
        var (session, p) = Open(TrackedChangeMode.Accept,
            Run("Lead"), mark(W.moveFromRangeStart), moved, Run(" rest"), new XElement(W.moveFromRangeEnd, new XAttribute(W.id, 5)));
        var before = DocxSessionClonedRevisionTests.Body(session).ToString();

        var split = session.SplitParagraph(p, 4, DeletedTextSide.After);

        Assert.False(split.Success);
        Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, split.Error!.Code);
        Assert.Equal(before, DocxSessionClonedRevisionTests.Body(session).ToString());
    }
}
