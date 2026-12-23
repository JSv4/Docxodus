using System.Xml.Linq;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Text inserted after a note citation whose paragraph's text was deleted untracked (issue #1958). The deletion leaves
/// the emptied run before the citation; it shows nothing, so it is no content beside the citation, and the after side
/// still passes the citation alone.
/// </summary>
public class DocxSessionCitationAfterEmptiedTextTests
{
    private static XElement Run(string text) => new(W.r, new XElement(W.t, text));

    private static XElement Citation() => new(W.r, new XElement(W.footnoteReference, new XAttribute(W.id, 1)));

    /// <summary>The paragraph's text with <c>^</c> for the citation.</summary>
    private static string Flat(DocxSession session, string anchor) => string.Concat(
        XElement.Parse(session.Raw.GetXml(anchor)).Descendants()
            .Where(e => e.Name == W.t || e.Name == W.footnoteReference)
            .Select(e => e.Name == W.t ? e.Value : "^"));

    private static (DocxSession Session, string Anchor) Open(params object[] content)
    {
        var session = new DocxSession(DocxSessionSpanRevisionTests.Build(content));
        return (session, session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id);
    }

    [Fact]
    public void TextInsertedAfterTheCitation_OnceTheWordBeforeItIsDeleted_GoesAfterIt()
    {
        var (session, p) = Open(Run("Word"), Citation());
        Assert.True(session.ReplaceTextAtSpan(p, 0, 4, "").Success);

        Assert.True(session.ReplaceTextAtSpan(p, 0, 0, "X", DeletedTextSide.After).Success);

        Assert.Equal("^X", Flat(session, p));
    }

    [Fact]
    public void Control_TextInsertedBeforeTheCitation_OnceTheWordBeforeItIsDeleted_GoesBeforeIt()
    {
        var (session, p) = Open(Run("Word"), Citation());
        Assert.True(session.ReplaceTextAtSpan(p, 0, 4, "").Success);

        Assert.True(session.ReplaceTextAtSpan(p, 0, 0, "X", DeletedTextSide.Before).Success);

        Assert.Equal("X^", Flat(session, p));
    }

    [Theory]
    [InlineData("Keep", "gone", 4, DeletedTextSide.After, "Keep^X")]
    [InlineData("gone", "rest", 0, DeletedTextSide.Before, "X^rest")]
    public void TextInsertedBesideTheCitation_OnceTheWordOnItsOtherSideIsDeleted_GoesOnItsSide(
        string before, string after, int offset, DeletedTextSide side, string expected)
    {
        // The emptied run past the citation was taken for content beside it, so the side did not pass the citation.
        var (session, p) = Open(Run(before), Citation(), Run(after));
        Assert.True(session.ReplaceTextAtSpan(p, offset, 4, "").Success);

        Assert.True(session.ReplaceTextAtSpan(p, offset, 0, "X", side).Success);

        Assert.Equal(expected, Flat(session, p));
    }
}
