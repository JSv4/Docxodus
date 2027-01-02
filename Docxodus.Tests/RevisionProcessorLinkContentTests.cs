using System.Linq;
using System.Xml.Linq;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Accepting or rejecting changes drops a link that the changes emptied, and no other. A link that held only an equation, or
/// only text in a <c>w:dir</c> or <c>w:bdo</c> element, was taken for an empty one and dropped with its content, even when no
/// change touched it (issue #2040).
/// </summary>
public class RevisionProcessorLinkContentTests
{
    private const string Equation =
        "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>q</m:t></m:r></m:oMath>";

    private const string EquationParagraph =
        "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>q</m:t></m:r></m:oMath></m:oMathPara>";

    private static string Tracked(string name, string content) =>
        $"<w:{name} w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">{content}</w:{name}>";

    private static string Link(string content) => $"<w:hyperlink w:anchor=\"Terms\">{content}</w:hyperlink>";

    private static WmlDocument Doc(string content) => IrTestDocuments.FromBodyXml(
        $"<w:p><w:r><w:t xml:space=\"preserve\">The rent is </w:t></w:r>{content}</w:p><w:p><w:r><w:t>Signed.</w:t></w:r></w:p>");

    /// <summary>What the document's links hold, or null without one.</summary>
    private static string? Linked(WmlDocument document) =>
        document.MainDocumentPart.Descendants(W.hyperlink).SingleOrDefault()?.Value;

    [Theory]
    [InlineData(Equation)]
    [InlineData(EquationParagraph)]
    [InlineData("<w:bdo w:val=\"rtl\"><w:r><w:t>q</w:t></w:r></w:bdo>")]
    [InlineData("<w:dir w:val=\"rtl\"><w:r><w:t>q</w:t></w:r></w:dir>")]
    public void AcceptAndReject_ALinkNoChangeTouches_KeepItsContent(string content)
    {
        var document = Doc(Link(content) + Tracked("ins", "<w:r><w:t> now</w:t></w:r>"));
        Assert.Equal("q", Linked(RevisionProcessor.AcceptRevisions(document)));
        Assert.Equal("q", Linked(RevisionProcessor.RejectRevisions(document)));
    }

    /// <summary>A link whose content was inserted or deleted goes with it, in the view that loses it.</summary>
    [Theory]
    [InlineData("ins", "q", null)]
    [InlineData("del", null, "q")]
    public void AcceptAndReject_ALinkWhoseEquationWasChanged_DropOnlyAnEmptyOne(string change, string? accepted, string? rejected)
    {
        var document = Doc(Link(Tracked(change, Equation)));
        Assert.Equal(accepted, Linked(RevisionProcessor.AcceptRevisions(document)));
        Assert.Equal(rejected, Linked(RevisionProcessor.RejectRevisions(document)));
    }

    /// <summary>The document of the issue: a paragraph with such a link is added, or removed.</summary>
    [Fact]
    public void Compare_AParagraphWithALinkHoldingOnlyAnEquation_GivesBackBothDocuments()
    {
        var (without, with) = (IrTestDocuments.FromBodyXml("<w:p><w:r><w:t>Signed.</w:t></w:r></w:p>"), Doc(Link(Equation)));
        foreach (var (left, right) in new[] { (without, with), (with, without) })
        {
            var redline = DocxDiff.Compare(left, right);
            Assert.Equal(Linked(right), Linked(RevisionProcessor.AcceptRevisions(redline)));
            Assert.Equal(Linked(left), Linked(RevisionProcessor.RejectRevisions(redline)));
        }
    }
}
