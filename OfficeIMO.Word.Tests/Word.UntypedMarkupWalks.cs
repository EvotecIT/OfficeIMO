using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// Markup in places Word doesn't put it (an inline control in the body, a block control in a paragraph, style containers
/// out of order) is read where it is, not where it would usually be.
/// </summary>
public sealed class WordUntypedMarkupWalks {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string VendorNamespace = "urn:officeimo:tests:vendor";

    [Theory]
    [InlineData("rPr")]
    [InlineData("pPr")]
    public void AStyleEditsTheFormattingContainerItReads(string container) {
        using var document = WordDocument.Create();
        WordStyle style = document.Styles.AddParagraphStyle("Edited");
        style.Bold = false;
        style.KeepWithNext = false;
        Assert.NotNull(document.AddParagraph("Body").Xml());
        WordPartXml.EditStyles(document, styles => styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Edited")
            .InsertAt(Untyped($"<w:{container}/>"), 0));

        WordStyle reread = document.Styles["Edited"];
        reread.Bold = true;
        reread.KeepWithNext = true;

        Assert.True(reread.Bold);
        Assert.True(reread.KeepWithNext);
    }

    // Word markup parsed inside an unknown wrapper stays untyped; detached, it keeps that.
    private static OpenXmlElement Untyped(string markup) {
        var wrapper = new OpenXmlUnknownElement("x", "wrapper", VendorNamespace) {
            InnerXml = $"<x:group xmlns:x=\"{VendorNamespace}\" xmlns:w=\"{WordNamespace}\">{markup}</x:group>"
        };
        OpenXmlElement element = wrapper.FirstChild!.FirstChild!;
        element.Remove();
        return element;
    }
}
