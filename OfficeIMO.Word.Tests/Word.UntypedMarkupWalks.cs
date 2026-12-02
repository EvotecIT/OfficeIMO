using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// Word markup the package holds untyped (parsed inside an unknown wrapper, or appended untyped) is not part of the
/// document model: paragraphs, tables, sections and header content read as if it weren't there.
/// </summary>
public sealed class WordUntypedMarkupWalks {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string VendorNamespace = "urn:officeimo:tests:vendor";

    [Fact]
    public void AnUntypedRunIsNotProjectedAsTheParagraphsOnlyRun() {
        using var document = WordDocument.Create();
        document.AddParagraph("Visible");
        WordParagraph target = document.AddParagraph();
        target._paragraph.RemoveAllChildren<W.Run>();
        target._paragraph.AppendChild(Untyped("<w:r><w:t>Hidden</w:t></w:r>"));

        Assert.DoesNotContain(document.Paragraphs, paragraph => paragraph.Text.Contains("Hidden"));
        Assert.Equal("Visible", document.Paragraphs[0].Text);
    }

    [Fact]
    public void AnUntypedSectionPropertiesElementDoesNotEndASection() {
        using var document = WordDocument.Create();
        WordParagraph first = document.AddParagraph("First");
        document.AddParagraph("Second");
        document.AddSection();
        document.AddParagraph("Third");
        string[] expected = document.Sections.Select(Texts).ToArray();

        first._paragraph.ParagraphProperties!.AppendChild(Untyped("<w:sectPr/>"));

        Assert.Equal(expected, document.Sections.Select(Texts).ToArray());
    }

    [Fact]
    public void UntypedBodyAndHeaderBlocksAreNotListed() {
        using var document = WordDocument.Create();
        WordParagraph body = document.AddParagraph("Body");
        WordParagraph header = document.PageSetup.Header.AddParagraph("Header");
        document.AddTable(1, 1);
        string table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Hidden</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        string paragraph = "<w:p><w:r><w:t>Hidden</w:t></w:r></w:p>";
        string expected = Blocks(document);

        body._paragraph.Parent!.InsertBefore(Untyped(table), body._paragraph);
        header._paragraph.Parent!.AppendChild(Untyped(paragraph));
        header._paragraph.Parent!.AppendChild(Untyped(table));

        Assert.Equal(expected, Blocks(document));
    }

    [Fact]
    public void AnInlineContentControlInTheBodyIsNotReadAsACoverPage() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Body");
        var gallery = new W.SdtContentDocPartObject(new W.DocPartGallery { Val = "Cover Pages" });
        paragraph._paragraph.Parent!.AppendChild(new W.SdtRun(new W.SdtProperties(gallery), new W.SdtContentRun()));

        WordElement element = Assert.Single(document.Sections[0].Elements);
        Assert.Equal("Body", Assert.IsType<WordParagraph>(element).Text);
    }

    [Fact]
    public void ABlockContentControlInAParagraphIsNotReadAsAnInlineControl() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Body");
        paragraph._paragraph.AppendChild(new W.SdtBlock(new W.SdtProperties(new W.Tag { Val = "block" }), new W.SdtContentBlock()));

        Assert.DoesNotContain(document.Sections[0].Paragraphs, p => p.IsStructuredDocumentTag);
        Assert.Equal("Body", Assert.Single(document.Sections[0].Paragraphs).Text);
    }

    [Theory]
    [InlineData("rPr")]
    [InlineData("pPr")]
    public void AStyleEditsTheFormattingContainerItReads(string container) {
        using var document = WordDocument.Create();
        WordStyle style = document.Styles.AddParagraphStyle("Edited");
        style.Bold = false;
        style.KeepWithNext = false;
        Assert.NotNull(document.AddParagraph("Body")._paragraph);
        ((W.Style)document.Styles["Edited"].Node.SdkElement!).InsertAt(Untyped($"<w:{container}/>"), 0);

        WordStyle reread = document.Styles["Edited"];
        reread.Bold = true;
        reread.KeepWithNext = true;

        Assert.True(reread.Bold);
        Assert.True(reread.KeepWithNext);
    }

    private static string Blocks(WordDocument document) {
        WordHeader header = document.PageSetup.Header;
        return $"{document.Tables.Count} {document.Sections[0].Tables.Count} {header.Tables.Count} {header.Elements.Count} " +
            string.Join("|", header.Paragraphs.Select(paragraph => paragraph.Text));
    }

    private static string Texts(WordSection section) => string.Join("|", section.Paragraphs.Select(paragraph => paragraph.Text));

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
