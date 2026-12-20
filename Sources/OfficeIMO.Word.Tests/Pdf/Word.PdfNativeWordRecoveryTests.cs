using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Word;
using Xunit;
using OfficeWordDocument = OfficeIMO.Word.WordDocument;

namespace OfficeIMO.Tests;

/// <summary>Compares documents recovered from PDFs that Microsoft Word exported with the Word files they came from.</summary>
public sealed class WordPdfNativeRecoveryTests {
    [Theory]
    [InlineData("body-auto-after-spacing", false)]
    [InlineData("richnote-two-notes-one-page", true)]
    [InlineData("richnote-long-rich-continuation", true)]
    public void NativeWordExportRecoversParagraphsRunningTextAndFootnotes(string name, bool hasRunningText) {
        string root = Path.Combine(AppContext.BaseDirectory, "Documents", "WordPageFootnotes");
        using WordprocessingDocument original = WordprocessingDocument.Open(Path.Combine(root, name + ".docx"), false);
        using PdfDocument pdf = PdfDocument.Load(Path.Combine(root, name + ".microsoft-word.pdf"));
        using OfficeWordDocument imported = pdf.ToWord();
        using WordprocessingDocument recovered = WordprocessingDocument.Open(new MemoryStream(imported.ToBytes()), false);

        Assert.Equal(Paragraphs(original.MainDocumentPart!.Document!.Body!), Paragraphs(recovered.MainDocumentPart!.Document!.Body!));
        Assert.Equal(Notes(original), Notes(recovered));
        Assert.Equal(
            original.MainDocumentPart!.Document!.Descendants<FootnoteReference>().Count(),
            recovered.MainDocumentPart!.Document!.Descendants<FootnoteReference>().Count());
        Assert.Equal(hasRunningText, recovered.MainDocumentPart!.HeaderParts.Any() || recovered.MainDocumentPart!.FooterParts.Any());
        Assert.Empty(new OpenXmlValidator().Validate(recovered));
    }

    [Fact]
    public void HeaderAndFooterImportCanBeTurnedOff() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "WordPageFootnotes", "richnote-two-notes-one-page.microsoft-word.pdf");
        using PdfDocument pdf = PdfDocument.Load(source);
        using OfficeWordDocument imported = pdf.ToWord(new PdfWordExportOptions { ImportHeadersAndFooters = false });
        using WordprocessingDocument recovered = WordprocessingDocument.Open(new MemoryStream(imported.ToBytes()), false);

        Assert.Empty(recovered.MainDocumentPart!.HeaderParts);
        Assert.Empty(recovered.MainDocumentPart!.FooterParts);
    }

    private static string[] Notes(WordprocessingDocument document) =>
        document.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>()
            .Where(static note => note.Type == null || note.Type.Value == FootnoteEndnoteValues.Normal)
            .Select(static note => string.Join("|", Paragraphs(note)))
            .ToArray();

    private static string[] Paragraphs(OpenXmlElement container) => container.Descendants<Paragraph>()
        .Select(static paragraph => string.Join(" ", string.Concat(paragraph.Descendants<Text>().Select(static text => text.Text))
            .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)))
        .Where(static text => text.Length > 0)
        .ToArray();
}
