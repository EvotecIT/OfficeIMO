using System.IO.Compression;
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

/// <summary>
/// Content from other producers that does not fit its frame (indents wider than the column, drawings
/// taller than the page, floats that leave no room for text, repeated names) still converts, and a main
/// story past the paragraph limit is refused before conversion starts.
/// </summary>
public partial class Word {
    private const string ImportedFramesPage = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_IndentsWiderThanTheColumnStillDrawTheText(bool bordered) {
        string borders = bordered
            ? "<w:pBdr><w:left w:val=\"single\" w:sz=\"4\" w:space=\"20\" w:color=\"000000\"/><w:right w:val=\"single\" w:sz=\"4\" w:space=\"20\" w:color=\"000000\"/></w:pBdr>"
            : string.Empty;
        string body = "<w:p><w:pPr>" + borders + "<w:ind w:left=\"6000\" w:right=\"6000\" w:firstLine=\"2000\"/></w:pPr>" +
            "<w:r><w:t>Squeezed</w:t></w:r></w:p>" + ImportedLayoutParagraph("After");

        using PdfPigDocument pdf = ConvertImportedLayoutDocument(body, ImportedFramesPage);

        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("After", text);
        // "After" contributes one matching letter, its "e"; every letter of the squeezed word must still be drawn.
        Assert.True(pdf.GetPages().SelectMany(page => page.Letters).Count(letter => "Squeezed".Contains(letter.Value)) >= "Squeezed".Length + 1);
    }

    [Fact]
    public void SaveAsPdf_SymbolFontInAnotherRunFontSlotDrawsTheCharacterItStandsFor() {
        string cell = "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Symbol\"/></w:rPr>" +
            "<w:t></w:t></w:r></w:p>";
        string body = "<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>" +
            cell + "</w:tc></w:tr></w:tbl>" + ImportedLayoutParagraph("After");

        using PdfPigDocument pdf = ConvertImportedLayoutDocument(body, ImportedFramesPage);

        string text = pdf.GetPage(1).Text;
        Assert.Contains("μ", text);
        Assert.DoesNotContain("", text);
    }

    [Fact]
    public void SaveAsPdf_RepeatedBookmarkNamesConvert() {
        string body =
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"Target\"/><w:r><w:t>First</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"2\" w:name=\"Target\"/><w:r><w:t>Second</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:p>";

        using PdfPigDocument pdf = ConvertImportedLayoutDocument(body, ImportedFramesPage);

        string text = pdf.GetPage(1).Text;
        Assert.Contains("First", text);
        Assert.Contains("Second", text);
    }

    [Fact]
    public void SaveAsPdf_DatePickersSharingATagBecomeSeparateFields() {
        static string DatePicker(int id, string value) =>
            "<w:p><w:sdt><w:sdtPr><w:tag w:val=\"Due\"/><w:id w:val=\"" + id + "\"/><w:date><w:dateFormat w:val=\"yyyy-MM-dd\"/></w:date></w:sdtPr>" +
            "<w:sdtContent><w:r><w:t>" + value + "</w:t></w:r></w:sdtContent></w:sdt></w:p>";

        using PdfPigDocument pdf = ConvertImportedLayoutDocument(DatePicker(10, "2026-01-01") + DatePicker(11, "2026-02-01"), ImportedFramesPage);

        Assert.True(pdf.TryGetForm(out UglyToad.PdfPig.AcroForms.AcroForm? form));
        string[] names = form!.Fields.Select(field => field.Information.PartialName ?? string.Empty).ToArray();
        Assert.Equal(2, names.Length);
        Assert.Equal(2, names.Distinct(StringComparer.Ordinal).Count());
    }

    [Fact]
    public void SaveAsPdf_DrawingTallerThanThePageIsScaledToThePage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Before");
        document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(2000), new WordShapeOptions { FillColor = OfficeColor.Black, Vml = true });
        document.AddParagraph("After");

        string text = ConvertImportedFramesText(document);
        Assert.Contains("Before", text);
        Assert.Contains("After", text);
    }

    [Fact]
    public void SaveAsPdf_WrappedPictureTallerThanThePageLeavesTheTextOnThePage() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Beside");
        using var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(1, 4));
        paragraph.AddImage(image, OfficeLength.Points(500), OfficeLength.Points(900), new WordImageOptions { FileName = "tall.png", Wrapping = WordTextWrapping.Square });
        document.AddParagraph("After");

        string text = ConvertImportedFramesText(document);
        Assert.Contains("Beside", text);
        Assert.Contains("After", text);
    }

    [Fact]
    public void SaveAsPdf_MainStoryPastTheParagraphLimitIsRefusedAndNamesTheLimit() {
        using WordDocument document = WordDocument.Create();
        for (int i = 0; i < 5; i++) document.AddParagraph("Paragraph " + i);

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            document.ToPdf(new WordPdfExportOptions { MaxParagraphs = 4 }));
        Assert.Contains(nameof(WordPdfExportOptions.MaxParagraphs), exception.Message, StringComparison.Ordinal);

        Assert.Contains("Paragraph 4", ConvertImportedFramesText(document, maxParagraphs: 5));
    }

    private static string ConvertImportedFramesText(WordDocument document, int? maxParagraphs = null) {
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, MaxParagraphs = maxParagraphs ?? WordPdfExportOptions.DefaultMaxParagraphs })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return string.Concat(pdf.GetPages().Select(page => page.Text));
    }
}
