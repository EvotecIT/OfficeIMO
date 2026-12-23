using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfMissingFontSelectionTests {
    private const string Missing = "OfficeIMO Not Installed";

    // Word matches a missing font by the classification its font table keeps, and draws an undescribed one with Cambria.
    [Theory]
    [InlineData("020B0503030403020204", "swiss", "Segoe UI")]
    [InlineData("020F0502020204030203", "swiss", "Calibri")]
    [InlineData("02020505000000020003", "roman", "Times New Roman")]
    [InlineData("00000000000000000000", "auto", "Calibri")]
    [InlineData(null, null, "Cambria")]
    public void MissingFontTakesTheInstalledFaceItsDescriptionMatches(string? panose, string? family, string expected) {
        if (!PdfEmbeddedFontFamily.TryFromSystem(expected, out _)) return;
        using WordDocument document = WordDocument.Create();
        if (panose != null) WordPartXml.EditFonts(document, fonts => fonts.Append(new W.Font(
            new W.Panose1Number { Val = panose }, new W.FontCharSet { Val = "00" },
            new W.FontFamily { Val = family switch { "swiss" => W.FontFamilyValues.Swiss, "roman" => W.FontFamilyValues.Roman, _ => W.FontFamilyValues.Auto } }) {
            Name = Missing
        }));
        document.AddParagraph("Sample").EditRun(run => run.RunProperties =
            new W.RunProperties(new W.RunFonts { Ascii = Missing, HighAnsi = Missing }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter =>
            Assert.Contains(expected.Replace(" ", ""), letter.FontName!.Replace(" ", ""), StringComparison.Ordinal));
    }
}
