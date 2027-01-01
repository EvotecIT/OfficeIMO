using System.IO.Compression;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    /// <summary>An equation is hidden like text: by its runs, their character style or the paragraph's style, which leaves visible text alone.</summary>
    [Fact]
    public void SaveAsPdf_HiddenEquationsAreNotDrawn() {
        static string Equation(string digits, string properties) => "<m:oMath><m:r><w:rPr>" + properties + "</w:rPr><m:t>" + digits + "</m:t></m:r></m:oMath>";
        const string shown = "<w:vanish w:val=\"0\"/>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>first</w:t></w:r>" + Equation("701", "<w:vanish/>") + "</w:p>" +
            "<w:p><w:r><w:t>second</w:t></w:r>" + Equation("702", "<w:rStyle w:val=\"HiddenRun\"/>") + "</w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"HiddenText\"/></w:pPr><w:r><w:rPr>" + shown + "</w:rPr><w:t>third</w:t></w:r>" + Equation("703", "") + "</w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"HiddenText\"/></w:pPr>" + Equation("704", shown) + "</w:p>");
        WordPartXml.EditStyles(document, styles => styles.Append(
            new W.Style(new W.StyleName { Val = "HiddenRun" }, new W.StyleRunProperties(new W.Vanish())) {
                Type = W.StyleValues.Character, StyleId = "HiddenRun", CustomStyle = true },
            new W.Style(new W.StyleName { Val = "HiddenText" }, new W.StyleRunProperties(new W.Vanish())) {
                Type = W.StyleValues.Paragraph, StyleId = "HiddenText", CustomStyle = true }));
        string text = ReadHiddenObjectText(document);
        foreach (string visible in new[] { "first", "second", "third", "704" }) Assert.Contains(visible, text);
        foreach (string hidden in new[] { "701", "702", "703" }) Assert.DoesNotContain(hidden, text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_AChartInAHiddenRunIsNotDrawn(bool hidden) {
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddParagraph("before");
            source.AddChart(OfficeChartType.BarClustered, new OfficeChartData(new[] { "Quarterly", "Yearly" },
                new[] { new OfficeSeries("Sales", new[] { 4D, 2D }) }));
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int drawing = xml.IndexOf("<w:drawing", StringComparison.Ordinal);
            Assert.True(drawing > 0);
            if (hidden) ReplaceReviewMarkupEntry(archive, "word/document.xml", xml.Insert(drawing, "</w:r><w:r><w:rPr><w:vanish/></w:rPr>"));
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        string text = ReadHiddenObjectText(document);
        Assert.Contains("before", text);
        Assert.Equal(!hidden, text.Contains("Quarterly"));
    }

    private static string ReadHiddenObjectText(WordDocument document) {
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        return string.Concat(pdf.GetPages().Select(page => page.Text));
    }
}
