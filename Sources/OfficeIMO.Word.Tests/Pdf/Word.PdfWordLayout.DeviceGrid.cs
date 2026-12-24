using OfficeIMO.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Word rounds what it paints to a device grid counted from the page's top left corner: steps of 1/600 inch in Word for
// Windows, whose grid starts 0.17 of a step in, and of 1/300 inch in Word for Mac.
public sealed partial class WordPdfWordLayoutTests {
    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows, 600D, 0.17D, 9.96D, 0.48D)]
    [InlineData(WordPdfWordEdition.WordForMac, 300D, 0D, 10.08D, 0.48D)]
    public void EachWordEditionPaintsOnItsOwnDeviceGrid(WordPdfWordEdition edition, double steps, double phase, double tenPoints, double border) {
        const string Text = "<w:p><w:pPr><w:spacing w:before=\"37\" w:after=\"51\" w:line=\"263\" w:lineRule=\"auto\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"20\"/></w:rPr><w:t>{0}</w:t></w:r></w:p>";
        string body = string.Format(Text, "FIRST") + string.Format(Text, "SECOND") +
            "<w:tbl><w:tblPr><w:tblW w:w=\"3011\" w:type=\"dxa\"/><w:tblBorders><w:top w:val=\"single\" w:sz=\"4\" w:color=\"FF0000\"/><w:left w:val=\"single\" w:sz=\"4\" w:color=\"FF0000\"/>" +
            "<w:bottom w:val=\"single\" w:sz=\"4\" w:color=\"FF0000\"/><w:right w:val=\"single\" w:sz=\"4\" w:color=\"FF0000\"/></w:tblBorders><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3011\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"3011\" w:type=\"dxa\"/></w:tcPr>" + string.Format(Text, "CELL") + "</w:tc></w:tr></w:tbl>" + Paragraph("END", 240);
        using var document = Load(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, WordEdition = edition, UseExactPlacement = false
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        var page = pdf.GetPage(1);
        void OnGrid(double topDistance, string what) {
            double position = topDistance * steps / 72D - phase;
            Assert.True(Math.Abs(position - Math.Round(position)) < 0.02D, $"{what} sits at step {position}.");
        }
        foreach (string word in new[] { "FIRST", "SECOND", "CELL" }) {
            OnGrid(page.Height - Baseline(pdf, word), word);
            Assert.Equal(tenPoints, page.GetWords().Single(candidate => candidate.Text == word).Letters[0].PointSize, 3);
        }

        var lines = page.Paths.Where(path => path.IsFilled).SelectMany(path => path).Select(part => part.GetBoundingRectangle()!.Value).ToArray();
        Assert.Equal(4, lines.Length);
        Assert.DoesNotContain(page.Paths, path => path.IsStroked);
        Assert.All(lines, line => Assert.Equal(border, Math.Min(line.Width, line.Height), 3));
        foreach (var line in lines) {
            OnGrid(page.Height - line.Top, "A border's top edge");
            OnGrid(page.Height - line.Bottom, "A border's bottom edge");
        }
    }

    [Theory]
    [InlineData("", 0)]
    [InlineData("<w:u w:val=\"single\"/>", 1)]
    public void LinksCarryOnlyTheFormattingOfTheirRuns(string formatting, int rules) {
        using PdfPigDocument pdf = Render("<w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:r><w:t>TARGET</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>" +
            "<w:p><w:hyperlink w:anchor=\"target\"><w:r><w:rPr>" + formatting + "</w:rPr><w:t>LINK</w:t></w:r></w:hyperlink></w:p>");

        Assert.Equal(rules, pdf.GetPage(1).Paths.Count(path => path.IsStroked || path.IsFilled));
        Assert.Single(pdf.GetPage(1).GetAnnotations());
    }
}
