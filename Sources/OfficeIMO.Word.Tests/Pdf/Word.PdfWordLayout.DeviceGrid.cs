using OfficeIMO.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Word rounds what it paints to a device grid: steps of 1/600 inch in Word for Windows, which writes its page one step larger
// than it is in fifths of a step, and of 1/300 inch in Word for Mac.
public sealed partial class WordPdfWordLayoutTests {
    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows, 600D, 9.96D, 0.48D)]
    [InlineData(WordPdfWordEdition.WordForMac, 300D, 10.08D, 0.48D)]
    public void EachWordEditionPaintsOnItsOwnDeviceGrid(WordPdfWordEdition edition, double steps, double tenPoints, double border) {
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
        void OnGrid(double height, string what) {
            bool windows = edition == WordPdfWordEdition.WordForWindows;
            double pageSteps = Math.Round(page.Height * steps / 72D);
            double position = windows ? height * steps / 72D * pageSteps / (pageSteps + 1D) : (page.Height - height) * steps / 72D;
            Assert.True(Math.Abs(position - Math.Round(position)) < (windows ? 0.11D : 0.02D), $"{what} sits at step {position}.");
        }
        foreach (string word in new[] { "FIRST", "SECOND", "CELL" }) {
            OnGrid(Baseline(pdf, word), word);
            Assert.Equal(tenPoints, page.GetWords().Single(candidate => candidate.Text == word).Letters[0].PointSize, 3);
        }

        var lines = page.Paths.Where(path => path.IsFilled).SelectMany(path => path).Select(part => part.GetBoundingRectangle()!.Value).ToArray();
        Assert.Equal(4, lines.Length);
        Assert.DoesNotContain(page.Paths, path => path.IsStroked);
        Assert.All(lines, line => Assert.Equal(border, Math.Min(line.Width, line.Height), 3));
        foreach (var line in lines) {
            OnGrid(line.Top, "A border's top edge");
            OnGrid(line.Bottom, "A border's bottom edge");
        }
    }

    // Ten point Arial lines are 95.8 steps high. The third line's text would end a step below its rounded line, so Word paints it a step higher.
    [Fact]
    public void SingleSpacedTextStaysInsideItsRoundedLine() {
        string body = string.Concat("ABCDE".Select(letter =>
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"20\"/></w:rPr><w:t>" + letter + "</w:t></w:r></w:p>"));
        using var document = Load(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, WordEdition = WordPdfWordEdition.WordForWindows, UseExactPlacement = false
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        double[] baselines = "ABCDE".Select(letter => Baseline(pdf, letter.ToString())).ToArray();
        Assert.Equal(new[] { 96D, 95D, 96D, 96D }, baselines.Skip(1).Zip(baselines, (next, line) => Math.Round((line - next) / 0.12D)));
    }

    // A 12 point Arial line is 57 whole steps high in Word for Mac. Half of that, the leading of one and a half lines, counts as 28 steps,
    // so the 86 step line leaves 58 for the text, 11 of them below the baseline.
    [Fact]
    public void WordForMacTakesTheLeadingFromTheRoundedLine() {
        using var document = Load("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"24\"/></w:rPr><w:t>A</w:t></w:r></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, WordEdition = WordPdfWordEdition.WordForMac, UseExactPlacement = false
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.Equal(150D + 47D, (pdf.GetPage(1).Height - Baseline(pdf, "A")) / 0.24D, 1);
    }

    // Word fills the whole height of the line's text for every highlighted run, from the run's first glyph to its last, and leaves out the extra line spacing.
    [Theory]
    [InlineData("<w:highlight w:val=\"yellow\"/>")]
    [InlineData("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/>")]
    public void HighlightsFillTheTextBoxOfTheirLine(string highlight) {
        const string Run = "<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>{0}<w:sz w:val=\"{1}\"/></w:rPr><w:t>{2}</w:t></w:r>";
        using var document = Load("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"auto\"/></w:pPr>" +
            string.Format(Run, null, 48, "LARGE") + string.Format(Run, highlight, 20, "small") + "</w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, WordEdition = WordPdfWordEdition.WordForWindows, UseExactPlacement = false
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        var page = pdf.GetPage(1);
        var box = Assert.Single(page.Paths, path => path.IsFilled).Single().GetBoundingRectangle()!.Value;
        var letters = page.Letters.Where(letter => letter.PointSize < 11D).ToArray();
        // A 24 point Arial line is 27.6 points high.
        Assert.Equal(page.Height - 36D, box.Top, 1);
        Assert.Equal(27.6D, box.Height, 1);
        Assert.Equal(letters[0].StartBaseLine.X, box.Left, 1);
        Assert.Equal(letters[letters.Length - 1].EndBaseLine.X, box.Right, 0);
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
