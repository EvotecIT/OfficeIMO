using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Drawing canvases of the documents described in Documents/Charts/WordCanvas/PROVENANCE.md.</summary>
public partial class Word {
    private static readonly string[] CanvasChartTitles = { "Betweentwoshapes", "Withtext", "Onthepage", "Besidethetext", "Inagroup", "Pasttheedges", "Infront" };

    [Theory]
    [InlineData("charts-in-canvases.docx")]
    [InlineData("charts-in-canvas-groups.docx")]
    public void SaveAsPdf_ChartsInCanvasesStandWhereWordDrawsThem(string file) {
        using PdfPigDocument expected = PdfPigDocument.Open(CanvasFixture("microsoft-word-16.118-charts-in-canvas-groups.pdf"));
        using PdfPigDocument actual = SaveCanvases(File.ReadAllBytes(CanvasFixture(file)), out OfficeConversionReport report);

        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code is "unsupported-chart" or "native-shape-group-unsupported");
        Assert.Equal(CanvasChartTitles.Length, actual.NumberOfPages);
        for (int page = 1; page <= actual.NumberOfPages; page++) {
            var word = CanvasTitle(expected, page);
            var ours = CanvasTitle(actual, page);
            Assert.InRange(ours.Center - word.Center, -6D, 6D);
            Assert.InRange(ours.Baseline - word.Baseline, -8D, 8D);
        }
        // The canvas draws its text box, and the paragraph does not repeat the words.
        Assert.Single(Regex.Matches(CanvasPageText(actual, 2), "TEXTBOX"));
        // The shape after the chart covers it.
        var fills = actual.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.FillColor!.ToRGBValues()).ToList();
        Assert.Equal(fills.Count - 1, fills.FindIndex(color => color.r > 0.7D && color.g < 0.05D && color.b < 0.05D));
    }

    // One damaged chart, one shape without a known geometry, one canvas without content and one in a table cell, where its text cannot be placed.
    [Fact]
    public void SaveAsPdf_CanvasContentThatCannotBeDrawnIsLeftOutWithAWarning() {
        byte[] source = EditCanvases(xml => {
            xml = xml.Replace("prst=\"ellipse\"", "prst=\"unknownShape\"");
            string[] canvases = Regex.Matches(xml, "<w:p><w:r><mc:AlternateContent>.*?</mc:AlternateContent></w:r></w:p>").Cast<Match>().Select(match => match.Value).ToArray();
            xml = xml.Replace(canvases[1], "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"9000\" w:type=\"dxa\"/></w:tcPr>" + canvases[1] + "</w:tc></w:tr></w:tbl>");
            return xml.Replace(canvases[2], Regex.Replace(canvases[2], "<wpc:wpc>.*</wpc:wpc>", "<wpc:wpc/>"));
        });

        using PdfPigDocument pdf = SaveCanvases(source, out OfficeConversionReport report);

        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-chart" && diagnostic.Message.Contains("damaged"));
        Assert.Contains("Pasttheedges", CanvasPageText(pdf, 6));
        Assert.Equal(2, report.Diagnostics.Count(diagnostic => diagnostic.Code == "native-shape-group-unsupported"));
        Assert.Contains("Betweentwoshapes", CanvasPageText(pdf, 1));
        Assert.Contains("Withtext", CanvasPageText(pdf, 2));
        Assert.Single(Regex.Matches(CanvasPageText(pdf, 2), "TEXTBOX"));
        Assert.DoesNotContain("Inagroup", CanvasPageText(pdf, 5));
        Assert.Contains("Afterthedrawing.", CanvasPageText(pdf, 5));
    }

    private static string CanvasFixture(string file) => Path.Combine(AppContext.BaseDirectory, "Documents", "Charts", "WordCanvas", file);

    private static PdfPigDocument SaveCanvases(byte[] source, out OfficeConversionReport report) {
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        using var saved = new MemoryStream();
        report = document.SaveAsPdf(saved, new WordPdfExportOptions { IncludePageNumbers = false });
        return PdfPigDocument.Open(saved.ToArray());
    }

    private static byte[] EditCanvases(Func<string, string> edit) {
        using var package = new MemoryStream();
        byte[] source = File.ReadAllBytes(CanvasFixture("charts-in-canvases.docx"));
        package.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            archive.GetEntry("word/charts/chart8.xml")!.Delete();
            using (var damaged = new StreamWriter(archive.CreateEntry("word/charts/chart8.xml").Open())) damaged.Write("<c:chartSpace damaged");
            ZipArchiveEntry part = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(part.Open(), Encoding.UTF8)) xml = reader.ReadToEnd();
            part.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open(), new UTF8Encoding(false));
            writer.Write(edit(xml));
        }
        return package.ToArray();
    }

    private static string CanvasPageText(PdfPigDocument pdf, int page) =>
        string.Concat(pdf.GetPage(page).Letters.Select(letter => letter.Value)).Replace(" ", string.Empty);

    private static (double Center, double Baseline) CanvasTitle(PdfPigDocument pdf, int page) {
        var letters = pdf.GetPage(page).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        string text = string.Concat(letters.Select(letter => letter.Value)), title = CanvasChartTitles[page - 1];
        int start = text.IndexOf(title, StringComparison.Ordinal);
        Assert.True(start >= 0, $"{title} is missing on page {page}.");
        return ((letters[start].StartBaseLine.X + letters[start + title.Length - 1].EndBaseLine.X) / 2D, letters[start].StartBaseLine.Y);
    }
}
