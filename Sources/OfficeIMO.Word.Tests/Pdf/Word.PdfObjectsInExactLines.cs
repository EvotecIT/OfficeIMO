using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string ExactLineProperties = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"exact\"/></w:pPr>";

    /// <summary>A line of exact height keeps it, whether the object stands beside text or alone. An old-style shape hangs from its top.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_OldStyleShapesHangFromTheTopOfAnExactLine(bool besideText) {
        static string Body(string content) => "<w:p>" + ExactLineProperties + "<w:r><w:t>Above</w:t></w:r></w:p><w:p>" + ExactLineProperties + content +
            "</w:p><w:p>" + ExactLineProperties + "<w:r><w:t>Below</w:t></w:r></w:p>";
        string text = besideText ? "<w:r><w:t>Beside</w:t></w:r>" : string.Empty;
        string shape = "<w:r><w:pict><v:rect style=\"width:40pt;height:60pt\" fillcolor=\"#FF0000\" stroked=\"f\"/></w:pict></w:r>";
        using WordDocument document = LoadReviewMarkupDocument(Body(text + shape));
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        Assert.Equal(48D, words["Above"] - words["Below"], 1);
        var red = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
        // The page's top margin ends at 720, so the second line of 24 points starts at 696.
        Assert.Equal(696D, red.Top, 1);
        Assert.Equal(636D, red.Bottom, 1);
    }

    /// <summary>A DrawingML shape stands on the line instead and reaches above it.</summary>
    [Fact]
    public void SaveAsPdf_AShapeAloneInAnExactLineKeepsTheLineHeight() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p>" + ExactLineProperties + "<w:r><w:t>Above</w:t></w:r></w:p><w:p>" + ExactLineProperties + InlineObjectsWpsRect("0000FF", withTransform: true) +
            "</w:p><w:p>" + ExactLineProperties + "<w:r><w:t>Below</w:t></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        Assert.Equal(48D, words["Above"] - words["Below"], 1);
        var blue = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.B > 0.9 && rgb.R < 0.1 && rgb.G < 0.1));
        Assert.Equal(words["Below"] + 24D, blue.Bottom, 1);
        Assert.Equal(30D, blue.Height, 1);
    }

    /// <summary>A chart is cut at the top of its paragraph, as a picture is.</summary>
    [Fact]
    public void SaveAsPdf_AChartInAnExactLineIsCutAtTheTopOfItsParagraph() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Above");
        source.AddChart(OfficeChartType.BarClustered, new OfficeChartData(new[] { "Quarterly", "Yearly" },
            new[] { new OfficeSeries("Sales", new[] { 4D, 2D }) }));
        WordParagraph chart = source.Paragraphs[source.Paragraphs.Count - 1];
        chart.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(24D));
        chart.SpacingBefore = OfficeLength.Zero;
        chart.SpacingAfter = OfficeLength.Zero;
        using PdfDocument export = source.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = new PdfCreateOptions { CompressContentStreams = false } });
        string content = System.Text.Encoding.ASCII.GetString(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains(Regex.Matches(content, @"(\S+) (\S+) re W n").Cast<Match>(), clip =>
            double.Parse(clip.Groups[1].Value, CultureInfo.InvariantCulture) > 200D &&
            double.Parse(clip.Groups[2].Value, CultureInfo.InvariantCulture) is > 10D and < 24D);
    }

    /// <summary>A hidden equation leaves the line of its visible paragraph mark.</summary>
    [Fact]
    public void SaveAsPdf_AParagraphWithOnlyAHiddenEquationKeepsItsLine() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p>" + ExactLineProperties + "<w:r><w:t>Above</w:t></w:r></w:p><w:p>" + ExactLineProperties +
            "<m:oMath><m:r><w:rPr><w:vanish/></w:rPr><m:t>701</m:t></m:r></m:oMath></w:p><w:p>" + ExactLineProperties + "<w:r><w:t>Below</w:t></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        Assert.Equal(2, words.Count);
        Assert.Equal(48D, words["Above"] - words["Below"], 1);
    }
}
