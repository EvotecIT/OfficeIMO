using System.IO.Compression;
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private static string InlineObjectsVmlRect(string color, int widthPoints) =>
        "<w:r><w:pict><v:rect style=\"width:" + widthPoints + "pt;height:30pt\" fillcolor=\"" + color + "\" stroked=\"f\"/></w:pict></w:r>";

    private static string InlineObjectsWpsRect(string color, bool withTransform) =>
        "<w:r><w:drawing><wp:inline><wp:extent cx=\"1270000\" cy=\"381000\"/><wp:docPr id=\"7\" name=\"Shape 7\"/>" +
        "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp>" +
        "<wps:spPr>" + (withTransform ? "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"381000\"/></a:xfrm>" : string.Empty) +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"" + color + "\"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>" +
        "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

    private static List<UglyToad.PdfPig.Core.PdfRectangle> InlineObjectsFills(PdfPigDocument pdf, Func<(double R, double G, double B), bool> color) =>
        pdf.GetPage(1).Paths.Where(path => path.IsFilled && path.FillColor?.ToRGBValues() is var (r, g, b) && color((r, g, b)))
            .Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue).Select(bounds => bounds!.Value).ToList();

    [Fact]
    public void SaveAsPdf_ShapeAfterTextIsDrawnAfterThatText() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">TextBeforeShape </w:t></w:r>" + InlineObjectsVmlRect("#FF0000", 100) + "</w:p>" +
            "<w:p><w:r><w:t>ParagraphAfterShape</w:t></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var text = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "TextBeforeShape").BoundingBox;
        var shape = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
        Assert.InRange(shape.Width, 99.9D, 100.1D);
        Assert.True(shape.Left >= text.Right, "The shape follows the text on its line.");
        Assert.InRange(text.Bottom, shape.Bottom - 1D, shape.Top);
    }

    [Fact]
    public void SaveAsPdf_EveryShapeInAParagraphIsDrawnInSourceOrder() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Lead </w:t></w:r>" + InlineObjectsVmlRect("#FF0000", 40) +
            "<w:r><w:t xml:space=\"preserve\"> middle </w:t></w:r>" + InlineObjectsWpsRect("0000FF", withTransform: true) + "</w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var red = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
        var blue = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.B > 0.9 && rgb.R < 0.1 && rgb.G < 0.1));
        var middle = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "middle").BoundingBox;
        Assert.True(red.Right <= middle.Left && middle.Right <= blue.Left, "Text and shapes keep their source order.");
    }

    [Fact]
    public void SaveAsPdf_ShapeInAHiddenRunIsNotDrawn() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>Visible</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:pict>" +
            "<v:rect style=\"position:absolute;width:100pt;height:30pt\" fillcolor=\"#FF0000\" stroked=\"f\"/></w:pict></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "Visible");
        Assert.Empty(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
    }

    [Fact]
    public void SaveAsPdf_DrawingShapeWithoutTransformTakesItsFrameSize() {
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" + InlineObjectsWpsRect("0000FF", withTransform: false) + "</w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var blue = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.B > 0.9 && rgb.R < 0.1 && rgb.G < 0.1));
        Assert.InRange(blue.Width, 99.9D, 100.1D);
        Assert.InRange(blue.Height, 29.9D, 30.1D);
    }

    [Theory]
    [InlineData("1", "page", 3810000, 300D)]
    [InlineData("0", "page", 3810000, 300D)]
    [InlineData("1", "paragraph", -381000, 42D)]
    public void SaveAsPdf_FloatingShapeIsDrawnAtItsAnchorOutsideTheFlow(string behindText, string verticalFrom, long verticalOffset, double expectedTop) {
        string shape =
            "<w:r><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" " +
            "behindDoc=\"" + behindText + "\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
            "<wp:positionH relativeFrom=\"page\"><wp:posOffset>2540000</wp:posOffset></wp:positionH>" +
            "<wp:positionV relativeFrom=\"" + verticalFrom + "\"><wp:posOffset>" + verticalOffset + "</wp:posOffset></wp:positionV>" +
            "<wp:extent cx=\"1270000\" cy=\"381000\"/><wp:wrapNone/><wp:docPr id=\"7\" name=\"Shape 7\"/>" +
            "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:spPr>" +
            "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"381000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" +
            "<a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>" +
            "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
        const string text = "<w:r><w:t>Lead</w:t></w:r></w:p><w:p><w:r><w:t>Next</w:t></w:r></w:p>";

        using WordDocument plain = LoadReviewMarkupDocument("<w:p>" + text);
        using PdfPigDocument plainPdf = OpenAuditPdf(plain);
        using WordDocument anchored = LoadReviewMarkupDocument("<w:p>" + shape + text);
        using PdfPigDocument pdf = OpenAuditPdf(anchored);

        var blue = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.B > 0.9 && rgb.R < 0.1 && rgb.G < 0.1));
        double pageHeight = pdf.GetPage(1).Height;
        Assert.InRange(blue.Left, 199.9D, 200.1D);
        Assert.InRange(pageHeight - blue.Top, expectedTop - 0.1D, expectedTop + 0.1D);
        Assert.InRange(blue.Width, 99.9D, 100.1D);
        foreach (string word in new[] { "Lead", "Next" }) {
            double expected = Assert.Single(plainPdf.GetPage(1).GetWords(), candidate => candidate.Text == word).BoundingBox.Bottom;
            double actual = Assert.Single(pdf.GetPage(1).GetWords(), candidate => candidate.Text == word).BoundingBox.Bottom;
            Assert.InRange(actual, expected - 0.01D, expected + 0.01D);
        }
    }

    [Fact]
    public void SaveAsPdf_ChartInATableCellIsDrawnAfterTheCellText() {
        var package = new MemoryStream();
        using (WordDocument source = CreateTextThenChartDocument(fillerParagraphs: 0, keepWithNext: false, chartWidthPixels: 300))
            source.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int text = xml.IndexOf("TextBeforeChart", StringComparison.Ordinal);
            int start = Math.Max(xml.LastIndexOf("<w:p>", text, StringComparison.Ordinal), xml.LastIndexOf("<w:p ", text, StringComparison.Ordinal));
            int end = xml.IndexOf("</w:p>", text, StringComparison.Ordinal) + "</w:p>".Length;
            xml = xml.Insert(end, "</w:tc></w:tr></w:tbl>").Insert(start,
                "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:tc>");
            ReplaceReviewMarkupEntry(archive, "word/document.xml", xml);
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        Assert.NotNull(Assert.Single(document.Tables).Rows[0].Cells[0].Paragraphs.FirstOrDefault(paragraph => paragraph.Chart != null));

        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        var cellText = Assert.Single(words, word => word.Text == "TextBeforeChart").BoundingBox;
        var title = Assert.Single(words, word => word.Text == "ChartAfterText").BoundingBox;
        Assert.True(title.Left > cellText.Right, "The chart follows the cell text on its line.");
    }

    [Fact]
    public void SaveAsPdf_WordArtIsReportedInsteadOfDrawnAsAFilledBox() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:pict><v:shape type=\"#_x0000_t136\" style=\"width:200pt;height:40pt\" fillcolor=\"#FF0000\" stroked=\"f\">" +
            "<v:textpath on=\"t\" string=\"WordArtText\"/></v:shape></w:pict></w:r></w:p>");
        using (document.ToPdf(null, out OfficeConversionReport report))
            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "native-mixed-drawable-unsupported" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        using PdfPigDocument pdf = OpenAuditPdf(document);
        Assert.Empty(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
    }

    [Fact]
    public void SaveAsPdf_WordArtTakesItsTextPathFromTheShapeType() {
        // Word writes on="t" on the text preset's shape type and leaves it off the shape's own text path.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:pict><v:shapetype id=\"_x0000_t136\" coordsize=\"21600,21600\" o:spt=\"136\" path=\"m@7,l@8,m@5,21600l@6,21600e\">" +
            "<v:textpath on=\"t\" fitshape=\"t\"/></v:shapetype>" +
            "<v:shape type=\"#_x0000_t136\" style=\"width:200pt;height:40pt\" fillcolor=\"#FF0000\" stroked=\"f\">" +
            "<v:textpath style=\"font-family:&quot;Calibri&quot;\" string=\"WordArtText\"/></v:shape></w:pict></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        Assert.Empty(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
    }

    [Fact]
    public void SaveAsPdf_VmlCoverPageArcsAndQuadrantsAreDrawnAsCubicCurves() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Cover Pages\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            "<w:p><w:r><w:pict><v:shape id=\"NativeCoverArcPath\" style=\"position:absolute;left:72;top:72;width:120;height:72\" " +
            "fillcolor=\"#4472c4\" stroked=\"f\" coordsize=\"100,100\" path=\"m0,50 wa0,0,100,100,0,50,100,50 qy50,100 x e\"/></w:pict></w:r></w:p>" +
            "</w:sdtContent></w:sdt><w:p><w:r><w:t>After VML arc cover</w:t></w:r></w:p>");

        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        string pageContent = ReadPdfPageContent(bytes);
        // The clockwise arc from the left edge to the right edge passes through the top centre as a curve end point.
        Assert.Contains("72 684 m", pageContent, StringComparison.Ordinal);
        Assert.Contains("132 720 c", pageContent, StringComparison.Ordinal);
        Assert.Contains("192 684 c", pageContent, StringComparison.Ordinal);
        // The quadrant from the right edge to the bottom centre is one more curve.
        Assert.Contains("132 648 c", pageContent, StringComparison.Ordinal);
    }

    private static string ReadVmlCoverPathContent(string path) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Cover Pages\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            "<w:p><w:r><w:pict><v:shape id=\"NativeCoverArcPath\" style=\"position:absolute;left:72;top:72;width:120;height:72\" " +
            "fillcolor=\"#4472c4\" stroked=\"f\" coordsize=\"100,100\" path=\"" + path + "\"/></w:pict></w:r></w:p>" +
            "</w:sdtContent></w:sdt><w:p><w:r><w:t>After VML arc cover</w:t></w:r></w:p>");
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        return ReadPdfPageContent(bytes);
    }

    [Fact]
    public void SaveAsPdf_VmlArcDirectlyAfterACloseIsDrawn() {
        // x takes no parameters, so the arc that follows it without a space is its own command.
        string pageContent = ReadVmlCoverPathContent("m0,100 l100,100 xwa0,0,100,100,0,50,100,50 e");
        Assert.Contains("132 720 c", pageContent, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_VmlQuadrantAfterACloseStartsAtTheSubpathStart() {
        // After x the pen is back at the subpath start (0,50), so the quadrant's first control point is above it.
        string pageContent = ReadVmlCoverPathContent("m0,50 l50,50 l50,100 x qy50,100 e");
        Assert.Matches(new System.Text.RegularExpressions.Regex(@"\bh\s+72 \S+ \S+ 684 132 684 c"), pageContent);
    }

    [Fact]
    public void SaveAsPdf_AbsolutelyPositionedShapeWithSpacedStyleIsNotInline() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">TextBeforeShape </w:t></w:r><w:r><w:pict>" +
            "<v:rect style=\"position: absolute;margin-left:0;margin-top:0;width:100pt;height:30pt\" fillcolor=\"#FF0000\" stroked=\"f\"/></w:pict></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var text = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "TextBeforeShape").BoundingBox;
        var shape = Assert.Single(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
        Assert.True(shape.Left < text.Right, "A floating shape is not placed after the text on its line.");
    }

    [Theory]
    [InlineData("<v:textpath on=\"f\"/>")]
    [InlineData("<v:textpath/>")]
    public void SaveAsPdf_ShapeWithATextPathTurnedOffIsDrawn(string textPath) {
        // A text path is off unless on="t" is set on it or on its shape type.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:pict><v:rect style=\"width:100pt;height:30pt\" fillcolor=\"#FF0000\" stroked=\"f\">" +
            textPath + "</v:rect></w:pict></w:r></w:p>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        Assert.Single(InlineObjectsFills(pdf, rgb => rgb.R > 0.9 && rgb.G < 0.1 && rgb.B < 0.1));
    }

    private static WordDocument CreateChartParagraphDocument(Func<string, string> rewriteChartRun, Func<string, string>? rewriteDocument = null) {
        var package = new MemoryStream();
        using (WordDocument source = CreateTextThenChartDocument(fillerParagraphs: 0, keepWithNext: false, chartWidthPixels: 600))
            source.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int drawing = xml.IndexOf("<w:drawing", StringComparison.Ordinal);
            int runStart = Math.Max(xml.LastIndexOf("<w:r>", drawing, StringComparison.Ordinal), xml.LastIndexOf("<w:r ", drawing, StringComparison.Ordinal));
            int runEnd = xml.IndexOf("</w:r>", drawing, StringComparison.Ordinal) + "</w:r>".Length;
            xml = xml.Substring(0, runStart) + rewriteChartRun(xml.Substring(runStart, runEnd - runStart)) + xml.Substring(runEnd);
            if (rewriteDocument != null) xml = rewriteDocument(xml);
            ReplaceReviewMarkupEntry(archive, "word/document.xml", xml);
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }

    [Fact]
    public void SaveAsPdf_TextAfterAnInlineChartStaysAfterIt() {
        using WordDocument document = CreateChartParagraphDocument(run =>
            run + "<w:r><w:br/><w:t>CaptionAfterChart</w:t></w:r>");
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double text = Assert.Single(words, word => word.Text == "TextBeforeChart").BoundingBox.Bottom;
        double title = Assert.Single(words, word => word.Text == "ChartAfterText").BoundingBox.Bottom;
        double caption = Assert.Single(words, word => word.Text == "CaptionAfterChart").BoundingBox.Bottom;
        Assert.True(text > title && title > caption, "Text, chart and caption keep their source order.");
    }

    [Fact]
    public void SaveAsPdf_TextBeforeAChartInTheSameRunComesFirst() {
        using WordDocument document = CreateChartParagraphDocument(run => {
            int drawing = run.IndexOf("<w:drawing", StringComparison.Ordinal);
            return run.Insert(drawing, "<w:t xml:space=\"preserve\"> SameRunText</w:t>");
        });
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double text = Assert.Single(words, word => word.Text == "SameRunText").BoundingBox.Bottom;
        double title = Assert.Single(words, word => word.Text == "ChartAfterText").BoundingBox.Bottom;
        Assert.True(text > title, "The run's text is drawn before its chart.");
    }

    [Fact]
    public void SaveAsPdf_TextBeforeAChartInTheSameRunComesFirstInAnEquationParagraph() {
        const string math = "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";
        using WordDocument document = CreateChartParagraphDocument(
            run => run.Insert(run.IndexOf("<w:drawing", StringComparison.Ordinal), "<w:t>SameRunText</w:t>") +
                "<m:oMath " + math + "><m:r><m:t>EquationText</m:t></m:r></m:oMath>",
            xml => {
                // Leave the chart run as the paragraph's first text.
                int text = xml.IndexOf("TextBeforeChart", StringComparison.Ordinal);
                int start = Math.Max(xml.LastIndexOf("<w:r>", text, StringComparison.Ordinal), xml.LastIndexOf("<w:r ", text, StringComparison.Ordinal));
                int end = xml.IndexOf("</w:r>", text, StringComparison.Ordinal) + "</w:r>".Length;
                return xml.Remove(start, end - start);
            });
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double text = Assert.Single(words, word => word.Text.Contains("SameRunText")).BoundingBox.Bottom;
        double title = Assert.Single(words, word => word.Text == "ChartAfterText").BoundingBox.Bottom;
        Assert.True(text > title, "The run's text is drawn before its chart in an equation paragraph.");
    }

    // Word keeps the size of a chart of 1050 points and lets it run past the margin, so its centered title stays at 525.
    [Fact]
    public void SaveAsPdf_InlineChartWiderThanTheTextColumnKeepsItsSize() {
        using WordDocument document = CreateTextThenChartDocument(fillerParagraphs: 0, keepWithNext: false, chartWidthPixels: 1400);
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var page = pdf.GetPage(1);
        var title = Assert.Single(page.GetWords(), word => word.Text == "ChartAfterText").BoundingBox;
        var text = Assert.Single(page.GetWords(), word => word.Text == "TextBeforeChart").BoundingBox;
        Assert.True(title.Bottom < text.Bottom, "The chart follows its text.");
        Assert.Equal(525D, title.Centroid.X - text.Left, 5D);
    }
}
