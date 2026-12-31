using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Headers, and paragraph settings that styles and older layouts bring in.
public sealed partial class WordPdfWordLayoutTests {
    private const string LargeText = "<w:r><w:rPr><w:sz w:val=\"60\"/></w:rPr><w:t>LARGE</w:t></w:r>";

    private static (double Size, double Baseline) Header(string header) {
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), header);
        return (Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "LARGE").Letters[0].PointSize, Baseline(pdf, "LARGE"));
    }

    // Markers without content, such as those of a tracked content control, leave a header's own layout in place.
    [Fact]
    public void SaveAsPdf_RangeMarkersDoNotChangeTheHeader() {
        const string content = "<w:p>" + LargeText + "</w:p>";
        const string inserted = " w:id=\"9\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"";
        var expected = Header(content);
        Assert.Equal(30D, expected.Size, 1);
        Assert.Equal(expected, Header("<w:customXmlInsRangeStart" + inserted + "/><w:sdt><w:sdtPr/><w:sdtContent><w:customXmlInsRangeEnd w:id=\"9\"/>" + content +
            "<w:customXmlInsRangeStart" + inserted.Replace("9", "8") + "/></w:sdtContent></w:sdt><w:customXmlInsRangeEnd w:id=\"8\"/>"));
    }

    // Word for Mac gives a document with a page background one more header line, which a tall header passes on to the body.
    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows, false)]
    [InlineData(WordPdfWordEdition.WordForMac, true)]
    public void SaveAsPdf_PageBackgroundAddsAHeaderLineInWordForMac(WordPdfWordEdition edition, bool added) {
        double Body(bool background) {
            using WordDocument document = Load(Paragraph("BODY", 240), Line("<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"1200\" w:lineRule=\"exact\"/>", "HEAD"),
                styles: "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Base\"><w:name w:val=\"Base\"/><w:pPr>" + Exact20 + "</w:pPr></w:style>");
            if (background) document.Background.Color = OfficeColor.White;
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, WordEdition = edition })
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            return Baseline(pdf, "BODY");
        }
        Assert.Equal(added ? 20D : 0D, Body(false) - Body(true), 1);
    }

    // The thin line and the gap of a compound border are 0.75 points each beside a line of the border's own width.
    [Theory]
    [InlineData("single", 0D)]
    [InlineData("thinThickSmallGap", 1.5D)]
    [InlineData("thickThinSmallGap", 1.5D)]
    [InlineData("double", 6D)]
    public void SaveAsPdf_CompoundParagraphBorderTakesTheRoomOfItsLines(string style, double extra) {
        double End(string border) {
            using PdfPigDocument pdf = Render(Line($"<w:pBdr><w:bottom w:val=\"{border}\" w:sz=\"24\" w:space=\"1\" w:color=\"auto\"/></w:pBdr>" + Exact20, "FIRST") + Line(Exact20, "END"));
            return Baseline(pdf, "END");
        }
        Assert.Equal(extra, End("single") - End(style), 1);
    }

    // The line of a top border and its space stand above an empty paragraph as they do above text, also in a header. A
    // second empty paragraph with the same border shares it.
    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 0)]
    [InlineData(false, -284)]
    [InlineData(false, 400)]
    public void SaveAsPdf_TopBorderOfAnEmptyParagraphTakesRoom(bool header, int indent) {
        string shape = Exact20 + (indent == 0 ? string.Empty : $"<w:ind w:left=\"{indent}\"/>");
        double End(string borders) {
            string story = Line(borders + shape, null) + Line(borders + shape, null) + Line(Exact20, "END");
            using PdfPigDocument pdf = header ? Render(Paragraph("BODY", 240), story) : Render(Line(Exact20, "FIRST") + story);
            return Baseline(pdf, "END");
        }
        Assert.Equal(7D, End(string.Empty) - End("<w:pBdr><w:top w:val=\"single\" w:sz=\"24\" w:space=\"4\" w:color=\"auto\"/></w:pBdr>"), 0.1D);
    }

    // Boxed paragraphs with different indents share one box when their first lines start at the same place.
    [Fact]
    public void SaveAsPdf_DifferentIndentsWithTheSameEdgeShareOneBox() {
        const string box = "<w:pBdr><w:top w:val=\"single\" w:sz=\"6\" w:space=\"5\"/><w:left w:val=\"single\" w:sz=\"6\" w:space=\"5\"/>" +
            "<w:bottom w:val=\"single\" w:sz=\"6\" w:space=\"5\"/><w:right w:val=\"single\" w:sz=\"6\" w:space=\"5\"/></w:pBdr>" + Exact20;
        using PdfPigDocument pdf = Render(Line(box + "<w:ind w:left=\"2874\" w:hanging=\"1740\"/>", "FIRST") + Line(box + "<w:ind w:left=\"1559\" w:hanging=\"425\"/>", "SECOND"));
        Assert.Equal(20D, Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND"), 0.1D);
    }

    // A border set to none is not drawn, yet the text after it stays below its space. Matching paragraphs share it.
    [Fact]
    public void SaveAsPdf_UndrawnBottomBorderKeepsItsSpace() {
        double End(string border, string next) {
            using PdfPigDocument pdf = Render(Line(border + Exact20, "FIRST") + Line(next + Exact20, "SECOND") + Line(Exact20, "END"));
            return Baseline(pdf, "END");
        }
        const string none = "<w:pBdr><w:bottom w:val=\"none\" w:sz=\"0\" w:space=\"10\" w:color=\"auto\"/></w:pBdr>";
        Assert.Equal(10D, End(string.Empty, string.Empty) - End(none, string.Empty), 1);
        Assert.Equal(10D, End(string.Empty, string.Empty) - End(none, none), 1);
    }

    // Word names a thick and thin border from the bottom up.
    [Theory]
    [InlineData("thinThickSmallGap", true)]
    [InlineData("thickThinSmallGap", false)]
    public void SaveAsPdf_ThickAndThinBorderStartsFromTheBottom(string style, bool thickAbove) {
        using PdfPigDocument pdf = Render(Line($"<w:pBdr><w:bottom w:val=\"{style}\" w:sz=\"24\" w:space=\"1\" w:color=\"auto\"/></w:pBdr>" + Exact20, "TEXT"));
        var lines = pdf.GetPage(1).Paths.OrderByDescending(path => path.GetBoundingRectangle()!.Value.Bottom)
            .Select(path => path.IsStroked ? (double)path.LineWidth : path.GetBoundingRectangle()!.Value.Height).ToList();
        Assert.Equal(2, lines.Count);
        Assert.Equal(thickAbove, lines[0] > lines[1]);
    }

    // A paragraph's frame settings add to those of its style, except that a position replaces the style's alignment.
    [Fact]
    public void SaveAsPdf_FrameSettingsAddToThoseOfTheStyle() {
        const string styles = "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Framed\"><w:name w:val=\"Framed\"/><w:pPr>" +
            "<w:framePr w:w=\"2000\" w:h=\"600\" w:hRule=\"exact\" w:wrap=\"around\" w:vAnchor=\"page\" w:hAnchor=\"page\" w:xAlign=\"right\" w:y=\"6000\"/></w:pPr></w:style>";
        using PdfPigDocument pdf = Render(Line("<w:pStyle w:val=\"Framed\"/><w:framePr w:x=\"3000\"/>" + Exact20, "FRAMED") + Line(Exact20, "BODY"), styles: styles);
        Assert.Equal(150D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "FRAMED").BoundingBox.Left, 1.5D);
        Assert.Equal(PageHeight - 300D - 16D, Baseline(pdf, "FRAMED"), 1);
        Assert.Equal(PageHeight - Margin - 16D, Baseline(pdf, "BODY"), 1);
    }

    // Automatic spacing is left out before the first paragraph of a header, as at the start of the document.
    [Fact]
    public void SaveAsPdf_HeaderStartsWithoutAutomaticSpacing() {
        double Head(string spacing) {
            using PdfPigDocument pdf = Render(Paragraph("BODY", 240), Line($"<w:spacing {spacing} w:line=\"400\" w:lineRule=\"exact\"/>", "HEAD"));
            return Baseline(pdf, "HEAD");
        }
        Assert.Equal(Head("w:before=\"0\""), Head("w:before=\"100\" w:beforeAutospacing=\"1\""), 2);
    }

    // The wide picture leaves 13.3 points beside it, less than Word uses, so an empty line goes below it like a line of text.
    [Theory]
    [InlineData(510D, 60D)]
    [InlineData(400D, 0D)]
    public void SaveAsPdf_EmptyLineWithoutRoomBesideAPictureGoesBelowIt(double width, double moved) {
        double Next(double pictureWidth) {
            string picture = AnchoredPicture(pictureWidth, 60D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0);
            using PdfPigDocument pdf = Render(Line(Exact20, null, picture) + Line(Exact20, null) + "<w:p><w:pPr>" + Exact20 +
                "<w:jc w:val=\"right\"/></w:pPr><w:r><w:t>N</w:t></w:r></w:p>");
            return Baseline(pdf, "N");
        }
        Assert.Equal(moved, Next(1D) - Next(width), 1);
    }

    // Word 2013 layout squeezes the spaces of a justified line to take one more word; earlier layouts only stretch them.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_OlderLayoutDoesNotSqueezeJustifiedLines(bool cell) {
        int Lines(WordCompatibilityMode mode, double width) {
            string text = Line(Exact20 + "<w:jc w:val=\"both\"/>", "AAAA AAAA AAAA AAAA AAAA AAAA AAAA AAAA LAST TAIL");
            using WordDocument document = Load(cell
                ? Table(width + 10.8D, Row(Cell(width + 10.8D, text)))
                : text.Replace("<w:jc", $"<w:ind w:right=\"{Twips(523.3D - width)}\"/><w:jc"));
            document.CompatibilitySettings.CompatibilityMode = mode;
            using PdfPigDocument pdf = Export(document);
            return pdf.GetPage(1).GetWords().Count(word => word.Text == "LAST" &&
                Math.Abs(word.Letters[0].StartBaseLine.Y - pdf.GetPage(1).GetWords().First().Letters[0].StartBaseLine.Y) < 1D);
        }
        double narrow = 150D, modern = 450D;
        while (modern - narrow > 0.1D) {
            double middle = (narrow + modern) / 2D;
            if (Lines(WordCompatibilityMode.Word2013, middle) == 1) modern = middle; else narrow = middle;
        }
        Assert.Equal(0, Lines(WordCompatibilityMode.Word2010, modern));
    }

    // The content control around a page number has no part in the layout, so a frame in it stands beside the footer's text.
    [Fact]
    public void SaveAsPdf_FrameInAFooterContentControlIsPlacedLikeOneOutside() {
        const string frame = "<w:framePr w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"margin\" w:xAlign=\"right\" w:y=\"1\"/>";
        (double Left, double Number, double Text) Footer(bool control) {
            string number = Line(frame + Exact20, "NUMBER");
            if (control) number = "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Page Numbers (Bottom of Page)\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" + number + "</w:sdtContent></w:sdt>";
            using PdfPigDocument pdf = Render(Paragraph("BODY", 240), footer: number + Line(Exact20, "FOOT"));
            return (Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "NUMBER").BoundingBox.Left, Baseline(pdf, "NUMBER"), Baseline(pdf, "FOOT"));
        }
        var plain = Footer(false);
        // The frame's w:y moves it down by one twip, 0.05 points.
        Assert.Equal(plain.Number, plain.Text, tolerance: 0.1D);
        Assert.Equal(plain, Footer(true));
    }

    // The control stores a day but no text for it, and the page number is worked out for each page.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HeaderDateWithoutTextStandsBesideThePageNumber(bool tagged) {
        using WordDocument document = Load(Line(Exact20, "BODY"), "<w:p><w:r><w:t xml:space=\"preserve\">Due </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val=\"Due\"/>" +
            "<w:date w:fullDate=\"2026-05-31T00:00:00Z\"><w:dateFormat w:val=\"yyyy-MM-dd\"/></w:date></w:sdtPr><w:sdtContent><w:r><w:t/></w:r></w:sdtContent></w:sdt>" +
            "<w:r><w:t xml:space=\"preserve\"> page </w:t></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>");
        var options = new WordPdfExportOptions { IncludePageNumbers = false };
        if (tagged) options.PdfOptions.TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers;
        byte[] bytes = document.ToPdf(options).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal(tagged ? Array.Empty<string>() : new[] { "Due=2026-05-31" }, PdfInspector.Inspect(bytes).FormFields.Select(field => field.Name + "=" + field.Value));
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(tagged ? "Due 2026-05-31 page 1" : "Due page 1", string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text).TakeWhile(word => word != "BODY")));
    }
}
