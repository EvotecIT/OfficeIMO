using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Anchored lines and connectors.
public sealed partial class WordPdfWordLayoutTests {
    private static string AnchoredShape(string preset, double width, double height, string transform = "", string lineEnds = "", string? align = null) =>
        "<w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
        $"<wp:positionH relativeFrom=\"page\">{(align == null ? $"<wp:posOffset>{Emus(100D)}</wp:posOffset>" : $"<wp:align>{align}</wp:align>")}</wp:positionH>" +
        $"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}</wp:posOffset></wp:positionV>" +
        $"<wp:extent cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"Line\"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
        $"<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm{transform}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom><a:noFill/>" +
        $"<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>{lineEnds}</a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>";

    private static UglyToad.PdfPig.Graphics.PdfPath RedPath(PdfPigDocument pdf) =>
        Assert.Single(pdf.GetPage(1).Paths, path => path.IsStroked && path.StrokeColor.ToRGBValues() == (1D, 0D, 0D));

    // A line runs between two corners of its frame, which has no height or no width when the line is straight.
    [Theory]
    [InlineData("line", 200D, 0D, "", false)]
    [InlineData("line", 200D, 0D, " flipV=\"1\"", false)]
    [InlineData("line", 0D, 80D, "", false)]
    [InlineData("line", 200D, 80D, "", false)]
    [InlineData("line", 200D, 80D, " flipV=\"1\"", true)]
    [InlineData("line", 200D, 80D, " flipH=\"1\" flipV=\"1\"", false)]
    [InlineData("straightConnector1", 200D, 0D, "", false)]
    [InlineData("straightConnector1", 200D, 80D, " flipH=\"1\"", true)]
    public void SaveAsPdf_AnchoredLineRunsBetweenTheCornersOfItsFrame(string preset, double width, double height, string flip, bool rising) {
        string line = AnchoredShape(preset, width, height, flip);
        string text = Paragraph("BODY", 240), withLine = Paragraph("LINE", 240, line);
        foreach (string story in new[] { "body", "header", "footer" }) {
            using PdfPigDocument pdf = story switch {
                "header" => Render(text, header: withLine),
                "footer" => Render(text, footer: withLine),
                _ => Render(withLine)
            };
            var path = RedPath(pdf);
            var box = path.GetBoundingRectangle()!.Value;
            Assert.Equal(100D, box.Left, 0.5D);
            Assert.Equal(150D, pdf.GetPage(1).Height - box.Top, 0.5D);
            Assert.Equal(width, box.Width, 0.5D);
            Assert.Equal(height, box.Height, 0.5D);
            var segment = Assert.Single(path.SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>());
            if (width > 0D && height > 0D) Assert.Equal(rising, (segment.To.X - segment.From.X) * (segment.To.Y - segment.From.Y) > 0D);
        }
    }

    // A vertical line has no width, so its alignment puts it exactly on the edge or in the middle of the page.
    [Theory]
    [InlineData("left", 0D)]
    [InlineData("center", 297.65D)]
    [InlineData("right", 595.3D)]
    public void SaveAsPdf_VerticalLineIsAlignedOnThePage(string align, double left) {
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, AnchoredShape("line", 0D, 80D, align: align)));
        Assert.Equal(left, RedPath(pdf).GetBoundingRectangle()!.Value.Left, 0.05D);
    }

    // A turned line turns about the center of its frame, also when the frame has no height or no width.
    [Theory]
    [InlineData(200D, 0D, 90, 200D, 50D, 0D, 200D)]
    [InlineData(200D, 0D, 45, 129.3D, 79.3D, 141.4D, 141.4D)]
    [InlineData(0D, 80D, 270, 60D, 190D, 80D, 0D)]
    [InlineData(200D, 80D, 90, 160D, 90D, 80D, 200D)]
    public void SaveAsPdf_AnchoredLineIsTurned(double width, double height, int degrees, double left, double top, double spanX, double spanY) {
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, AnchoredShape("line", width, height, $" rot=\"{degrees * 60000}\"")));
        var box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(left, box.Left, 0.5D);
        Assert.Equal(top, pdf.GetPage(1).Height - box.Top, 0.5D);
        Assert.Equal(spanX, box.Width, 0.5D);
        Assert.Equal(spanY, box.Height, 0.5D);
    }

    // Text wraps around the room of a line: its frame with the text distances. A straight line without distances has no room.
    [Theory]
    [InlineData("<wp:wrapTopAndBottom/>", 200D, 0D, 0D, 0D)]
    [InlineData("<wp:wrapTopAndBottom/>", 200D, 0D, 6D, 56D)]
    [InlineData("<wp:wrapTopAndBottom/>", 200D, 80D, 0D, 130D)]
    [InlineData("<wp:wrapTopAndBottom/>", 0D, 80D, 6D, 0D)]
    [InlineData("<wp:wrapSquare wrapText=\"bothSides\"/>", 200D, 0D, 0D, 0D)]
    public void SaveAsPdf_TextWrapsAroundTheRoomOfALine(string wrap, double width, double height, double distance, double below) {
        string line = AnchoredShape("line", width, height).Replace("<wp:wrapNone/>", wrap)
            .Replace("distT=\"0\" distB=\"0\"", $"distT=\"{Emus(distance)}\" distB=\"{Emus(distance)}\"")
            .Replace("<wp:positionV relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>" + Emus(50D));
        string rest = string.Concat(Enumerable.Range(0, 12).Select(row => Paragraph("ROW" + row, 240)));
        using PdfPigDocument with = Render(Paragraph("ANCHOR", 240, line) + rest);
        using PdfPigDocument without = Render(Paragraph("ANCHOR", 240) + rest);
        var page = with.GetPage(1);
        double top = page.Height - 36D;
        var box = RedPath(with).GetBoundingRectangle()!.Value;
        Assert.Equal(100D, box.Left, 0.5D);
        Assert.Equal(50D, top - box.Top, 0.5D);
        double Moved(int row) => Baseline(without, "ROW" + row) - Baseline(with, "ROW" + row);
        Assert.Equal(0D, Moved(0), 0.1D);
        if (below == 0D) {
            Assert.Equal(0D, Moved(11), 0.1D);
            return;
        }
        // The rows that would meet the room start below it.
        Assert.True(Moved(11) > 1D);
        Assert.All(page.GetWords().Where(word => word.Text.StartsWith("ROW", StringComparison.Ordinal)), word =>
            Assert.True(top - word.BoundingBox.Bottom < 50D - distance + 0.5D || top - word.BoundingBox.Top > below - 0.5D, word.Text + " stands in the room of the line."));
        // The first of them starts right at its end, as the anchor paragraph starts at the top of the body.
        double first = Enumerable.Range(0, 12).Select(row => Baseline(with, "ROW" + row)).Where(baseline => baseline < box.Bottom).Max();
        Assert.Equal(below, Baseline(with, "ANCHOR") - first, 0.1D);
    }

    // Word stores a distance slightly below zero as an unsigned number. It moves no text.
    [Fact]
    public void SaveAsPdf_LineWithADistanceBelowZeroLeavesTheTextAlone() {
        string line = AnchoredShape("line", 200D, 0D).Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>")
            .Replace("<wp:positionV relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>" + Emus(5D));
        using PdfPigDocument with = Render(Paragraph("ANCHOR", 240, line.Replace("distT=\"0\" distB=\"0\"", "distT=\"4294967294\" distB=\"4294967294\"")) + Paragraph("NEXT", 240));
        using PdfPigDocument without = Render(Paragraph("ANCHOR", 240) + Paragraph("NEXT", 240));
        Assert.Equal(1, with.NumberOfPages);
        Assert.Equal(Baseline(without, "ANCHOR"), Baseline(with, "ANCHOR"), 0.1D);
        Assert.Equal(Baseline(without, "NEXT"), Baseline(with, "NEXT"), 0.1D);
    }

    // A line without a color of its own takes the one that its style gives it; its own color wins.
    [Theory]
    [InlineData("", "accent2")]
    [InlineData("<a:ln w=\"12700\"/>", "accent2")]
    [InlineData("<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>", null)]
    public void SaveAsPdf_LineTakesTheColorOfItsStyle(string outline, string? scheme) {
        string shape = AnchoredShape("line", 200D, 0D);
        int start = shape.IndexOf("<a:ln ", StringComparison.Ordinal), end = shape.IndexOf("</a:ln>", StringComparison.Ordinal) + "</a:ln>".Length;
        shape = (shape.Substring(0, start) + outline + shape.Substring(end)).Replace("</wps:spPr>",
            "</wps:spPr><wps:style><a:lnRef idx=\"1\"><a:schemeClr val=\"accent2\"/></a:lnRef><a:fillRef idx=\"0\"><a:schemeClr val=\"accent2\"/></a:fillRef>" +
            "<a:effectRef idx=\"0\"><a:schemeClr val=\"accent2\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"tx1\"/></a:fontRef></wps:style>");
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        var color = Assert.Single(pdf.GetPage(1).Paths, path => path.IsStroked).StrokeColor.ToRGBValues();
        Assert.Equal(scheme == null, color == (1D, 0D, 0D));
        Assert.NotEqual((0D, 0D, 0D), color);
    }

    // A mirrored shape has its corners mirrored inside its frame.
    [Theory]
    [InlineData("", 0D, 60D)]
    [InlineData(" flipH=\"1\"", 100D, 60D)]
    [InlineData(" flipV=\"1\"", 0D, 0D)]
    public void SaveAsPdf_AnchoredShapeIsMirrored(string flip, double cornerX, double cornerY) {
        // The right angle of the triangle is the only corner with a vertical and a horizontal side.
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, AnchoredShape("rtTriangle", 100D, 60D, flip)));
        var page = pdf.GetPage(1);
        var points = RedPath(pdf).SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>()
            .SelectMany(line => new[] { line.From, line.To }).Select(point => (X: Math.Round(point.X - 100D), Y: Math.Round(page.Height - 150D - point.Y))).Distinct().ToList();
        Assert.Equal(3, points.Count);
        var corner = Assert.Single(points, point => points.Count(other => other.X == point.X) == 2 && points.Count(other => other.Y == point.Y) == 2);
        Assert.Equal((cornerX, cornerY), (corner.X, corner.Y));
    }

    // An outline that gives no width is 0.75 pt wide.
    [Fact]
    public void SaveAsPdf_LineWithoutAWidthTakesTheDefaultOne() {
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, AnchoredShape("line", 200D, 0D).Replace("<a:ln w=\"12700\">", "<a:ln>")));
        Assert.Equal(0.75D, RedPath(pdf).LineWidth, 0.01D);
    }

    // An arrow head is sized by the width of the line, but as for a line of at least 2 points. Its tip lies on the end of the line,
    // which stops inside a solid head. A diamond and an oval lie around the end.
    [Theory]
    [InlineData("triangle", "med", "med", 294D, 300D, 6D, 295D)]
    [InlineData("triangle", "lg", "sm", 296D, 300D, 10D, 297D)]
    [InlineData("stealth", "med", "med", 294D, 300D, 6D, 296D)]
    [InlineData("stealth", "sm", "lg", 290D, 300D, 4D, 294D)]
    [InlineData("diamond", "med", "med", 297D, 303D, 6D, 300D)]
    [InlineData("oval", "med", "med", 297D, 303D, 6D, 300D)]
    [InlineData("arrow", "med", "med", 293D, 299D, 7D, 299D)]
    public void SaveAsPdf_LineEndsWithItsArrowHead(string type, string width, string length, double left, double right, double height, double lineEnd) {
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240,
            AnchoredShape("straightConnector1", 200D, 0D, lineEnds: $"<a:tailEnd type=\"{type}\" w=\"{width}\" len=\"{length}\"/>")));
        var boxes = pdf.GetPage(1).Paths.Where(path => (path.IsFilled ? path.FillColor : path.StrokeColor)?.ToRGBValues() == (1D, 0D, 0D))
            .Select(path => path.GetBoundingRectangle()!.Value).ToList();
        Assert.Equal(2, boxes.Count);
        var line = Assert.Single(boxes, box => box.Height < 0.01D);
        Assert.Equal(100D, line.Left, 0.1D);
        Assert.Equal(lineEnd, line.Right, 0.1D);
        var head = Assert.Single(boxes, box => box.Height > 0.01D);
        Assert.Equal(left, head.Left, 0.1D);
        Assert.Equal(right, head.Right, 0.1D);
        Assert.Equal(height, head.Height, 0.1D);
        Assert.Equal(line.Bottom, (head.Bottom + head.Top) / 2D, 0.1D);
    }

    // A curve with one control point stops inside the head as well, along its own end.
    [Fact]
    public void SaveAsPdf_QuadraticCurveStopsInsideItsArrowHead() {
        string shape = AnchoredShape("line", 100D, 100D, lineEnds: "<a:tailEnd type=\"triangle\"/>").Replace("<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom>",
            "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"100\" h=\"100\" fill=\"none\"><a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo>" +
            "<a:quadBezTo><a:pt x=\"100\" y=\"0\"/><a:pt x=\"100\" y=\"100\"/></a:quadBezTo></a:path></a:pathLst></a:custGeom>");
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        double top = pdf.GetPage(1).Height - 150D;
        var curve = Assert.Single(RedPath(pdf).SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.CubicBezierCurve>());
        Assert.Equal((100D, 0D), (Math.Round(curve.StartPoint.X, 1), Math.Round(top - curve.StartPoint.Y, 1)));
        Assert.Equal((200D, 95D), (Math.Round(curve.EndPoint.X, 1), Math.Round(top - curve.EndPoint.Y, 1)));
        Assert.Equal(top - 100D, FilledBox(pdf, 1D, 0D, 0D).Bottom, 0.1D);
    }

    // Only the line of an open path stops inside its arrow head. The fill keeps its full area, in the text and in a header.
    [Theory]
    [InlineData(false, "")]
    [InlineData(true, "")]
    [InlineData(false, " rot=\"5400000\"")]
    public void SaveAsPdf_FilledPathWithAnArrowHeadKeepsItsFullFill(bool header, string turn) {
        string shape = AnchoredShape("line", 100D, 100D, turn, "<a:tailEnd type=\"triangle\"/>").Replace("<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom><a:noFill/>",
            "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"100\" h=\"100\"><a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo>" +
            "<a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"100\" y=\"100\"/></a:lnTo></a:path></a:pathLst></a:custGeom><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill>");
        string line = Paragraph("LINE", 240, shape);
        using PdfPigDocument pdf = header ? Render(Paragraph("BODY", 240), line) : Render(line);
        var fill = FilledBox(pdf, 0D, 0D, 1D);
        var stroke = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal((100D, 100D), (Math.Round(fill.Width, 1), Math.Round(fill.Height, 1)));
        Assert.Equal((95D, 100D), (Math.Round(Math.Min(stroke.Width, stroke.Height), 1), Math.Round(Math.Max(stroke.Width, stroke.Height), 1)));
    }

    // A piece without a length at the end of a path does not hide the piece that ends inside the head.
    [Theory]
    [InlineData("<a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo>")]
    [InlineData("<a:lnTo><a:pt x=\"0\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo>")]
    [InlineData("<a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo><a:cubicBezTo><a:pt x=\"100\" y=\"0\"/><a:pt x=\"100\" y=\"0\"/><a:pt x=\"100\" y=\"0\"/></a:cubicBezTo>")]
    public void SaveAsPdf_LineWithARepeatedPointStopsInsideItsArrowHeads(string pieces) {
        string shape = AnchoredShape("line", 100D, 100D, lineEnds: "<a:headEnd type=\"triangle\"/><a:tailEnd type=\"triangle\"/>").Replace("<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom>",
            "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"100\" h=\"100\" fill=\"none\"><a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo>" +
            pieces + "</a:path></a:pathLst></a:custGeom>");
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        var shaft = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal((105D, 195D), (Math.Round(shaft.Left, 1), Math.Round(shaft.Right, 1)));
        var heads = pdf.GetPage(1).Paths.Where(path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D)).Select(path => path.GetBoundingRectangle()!.Value).ToList();
        Assert.Equal((100D, 200D), (Math.Round(heads.Min(head => head.Left), 1), Math.Round(heads.Max(head => head.Right), 1)));
    }

    private static string ArrowPath(string ends, string pieces) => AnchoredShape("line", 100D, 100D, lineEnds: ends).Replace("<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom>",
        "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"100\" h=\"100\" fill=\"none\">" + pieces + "</a:path></a:pathLst></a:custGeom>");

    // Word draws nothing of a line that its arrow heads cover, whether it is a line or a path, and the heads stay.
    [Theory]
    [InlineData(null, 4D, false)]
    [InlineData(null, 8D, true)]
    [InlineData("<a:lnTo><a:pt x=\"4\" y=\"0\"/></a:lnTo>", 4D, false)]
    [InlineData("<a:lnTo><a:pt x=\"8\" y=\"0\"/></a:lnTo>", 8D, true)]
    [InlineData("<a:lnTo><a:pt x=\"1\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"2\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"4\" y=\"0\"/></a:lnTo>", 4D, false)]
    [InlineData("<a:cubicBezTo><a:pt x=\"1\" y=\"0\"/><a:pt x=\"3\" y=\"0\"/><a:pt x=\"4\" y=\"0\"/></a:cubicBezTo>", 4D, false)]
    [InlineData("<a:quadBezTo><a:pt x=\"2\" y=\"0\"/><a:pt x=\"4\" y=\"0\"/></a:quadBezTo>", 4D, false)]
    public void SaveAsPdf_LineCoveredByItsArrowHeadsIsNotDrawn(string? pieces, double length, bool both) {
        string ends = (both ? "<a:headEnd type=\"triangle\"/>" : "") + "<a:tailEnd type=\"triangle\"/>";
        string shape = pieces == null ? AnchoredShape("line", length, 0D, lineEnds: ends) : ArrowPath(ends, "<a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo>" + pieces);
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        var page = pdf.GetPage(1);
        Assert.DoesNotContain(page.Paths, path => path.IsStroked && path.StrokeColor?.ToRGBValues() == (1D, 0D, 0D));
        var heads = page.Paths.Where(path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D)).Select(path => path.GetBoundingRectangle()!.Value).ToList();
        Assert.Equal(both ? 2 : 1, heads.Count);
        Assert.Contains(heads, head => Math.Abs(head.Right - (100D + length)) < 0.1D && Math.Abs(head.Width - 6D) < 0.1D);
    }

    // A last piece shorter than the head is covered by it. The head then points from where the line enters it, at either end.
    [Theory]
    [InlineData("<a:tailEnd type=\"triangle\"/>", "<a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"0\" y=\"20\"/></a:lnTo><a:lnTo><a:pt x=\"3\" y=\"20\"/></a:lnTo>")]
    [InlineData("<a:headEnd type=\"triangle\"/>", "<a:moveTo><a:pt x=\"3\" y=\"20\"/></a:moveTo><a:lnTo><a:pt x=\"0\" y=\"20\"/></a:lnTo><a:lnTo><a:pt x=\"0\" y=\"0\"/></a:lnTo>")]
    public void SaveAsPdf_ArrowHeadCoversAShortLastPiece(string end, string pieces) {
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, ArrowPath(end, pieces)));
        double top = pdf.GetPage(1).Height - 150D;
        var shaft = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal((100D, 100D), (Math.Round(shaft.Left, 1), Math.Round(shaft.Right, 1)));
        Assert.Equal((0D, 16D), (Math.Round(top - shaft.Top, 1), Math.Round(top - shaft.Bottom, 1)));
        var head = FilledBox(pdf, 1D, 0D, 0D);
        Assert.Equal((97D, 103D), (Math.Round(head.Left, 1), Math.Round(head.Right, 1)));
        Assert.Equal((13.4D, 20D), (Math.Round(top - head.Top, 1), Math.Round(top - head.Bottom, 1)));
    }

    // A shape that names only the kind of its arrow head keeps the size that its shape type gives the head.
    [Fact]
    public void SaveAsPdf_VmlArrowHeadKeepsTheSizeOfItsShapeType() {
        const string Sized = "<v:stroke endarrow=\"block\" endarrowwidth=\"wide\" endarrowlength=\"long\"/>", Named = "<v:stroke endarrow=\"block\"/>";
        static UglyToad.PdfPig.Core.PdfRectangle Head(string type, string shape) {
            using PdfPigDocument pdf = Render("<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">" +
                $"<v:shapetype id=\"_x0000_t32\" coordsize=\"21600,21600\" o:spt=\"32\" o:oned=\"t\" path=\"m,l21600,21600e\" filled=\"f\">{type}</v:shapetype>" +
                "<v:group style=\"position:absolute;margin-left:50pt;margin-top:50pt;width:200pt;height:40pt;z-index:-1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page\" coordsize=\"200,40\">" +
                $"<v:shape type=\"#_x0000_t32\" style=\"position:absolute;left:0;top:0;width:200;height:40\" strokeweight=\"2pt\" strokecolor=\"red\">{shape}</v:shape></v:group></w:pict></w:r></w:p>");
            return FilledBox(pdf, 1D, 0D, 0D);
        }
        var sized = Head("", Sized);
        Assert.Equal(sized, Head(Sized, Named));
        Assert.True(sized.Height > Head("", Named).Height + 1D);
    }

    // Word shows all of a child that reaches past the frame of its group, turned or not.
    [Theory]
    [InlineData(0D, 0D, 100D, 100D, 45, -20.7D, -20.7D, 141.4D, 141.4D)]
    [InlineData(20D, 60D, 100D, 20D, 60, 36.3D, 21.7D, 67.3D, 96.6D)]
    [InlineData(60D, 20D, 80D, 40D, 0, 60D, 20D, 80D, 40D)]
    [InlineData(-30D, -10D, 80D, 40D, 0, -30D, -10D, 80D, 40D)]
    public void SaveAsPdf_GroupShowsAChildPastItsFrame(double x, double y, double width, double height, int degrees, double left, double top, double spanX, double spanY) {
        string Child(string fill) => $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm rot=\"{degrees * 60000}\"><a:off x=\"{Emus(x)}\" y=\"{Emus(y)}\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/></a:xfrm><a:custGeom><a:pathLst><a:path w=\"1\" h=\"1\">" +
            "<a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"1\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"1\" y=\"1\"/></a:lnTo><a:lnTo><a:pt x=\"0\" y=\"1\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>" +
            $"{fill}<a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent>{Paragraph("BOX", 240)}</w:txbxContent></wps:txbx><wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/></wps:wsp>";
        string size = $"cx=\"{Emus(100D)}\" cy=\"{Emus(100D)}\"";
        foreach (bool floating in new[] { true, false }) foreach (bool text in new[] { true, false }) foreach (bool picture in new[] { true, false }) {
            string child = Child(picture ? "<a:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>" : "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>");
            if (!text) child = Regex.Replace(child, "<wps:txbx>.*</wps:txbx>", "");
            string shape = Regex.Replace(ShadowedShape("", null, floating).Replace("2010/wordprocessingShape", "2010/wordprocessingGroup"), "<wps:wsp>.*</wps:wsp>",
                "<wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
                $"<a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr>{child}</wpg:wgp>");
            shape = Regex.Replace(shape, "<wp:extent[^>]*>", $"<wp:extent {size}/>");
            using PdfPigDocument pdf = Render((floating ? "" : Paragraph("BEFORE", 240) + Exact("", 60D)) + Paragraph("", 240, shape));
            var page = pdf.GetPage(1);
            var image = picture ? Assert.Single(page.GetImages()).BoundingBox : default;
            double[] across = { image.TopLeft.X, image.TopRight.X, image.BottomLeft.X, image.BottomRight.X }, up = { image.TopLeft.Y, image.TopRight.Y, image.BottomLeft.Y, image.BottomRight.Y };
            var box = picture ? new UglyToad.PdfPig.Core.PdfRectangle(across.Min(), up.Min(), across.Max(), up.Max()) : FilledBox(pdf, 1D, 0D, 0D);
            Assert.Equal((floating ? 100D : 36D) + left, box.Left, 0.5D);
            Assert.Equal((spanX, spanY), (Math.Round(box.Width, 1), Math.Round(box.Height, 1)));
            if (floating) Assert.Equal(150D + top, page.Height - box.Top, 0.5D);
            Assert.Equal(text ? 1 : 0, page.Letters.Count(letter => letter.Value == "X"));
        }
    }

    // A group behind the text of a cell is placed from its cell like one in front of the text, also between text columns.
    [Theory]
    [InlineData("page", 0D, "")]
    [InlineData("column", 5.4D, "")]
    [InlineData("margin", 5.4D, "")]
    [InlineData("column", 5.4D, "<w:p><w:pPr><w:sectPr><w:type w:val=\"continuous\"/><w:cols w:num=\"2\" w:space=\"720\"/></w:sectPr></w:pPr></w:p>")]
    public void SaveAsPdf_GroupBehindTheTextOfACellIsPlacedFromTheCell(string horizontal, double inside, string end) {
        string size = $"cx=\"{Emus(20D)}\" cy=\"{Emus(8D)}\"";
        string shape = AnchoredShape("rect", 20D, 8D).Replace("behindDoc=\"0\"", "behindDoc=\"1\"").Replace("positionH relativeFrom=\"page\"", $"positionH relativeFrom=\"{horizontal}\"")
            .Replace("2010/wordprocessingShape\"><wps:wsp>", "2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/>" +
                $"<wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr><wps:wsp>")
            .Replace("</wps:wsp>", "</wps:wsp></wpg:wgp>").Replace(Emus(100D), Emus(30D)).Replace(Emus(150D), Emus(25D));
        using PdfPigDocument pdf = Render(Table(300D, Row(Cell(150D, Paragraph("LEFT", 240)) + Cell(150D, Paragraph("CELL", 240, shape)))) + end + "<w:p/>");
        double text = pdf.GetPage(1).GetWords().Single(word => word.Text == "CELL").Letters[0].StartBaseLine.X;
        var box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(text - 5.4D + inside + 30D, box.Left, 0.5D);
        Assert.Equal((20D, 8D), (Math.Round(box.Width, 1), Math.Round(box.Height, 1)));
    }

    // The middle part of a connector stands where the document puts it, also outside the frame.
    [Theory]
    [InlineData(25000, 150D)]
    [InlineData(-10000, 80D)]
    [InlineData(130000, 360D)]
    public void SaveAsPdf_ConnectorTurnsWhereItsAdjustmentPutsIt(int adjustment, double middle) {
        string shape = AnchoredShape("bentConnector3", 200D, 80D).Replace("<a:avLst/>", $"<a:avLst><a:gd name=\"adj1\" fmla=\"val {adjustment}\"/></a:avLst>");
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        var parts = RedPath(pdf).SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>().ToList();
        Assert.Equal(3, parts.Count);
        Assert.Equal(middle, parts[1].From.X, 0.1D);
        Assert.Equal(middle, parts[1].To.X, 0.1D);
    }

    // Word puts what follows a positional tab on the next line when this one already reaches past the tab's place.
    [Theory]
    [InlineData("left", "left", 36D)]
    [InlineData("right", "left", 36D)]
    [InlineData("right", "center", 0D)]
    public void SaveAsPdf_PositionalTabBehindTheTextStartsANewLine(string first, string second, double left) {
        string Tab(string alignment) => $"<w:r><w:ptab w:relativeTo=\"margin\" w:alignment=\"{alignment}\" w:leader=\"none\"/></w:r>";
        using PdfPigDocument pdf = Render(Exact("NEXT", 20D, content: "<w:r><w:t>TOP</w:t></w:r>" + Tab(first) + "<w:r><w:t>SIDE</w:t></w:r>" + Tab(second)));
        double top = Baseline(pdf, "TOP");
        Assert.Equal(first == "left" ? top - 20D : top, Baseline(pdf, "SIDE"), 1);
        Assert.Equal(Baseline(pdf, "SIDE") - 20D, Baseline(pdf, "NEXT"), 1);
        var next = pdf.GetPage(1).GetWords().Single(word => word.Text == "NEXT").BoundingBox;
        if (left > 0D) Assert.Equal(left, next.Left, 1D);
        else Assert.Equal(pdf.GetPage(1).Width / 2D, next.Centroid.X, 1D);
    }

    // In a table cell Word measures from the edge of the cell what the document stores from the page, and from the edge of its
    // content what it stores from the margins. The row does not grow for it.
    [Theory]
    [InlineData("page", 136D)]
    [InlineData("margin", 146D)]
    [InlineData("page", 136D, "<w:sdt><w:sdtContent>{0}</w:sdtContent></w:sdt>")]
    [InlineData("margin", 146D, "<w:customXml w:element=\"part\">{0}</w:customXml>")]
    public void SaveAsPdf_CellMeasuresPagePositionsFromItself(string reference, double left, string wrapper = "{0}") {
        string shape = AnchoredShape("rect", 30D, 20D).Replace($"<wp:posOffset>{Emus(100D)}", $"<wp:posOffset>{Emus(0D)}")
            .Replace("relativeFrom=\"page\"", $"relativeFrom=\"{reference}\"").Replace("layoutInCell=\"1\"", "layoutInCell=\"0\"");
        string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Paragraph("LEAD", 240) + "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"200\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>" + Cell(Paragraph("LEFT", 240)) + Cell(string.Format(CultureInfo.InvariantCulture, wrapper, Paragraph("CELL", 240, shape))) + "</w:tr></w:tbl>" + Paragraph("AFTER", 240));
        var box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(left, box.Left, 0.6D);
        Assert.InRange(Baseline(pdf, "CELL") - box.Top, 130D, 145D);
        Assert.InRange(Baseline(pdf, "CELL") - Baseline(pdf, "AFTER"), 10D, 20D);
    }

    // A shadow falls in the direction and at the distance that the shape stores, behind the shape.
    [Fact]
    public void SaveAsPdf_ShapeCastsItsShadow() {
        string shape = AnchoredShape("rect", 200D, 80D).Replace("<a:noFill/>", "<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>")
            .Replace("</a:ln>", $"</a:ln><a:effectLst><a:outerShdw dist=\"{Emus(10D)}\" dir=\"5400000\" algn=\"t\" rotWithShape=\"0\"><a:srgbClr val=\"0000FF\"/></a:outerShdw></a:effectLst>");
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        var page = pdf.GetPage(1);
        var paths = page.Paths.ToList();
        int shadow = paths.FindIndex(path => path.IsFilled && path.FillColor?.ToRGBValues() == (0D, 0D, 1D));
        int box = paths.FindIndex(path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 1D, 1D));
        Assert.InRange(shadow, 0, box - 1);
        var bounds = paths[shadow].GetBoundingRectangle()!.Value;
        Assert.Equal(paths[box].GetBoundingRectangle()!.Value.Bottom - 10D, bounds.Bottom, 0.6D);
        Assert.Equal(200D, bounds.Width, 1.1D);
    }

    private static string ShadowedShape(string transform, string? rotWithShape, bool floating) {
        string shape = AnchoredShape("rect", 200D, 80D, transform).Replace("<a:noFill/>", "<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>")
            .Replace("</a:ln>", $"</a:ln><a:effectLst><a:outerShdw dist=\"{Emus(10D)}\" dir=\"0\" algn=\"ctr\"{(rotWithShape == null ? null : $" rotWithShape=\"{rotWithShape}\"")}><a:srgbClr val=\"0000FF\"/></a:outerShdw></a:effectLst>");
        return floating ? shape : Regex.Replace(shape, "<wp:anchor .*?(<wp:extent[^>]*>)<wp:wrapNone/>", "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">$1").Replace("wp:anchor>", "wp:inline>");
    }

    private static UglyToad.PdfPig.Core.PdfRectangle FilledBox(PdfPigDocument pdf, double red, double green, double blue) =>
        Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (red, green, blue)).GetBoundingRectangle()!.Value;

    // A shadow turns and flips with its shape, unless the shape says that it keeps its own direction. A shape in the line of
    // text is turned like a floating one and starts at the margin.
    [Theory]
    [InlineData("", null, 10D, 0D)]
    [InlineData(" rot=\"5400000\"", "0", 10D, 0D)]
    [InlineData(" rot=\"5400000\"", null, 0D, -10D)]
    [InlineData(" flipH=\"1\"", "0", 10D, 0D)]
    [InlineData(" flipH=\"1\"", "1", -10D, 0D)]
    [InlineData(" rot=\"5400000\" flipH=\"1\"", "1", 0D, 10D)]
    public void SaveAsPdf_ShadowFollowsATurnedOrFlippedShape(string transform, string? rotWithShape, double across, double up) {
        foreach (bool floating in new[] { true, false }) {
            using PdfPigDocument pdf = Render(Paragraph("LINE", 240, ShadowedShape(transform, rotWithShape, floating)));
            var box = FilledBox(pdf, 1D, 1D, 1D);
            var shadow = FilledBox(pdf, 0D, 0D, 1D);
            Assert.Equal(across, shadow.Centroid.X - box.Centroid.X, 0.1D);
            Assert.Equal(up, shadow.Centroid.Y - box.Centroid.Y, 0.1D);
            bool turned = transform.Contains("rot=", StringComparison.Ordinal);
            Assert.Equal((turned ? 80D : 200D, turned ? 200D : 80D), (Math.Round(box.Width), Math.Round(box.Height)));
            if (!floating) Assert.Equal(36D, box.Left, 1D);
        }
    }

    // The PDF draws a shadow in the size and form of its shape, so it reports one that Word scales or skews.
    [Theory]
    [InlineData("", false)]
    [InlineData(" sx=\"100000\" sy=\"100000\" kx=\"0\" ky=\"0\"", false)]
    [InlineData(" sx=\"50000\"", true)]
    [InlineData(" sy=\"150000\"", true)]
    [InlineData(" kx=\"1200000\"", true)]
    [InlineData(" ky=\"1200000\"", true)]
    public void SaveAsPdf_ScaledOrSkewedShadowIsReported(string attributes, bool reported) {
        foreach (bool floating in new[] { true, false }) {
            string shape = ShadowedShape("", null, floating).Replace("<a:outerShdw ", "<a:outerShdw" + attributes + " ");
            using WordDocument document = Load(Paragraph("LINE", 240, shape));
            var conversion = document.ConvertToPdfWithEvidence();
            Assert.Equal(reported, conversion.Warnings.Any(warning => warning.Code == "content-approximated" && warning.Source == "shape shadows"));
        }
    }

    // A shape that paints nothing has no shadow either, also when its outline is fully transparent.
    [Theory]
    [InlineData("<a:noFill/>")]
    [InlineData("<a:solidFill><a:srgbClr val=\"FF0000\"><a:alpha val=\"0\"/></a:srgbClr></a:solidFill>")]
    public void SaveAsPdf_ShapeWithoutFillAndOutlineCastsNoShadow(string outline) {
        string shape = ShadowedShape("", null, true).Replace("<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>", "<a:noFill/>")
            .Replace("<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", outline);
        using PdfPigDocument pdf = Render(Paragraph("LINE", 240, shape));
        Assert.DoesNotContain(pdf.GetPage(1).Paths, path => (path.IsFilled ? path.FillColor : path.StrokeColor)?.ToRGBValues() == (0D, 0D, 1D));
    }

    // The shadow of a shape that a picture fills lies behind the picture.
    [Fact]
    public void SaveAsPdf_PictureFilledShapeCastsItsShadowBehindThePicture() {
        string shape = ShadowedShape("", null, true).Replace("<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>",
            "<a:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>");
        byte[] bytes = RenderBytes(Paragraph("LINE", 240, shape));
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Left + 10D, FilledBox(pdf, 0D, 0D, 1D).Left, 0.6D);
        string content = PageContent(bytes);
        Assert.InRange(content.IndexOf("0 0 1 rg", StringComparison.Ordinal), 0, content.IndexOf(" Do", StringComparison.Ordinal));
    }

    // A text box in a header casts its outer shadow behind its text.
    [Fact]
    public void SaveAsPdf_HeaderTextBoxCastsItsShadow() {
        string box = ShadowedShape("", null, true).Replace("</wps:spPr>", "</wps:spPr><wps:txbx><w:txbxContent>" + Paragraph("BOX", 240) + "</w:txbxContent></wps:txbx>");
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), header: Paragraph("HEAD", 240, box));
        Assert.Equal(FilledBox(pdf, 1D, 1D, 1D).Left + 10D, FilledBox(pdf, 0D, 0D, 1D).Left, 0.6D);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOX");
    }

    // Borders above and below a paragraph, and its shading, reach 1.5 points past the text on a side without a border.
    [Theory]
    [InlineData("<w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"FF0000\"/></w:pBdr>")]
    [InlineData("<w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"FF0000\"/></w:pBdr>")]
    [InlineData("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FF0000\"/>")]
    public void SaveAsPdf_ParagraphDecorationReachesPastTheText(string properties) {
        using PdfPigDocument pdf = Render(Paragraph("TEXT", 240).Replace("<w:pPr>", "<w:pPr>" + properties));
        var page = pdf.GetPage(1);
        var box = Assert.Single(page.Paths, path => (path.IsFilled ? path.FillColor : path.StrokeColor)?.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value;
        Assert.Equal(34.5D, box.Left, 0.1D);
        Assert.Equal(page.Width - 34.5D, box.Right, 0.1D);
    }

    // The border below a cell paragraph takes its space and width from the row, and stands below the last of neighbours that share it.
    // A border without a size is a hairline that takes no width. A table further down in the cell changes nothing.
    [Theory]
    [InlineData("", 1, 2D)]
    [InlineData("LINE", 1, 2D)]
    [InlineData("LINE", 2, 2D)]
    [InlineData("LINE", 1, 0D)]
    [InlineData("LINE", 1, 2D, true)]
    [InlineData("LINE", 2, 2D, true)]
    public void SaveAsPdf_BottomBorderOfACellParagraphIsDrawnBelowItsLine(string text, int count, double size, bool holdsTable = false) {
        const string nested = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>";
        PdfPigDocument RenderCell(string borders) {
            string middle = "<w:p><w:pPr>" + borders + "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" + (text.Length == 0 ? "" : "<w:r><w:t>" + text + "</w:t></w:r>") + "</w:p>";
            return Render("<w:tbl><w:tblPr><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
                Paragraph("TOP", 240) + string.Concat(Enumerable.Repeat(middle, count)) + Paragraph("END", 240) + (holdsTable ? nested : "") + "</w:tc></w:tr></w:tbl><w:p/>");
        }
        using PdfPigDocument plain = RenderCell("");
        using PdfPigDocument bordered = RenderCell("<w:pBdr><w:bottom w:val=\"single\"" + (size > 0D ? " w:sz=\"16\"" : "") + " w:space=\"6\" w:color=\"FF0000\"/></w:pBdr>");

        Assert.Equal(6D + size, Baseline(plain, "END") - Baseline(bordered, "END"), 0.05D);
        var line = Assert.Single(bordered.GetPage(1).Paths.Where(path => !path.IsClipping).Select(path => path.GetBoundingRectangle()), box => box is { Width: > 100D })!.Value;
        // The 200 points of the column without the margins of the cell.
        Assert.Equal(200D - 10.8D + 3D, line.Width, 0.1D);
        // Its lower edge is the top of the next line, which lies as far above that line's text as the cell's top above the first.
        Assert.Equal(Baseline(bordered, "END") + (841.9D - 36D - Baseline(plain, "TOP")) + size / 2D, line.Centroid.Y, 0.1D);
    }

    // Word places a line-relative drawing beside the line that holds its anchor. The annotation of a ruby is no text of
    // the line, and after a line break the anchor is on the new line whether or not that line starts with a space. Only what
    // is drawn counts: no symbol without a character, no alternative for other readers and no field code, also in the run
    // that holds the result. An optional hyphen has a place in the line even where nothing shows it.
    private const string LongPart = "<w:t>MMMMMMMMMMMMMMMMMMMM</w:t><w:softHyphen/>", LongWord = LongPart + LongPart + LongPart + LongPart + LongPart + LongPart;

    [Theory]
    [InlineData("<w:r>" + LongWord + "<w:br/><w:t>B</w:t></w:r>", "<w:br/><w:t>NEXT</w:t>", "B")]
    [InlineData("<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>GUIDE</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>", "<w:br/><w:t>NEXT</w:t>", "BASE")]
    [InlineData("<w:r><w:t>FIRST</w:t><w:br/></w:r>", "<w:t xml:space=\"preserve\"> SECOND</w:t>", "SECOND")]
    [InlineData("<w:r><w:t>FIRST</w:t><w:br/></w:r>", "<w:tab/><w:t>SECOND</w:t>", "SECOND")]
    [InlineData("<w:r><w:t>FIRST</w:t><w:sym w:font=\"Wingdings\" w:char=\"0001\"/><w:sym w:font=\"Wingdings\" w:char=\"0001\"/></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><w:t xml:space=\"preserve\">FIRST </w:t><w:sym w:font=\"Wingdings\" w:char=\"F043\"/><w:sym w:font=\"Wingdings\" w:char=\"F043\"/></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><w:t>FIRST</w:t><w:sym w:font=\"Wingdings\" w:char=\"F020\"/><w:sym w:font=\"Wingdings\" w:char=\"F020\"/></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"wps\"><w:t>FIRST</w:t></mc:Choice><mc:Fallback><w:t>FALLBACK</w:t></mc:Fallback></mc:AlternateContent></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>IF </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
        "<w:r><w:t>12345</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:instrText> = 1 FIRST FIRST</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>FIRST</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/><w:instrText>QUOTE FIRST</w:instrText><w:t>HIDDEN</w:t><w:fldChar w:fldCharType=\"separate\"/><w:t>FIRST</w:t><w:fldChar w:fldCharType=\"end\"/></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><w:t>ONE</w:t><w:softHyphen/><w:br/><w:t>FIRST</w:t></w:r>", "<w:br/><w:t>NEXT</w:t>", "FIRST")]
    [InlineData("<w:r><w:t>A</w:t><w:softHyphen/><w:br/><w:t>B</w:t></w:r>", "<w:br/><w:t>NEXT</w:t>", "B")]
    [InlineData("<w:r><w:t>A</w:t><w:br/><w:softHyphen/></w:r>", "<w:t>B</w:t><w:br/><w:t>NEXT</w:t>", "B")]
    public void SaveAsPdf_LineRelativeShapeStandsBesideTheLineOfItsAnchor(string before, string after, string beside) {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr>" + before +
            "<w:r>" + LineRelativeRectangle() + "</w:r><w:r>" + after + "</w:r></w:p>");
        // Each line is 20 points high.
        Assert.InRange(RedPath(pdf).GetBoundingRectangle()!.Value.Top - Baseline(pdf, beside), 5D, 19D);
    }

    // The anchor in a header comes after the page number the page shows, whose stored result has another length.
    [Theory]
    [InlineData("1")]
    [InlineData("99999999")]
    public void SaveAsPdf_LineRelativeShapeInAHeaderStandsBesideItsLineAfterAPageField(string stored) {
        string header = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>" + stored + "</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" +
            "<w:r><w:t>A</w:t>" + LineRelativeRectangle() + "</w:r><w:r><w:br/><w:t>NEXT</w:t></w:r></w:p>";
        using PdfPigDocument pdf = Render("<w:p/>", header, "<w:p/>");
        Assert.InRange(RedPath(pdf).GetBoundingRectangle()!.Value.Top - Baseline(pdf, "1A"), 5D, 19D);
    }

    // An optional hyphen inside a line takes no room there, so the picture after it still stands on the first line.
    [Fact]
    public void SaveAsPdf_WrappedPictureAfterAnOptionalHyphenStaysOnTheFirstLine() {
        string picture = AnchoredPicture(40D, 8D, 200D, 30D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0).Replace("relativeFrom=\"paragraph\"", "relativeFrom=\"line\"");
        using WordDocument document = Load("<w:p><w:r><w:softHyphen/>" + picture + "</w:r><w:r><w:t>TEXT</w:t></w:r></w:p>");
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        using PdfPigDocument pdf = PdfPigDocument.Open(conversion.ToBytes());
        Assert.InRange(Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Top - Baseline(pdf, "TEXT"), -26D, -11D);
    }

    // The anchor is on a line of the cell that comes on the next page. The part of the paragraph on this page holds the
    // drawing, which stays beside the last line there as it does in the text.
    [Fact]
    public void SaveAsPdf_LineRelativeShapeOfACellThatSplitsStaysBesideTheLinesOnThePage() {
        string lines = string.Concat(Enumerable.Range(0, 80).Select(line => (line == 0 ? "" : "<w:r><w:br/></w:r>") + "<w:r><w:t>L" + line + "</w:t></w:r>" +
            (line == 70 ? "<w:r>" + LineRelativeRectangle() + "</w:r>" : "")));
        using PdfPigDocument pdf = Render(Table(300D, Row(Cell(300D, "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr>" + lines + "</w:p>"))) + "<w:p/>");
        double lowest = pdf.GetPage(1).GetWords().Min(word => word.Letters[0].StartBaseLine.Y);
        Assert.InRange(RedPath(pdf).GetBoundingRectangle()!.Value.Top - lowest, 5D, 19D);
    }

    private static string LineRelativeRectangle() => AnchoredShape("rect", 20D, 8D)
        .Replace("<wp:positionV relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "<wp:positionV relativeFrom=\"line\"><wp:posOffset>0");

    // Word measures a page-relative position in a cell from the cell's edge, so the margin that a table style gives the
    // first row or column moves the text and not the drawing.
    [Theory]
    [InlineData("firstRow")]
    [InlineData("firstCol")]
    public void SaveAsPdf_CellMarginOfATableStyleRegionLeavesAPageRelativeShapeInPlace(string region) {
        (double Shape, double Text) Left(string regions) {
            string style = "<w:style w:type=\"table\" w:styleId=\"Margins\"><w:name w:val=\"Margins\"/>" + regions + "</w:style>";
            string cell = Cell(200D, Paragraph("CELL", 240, AnchoredShape("rect", 20D, 8D)));
            using PdfPigDocument pdf = Render(Table(200D, Row(cell)).Replace("<w:tblPr>", "<w:tblPr><w:tblStyle w:val=\"Margins\"/>")
                .Replace("</w:tblPr>", "<w:tblLook w:val=\"00A0\" w:firstRow=\"1\" w:firstColumn=\"1\"/></w:tblPr>") + "<w:p/>", styles: style);
            return (RedPath(pdf).GetBoundingRectangle()!.Value.Left, pdf.GetPage(1).GetWords().Single(word => word.Text == "CELL").Letters[0].StartBaseLine.X);
        }
        var plain = Left("");
        var padded = Left("<w:tblStylePr w:type=\"" + region + "\"><w:tcPr><w:tcMar><w:left w:w=\"508\" w:type=\"dxa\"/></w:tcMar></w:tcPr></w:tblStylePr>");
        Assert.Equal(20D, padded.Text - plain.Text, 0.1D);
        Assert.Equal(plain.Shape, padded.Shape, 0.1D);
    }
}
