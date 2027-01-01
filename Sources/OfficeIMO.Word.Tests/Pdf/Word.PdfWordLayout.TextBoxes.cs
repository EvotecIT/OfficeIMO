using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Text boxes, turned shapes and lines that hold only an object.
public sealed partial class WordPdfWordLayoutTests {
    // Word multiplies the paragraph font's line, not the object, and leaves the added part below the object.
    [Theory]
    [InlineData(240, 0D)]
    [InlineData(259, 0D)]
    [InlineData(360, 0D)]
    [InlineData(259, 0.75D)]
    public void SaveAsPdf_InlineTextBoxTakesItsStoredHeightEffectExtentAndLeading(int line, double extent) =>
        AssertObjectLine(InlineBox(extent, "<a:noFill/>"), line, 2D * extent);

    [Theory]
    [InlineData(240, 0D)]
    [InlineData(259, 0D)]
    [InlineData(360, 0D)]
    [InlineData(259, 1D)]
    public void SaveAsPdf_LineOfOnlyAPictureTakesItsEffectExtentAndLeading(int line, double extent) =>
        AssertObjectLine(InlinePicture(extent), line, 2D * extent);

    // A trailing space does not make a picture's line taller, as in Word.
    [Fact]
    public void SaveAsPdf_PictureFollowedByASpaceKeepsThePictureLine() =>
        AssertObjectLine(InlinePicture(0D) + "</w:r><w:r><w:t xml:space=\"preserve\"> </w:t>", 360, 0D);

    private static void AssertObjectLine(string content, int line, double extents) {
        using PdfPigDocument pdf = Render(
            Paragraph("TOP", 240) + Paragraph(null, line, content) + Paragraph("BOTTOM", 240) + Paragraph("LAST", 240));
        double top = Baseline(pdf, "TOP"), bottom = Baseline(pdf, "BOTTOM"), pitch = bottom - Baseline(pdf, "LAST");
        double expected = BoxHeight + extents + (line / 240D - 1D) * pitch;
        Assert.Equal(expected, top - bottom - pitch, 0.15D);
    }

    // The leading is that of the object's own run: neither the paragraph mark nor the size of the text around it counts.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ObjectLineTakesTheLeadingOfTheFontOfItsRun(bool box) {
        string content = box ? InlineBox(0D, "<a:noFill/>") : InlinePicture(0D);
        double small = Added("20"), large = Added("60");
        Assert.InRange(small, 5D, 7D);
        Assert.Equal(3D * small, large, 0.15D);

        double Added(string size) => Height(360, size) - Height(240, size);
        double Height(int line, string size) {
            string paragraph = Paragraph(null, line, $"<w:rPr><w:sz w:val=\"{size}\"/></w:rPr>" + content).Replace("</w:pPr>", "<w:rPr><w:sz w:val=\"8\"/></w:rPr></w:pPr>");
            using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + paragraph + Paragraph("BOTTOM", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "BOTTOM");
        }
    }

    // Each line counts on its own. A picture does not stand on the leading that text, a non-breaking space or the break
    // that ends the line already carries.
    [Theory]
    [InlineData("{picture}</w:r><w:r><w:t>\u00A0</w:t>", 1)]
    [InlineData("<w:t>ONE</w:t></w:r><w:r><w:br/></w:r><w:r>{picture}", 2)]
    [InlineData("{picture}</w:r><w:r><w:br/></w:r><w:r>{picture}", 2)]
    [InlineData("{picture}</w:r><w:r><w:tab/>", 1)]
    public void SaveAsPdf_EachLineTakesItsLeadingOnce(string content, int lineCount) {
        content = content.Replace("{picture}", InlinePicture(0D));
        using PdfPigDocument lines = Render(Paragraph("TOP", 240) + Paragraph("LAST", 240));
        double pitch = Baseline(lines, "TOP") - Baseline(lines, "LAST");
        Assert.Equal(lineCount * pitch, Height(480) - Height(240), 0.15D);

        double Height(int line) {
            using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Paragraph(null, line, content) + Paragraph("BOTTOM", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "BOTTOM");
        }
    }

    // A picture lower than the line of its font stands at the bottom of that line, above the leading.
    [Fact]
    public void SaveAsPdf_LowPictureStandsAtTheBottomOfItsLine() {
        string picture = InlinePicture(0D).Replace($"cy=\"{Emus(BoxHeight)}\"", $"cy=\"{Emus(4D)}\"");
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Paragraph(null, 480, picture) + Paragraph("BOTTOM", 240) + Paragraph("LAST", 240));
        double bottom = Baseline(pdf, "BOTTOM"), pitch = bottom - Baseline(pdf, "LAST");
        Assert.Equal(3D * pitch, Baseline(pdf, "TOP") - bottom, 0.15D);
        double descent = Baseline(pdf, "TOP") - pitch - Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Bottom;
        Assert.InRange(descent, 0.15D * pitch, 0.3D * pitch);
    }

    // Before Word 2013 the paragraph mark sizes the picture's line, and a low picture stands at the bottom of its single line.
    [Fact]
    public void SaveAsPdf_LowPictureOfAnOlderDocumentStandsAtTheBottomOfItsLine() {
        string picture = InlinePicture(0D).Replace($"cy=\"{Emus(BoxHeight)}\"", $"cy=\"{Emus(4D)}\"");
        using WordDocument document = Load(Paragraph("TOP", 276) + Paragraph(null, 276, picture) + Paragraph("BOTTOM", 276) + Paragraph("LAST", 276));
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2007;
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        double bottom = Baseline(pdf, "BOTTOM"), pitch = bottom - Baseline(pdf, "LAST");
        Assert.Equal(2D * pitch, Baseline(pdf, "TOP") - bottom, 0.15D);
        Assert.InRange(bottom + pitch - Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Bottom, 0.15D * pitch, 0.3D * pitch);
    }

    // A cell and a footer lay the same line out: the picture stands on the leading, with or without a space after it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LineOfOnlyAPictureInACellTakesItsLeading(bool space) {
        string picture = InlinePicture(0D) + (space ? "</w:r><w:r><w:t xml:space=\"preserve\"> </w:t>" : null);
        double added = Bottom(360) - Bottom(240);
        using PdfPigDocument lines = Render(Paragraph("TOP", 240) + Paragraph("LAST", 240));
        double pitch = Baseline(lines, "TOP") - Baseline(lines, "LAST");
        Assert.Equal(pitch / 2D, added, 0.15D);

        double Bottom(int line) {
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Paragraph(null, line, picture)))) + Paragraph("END", 240));
            return pdf.GetPage(1).Height - Baseline(pdf, "END");
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LineOfOnlyAPictureInAFooterTakesItsLeading(bool space) {
        string picture = InlinePicture(0D) + (space ? "</w:r><w:r><w:t xml:space=\"preserve\"> </w:t>" : null);
        double added = Bottom(360) - Bottom(240);
        using PdfPigDocument lines = Render(Paragraph("TOP", 240) + Paragraph("LAST", 240));
        Assert.Equal((Baseline(lines, "TOP") - Baseline(lines, "LAST")) / 2D, added, 0.15D);

        double Bottom(int line) {
            using PdfPigDocument pdf = Render(Paragraph("BODY", 240), footer: Paragraph(null, line, picture));
            return Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Bottom;
        }
    }

    // An inline box places its text at its top, in its middle or at its bottom. Text too tall for it starts at the top.
    [Theory]
    [InlineData("ctr", 60D, 0.5D)]
    [InlineData("b", 60D, 1D)]
    [InlineData("ctr", 14D, 0D)]
    [InlineData("b", 14D, 0D)]
    public void SaveAsPdf_InlineTextBoxFollowsItsVerticalAnchor(string anchor, double height, double share) {
        double Text(string value) {
            using PdfPigDocument pdf = Render(Paragraph(null, 240, Inline(0D, Shape(0, 200D, height, "<a:noFill/>", "<a:noFill/>", Paragraph("ONE", 240), value), 200D, height)) + Paragraph("END", 240));
            return Baseline(pdf, "ONE");
        }
        using PdfPigDocument lines = Render(Paragraph("TOP", 240) + Paragraph("LAST", 240));
        double free = height - 7.2D - (Baseline(lines, "TOP") - Baseline(lines, "LAST"));
        Assert.Equal(share * free, Text("t") - Text(anchor), 0.15D);
    }

    // An inline box follows the alignment of its paragraph.
    [Fact]
    public void SaveAsPdf_InlineTextBoxFollowsTheAlignmentOfItsParagraph() {
        string box = InlineBox(0D, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>");
        using PdfPigDocument pdf = Render(Paragraph(null, 240, box, center: true) + Paragraph("END", 240));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOX");
        // The box is 100 pt wide in the middle of the page; its text starts after the inset and the outline.
        Assert.Equal(595.3D / 2D - 50D + 7.2D + 0.5D, word.Letters[0].StartBaseLine.X, 0.6D);
    }

    // An inline box starts at the indent of its paragraph's first line, after its left effect extent.
    [Theory]
    [InlineData("w:left=\"600\"", 0D, 30D)]
    [InlineData("w:left=\"600\" w:hanging=\"200\"", 0D, 20D)]
    [InlineData("w:left=\"-400\"", 0D, -20D)]
    [InlineData("w:left=\"600\"", 5D, 35D)]
    public void SaveAsPdf_InlineTextBoxFollowsTheIndentsOfItsParagraph(string indent, double extent, double expected) {
        Assert.Equal(expected, Left(indent, extent) - Left(null, 0D), 0.15D);

        double Left(string? indents, double extents) {
            string paragraph = Paragraph(null, 240, InlineBox(extents, "<a:noFill/>"));
            using PdfPigDocument pdf = Render((indents == null ? paragraph : paragraph.Insert(paragraph.IndexOf("</w:pPr>", StringComparison.Ordinal), $"<w:ind {indents}/>")) + Paragraph("END", 240));
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOX").Letters[0].StartBaseLine.X;
        }
    }

    // An indent that leaves too little room moves the box as far as the margin allows and does not narrow it.
    [Theory]
    [InlineData("w:left=\"9000\"")]
    [InlineData("w:left=\"9000\" w:right=\"4000\"")]
    public void SaveAsPdf_InlineTextBoxKeepsItsWidthUnderALargeIndent(string indents) {
        string paragraph = Paragraph(null, 240, InlineBox(0D, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>"));
        using PdfPigDocument pdf = Render(paragraph.Insert(paragraph.IndexOf("</w:pPr>", StringComparison.Ordinal), $"<w:ind {indents}/>") + Paragraph("END", 240));
        var outline = Assert.Single(pdf.GetPage(1).Paths, path => path.IsStroked && path.StrokeColor.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value;
        Assert.Equal(100D, outline.Width, 1.1D);
        Assert.InRange(outline.Right, 200D, 595.3D - 36D + 1D);
    }

    // The outline is the box's own: none, or its color and width.
    [Theory]
    [InlineData("<a:noFill/>", false)]
    [InlineData("<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", true)]
    public void SaveAsPdf_InlineTextBoxPaintsOnlyItsOwnOutline(string outline, bool painted) {
        byte[] bytes = RenderBytes(Paragraph(null, 240, InlineBox(0D, outline)));
        string content = PageContent(bytes);
        Assert.Equal(painted, content.Contains("1 0 0 RG", StringComparison.Ordinal));
        Assert.DoesNotContain("0 0 0 RG", content);
    }

    // The outline is painted inside the stored height: it takes no more room, whatever its width.
    [Fact]
    public void SaveAsPdf_OutlineOfAnInlineTextBoxTakesNoRoom() =>
        AssertObjectLine(InlineBox(0D, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>").Replace("w=\"12700\"", "w=\"50800\""), 240, 0D);

    // A stored height must not stop the export when a box holds content whose height is not known in advance.
    [Theory]
    [InlineData("<w:br w:type=\"page\"/>")]
    [InlineData("<w:br w:type=\"column\"/>")]
    [InlineData("box")]
    [InlineData("anchor")]
    [InlineData("shape")]
    [InlineData("table")]
    [InlineData("pageBreakBefore")]
    public void SaveAsPdf_InlineTextBoxKeepsAnyContent(string inner) {
        string content = inner switch {
            "box" => Paragraph("IN", 240, InlineBox(0D, "<a:noFill/>")),
            "anchor" => Paragraph("IN", 240, AnchoredShape(5, 0, 20D, "00FF00", Paragraph("DEEP", 240), "t")),
            "shape" => Paragraph("IN", 240, AnchoredShape(5, 0, 20D, "00FF00", null, "t")),
            "table" => Table(80D, Row(Cell(80D, Paragraph("IN", 240)))) + Paragraph(null, 240),
            "pageBreakBefore" => Paragraph("IN", 240).Replace("<w:pPr>", "<w:pPr><w:pageBreakBefore/>"),
            _ => Paragraph("IN", 240, inner)
        };
        using PdfPigDocument pdf = Render(Paragraph(null, 240, Inline(0D, Shape(0, 200D, 100D, "<a:noFill/>", "<a:noFill/>", content, "ctr"), 200D, 100D)) + Paragraph("END", 240));
        string text = string.Join(" ", pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text));
        Assert.Contains("IN", text);
        Assert.Contains("END", text);
    }

    // An outline without a width takes the one of the theme line its style refers to. The default theme has lines of
    // 0.5, 1 and 1.5 pt. A direct width wins.
    [Theory]
    [InlineData(1, null, 0.5D)]
    [InlineData(3, null, 1.5D)]
    [InlineData(3, 12700, 1D)]
    public void SaveAsPdf_OutlineWithoutAWidthTakesTheOneOfItsThemeLine(int themeLine, int? width, double expected) {
        const string red = "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>";
        string Styled(string shape) => shape
            .Replace(" w=\"12700\"", width == null ? null : $" w=\"{width}\"")
            .Replace("</wps:spPr>", $"</wps:spPr><wps:style><a:lnRef idx=\"{themeLine}\"><a:srgbClr val=\"000000\"/></a:lnRef><a:fillRef idx=\"0\"><a:srgbClr val=\"000000\"/></a:fillRef><a:effectRef idx=\"0\"><a:srgbClr val=\"000000\"/></a:effectRef><a:fontRef idx=\"minor\"/></wps:style>");
        foreach (string drawing in new[] {
            InlineBox(0D, red),
            AnchoredShape(1, 0, 60D, "FFFFFF", null, "t").Replace("<a:noFill/>", red),
            AnchoredShape(1, 0, 60D, "FFFFFF", Paragraph("BOX", 240), "t").Replace("<a:noFill/>", red)
        }) {
            using PdfPigDocument pdf = Render(Paragraph(null, 240, Styled(drawing)) + Paragraph("END", 240));
            var outline = Assert.Single(pdf.GetPage(1).Paths, path => path.IsStroked && path.StrokeColor.ToRGBValues() == (1D, 0D, 0D));
            Assert.Equal(expected, outline.LineWidth, 0.01D);
        }
    }

    // A gradient outline is not mapped, so the box keeps a plain border instead of losing it.
    [Fact]
    public void SaveAsPdf_InlineTextBoxWithAGradientOutlineKeepsABorder() {
        const string gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>";
        Assert.Contains("0 0 0 RG", PageContent(RenderBytes(Paragraph(null, 240, InlineBox(0D, gradient)))));
    }

    // A box that must not grow keeps every line from its top down when its text is too tall, whatever its anchor.
    [Theory]
    [InlineData("t")]
    [InlineData("ctr")]
    [InlineData("b")]
    public void SaveAsPdf_AnchoredTextBoxStartsOverflowingTextAtItsTop(string anchor) {
        string lines = string.Concat(Enumerable.Range(1, 8).Select(index => Paragraph("LINE" + index, 240)));
        using PdfPigDocument pdf = Render(Paragraph("AFTER", 240, AnchoredShape(1, 0, 60D, "DDEEDD", lines, anchor)));
        var page = pdf.GetPage(1);
        double top = page.Height - Assert.Single(page.GetWords(), word => word.Text == "LINE1").BoundingBox.Top;
        Assert.InRange(top, 153D, 162D);
    }

    // A turned box and a turned shape beside it float at their anchor, turned about their centers.
    [Theory]
    [InlineData(0)]
    [InlineData(90)]
    [InlineData(-13)]
    [InlineData(135)]
    public void SaveAsPdf_AnchoredTextBoxAndShapeTurnAboutTheirCenters(int degrees) {
        using PdfPigDocument pdf = Render(Paragraph("AFTER", 240,
            AnchoredShape(1, degrees, 60D, "339382", null, "ctr").Replace("prst=\"rect\"", "prst=\"roundRect\"") + "</w:r><w:r>" +
            AnchoredShape(2, degrees, 60D, "FFFFFF", Paragraph("A", 240, center: true), "ctr")) + Paragraph("NEXT", 240));
        var page = pdf.GetPage(1);
        var letter = Assert.Single(page.Letters, letter => letter.Value == "A" && Math.Abs(letter.StartBaseLine.X - 300D) < 40D);
        // The box spans 200 by 60 pt from (200, 150), so its center is at (300, 180) at any angle.
        double centerX = (letter.StartBaseLine.X + letter.EndBaseLine.X) / 2D, centerY = page.Height - (letter.StartBaseLine.Y + letter.EndBaseLine.Y) / 2D;
        double distance = Math.Sqrt(Math.Pow(centerX - 300D, 2D) + Math.Pow(centerY - 180D, 2D));
        Assert.InRange(distance, 0D, 8D);
        double angle = Math.Atan2(letter.StartBaseLine.Y - letter.EndBaseLine.Y, letter.EndBaseLine.X - letter.StartBaseLine.X) * 180D / Math.PI;
        Assert.Equal(degrees, angle, 0.5D);
        // The shape has the same frame: it has the same center and its long sides have the same angle.
        var fill = Assert.Single(page.Paths, path => path.IsFilled && Math.Abs(path.FillColor.ToRGBValues().g - 0x93 / 255D) < 0.01D);
        var longSides = fill.SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>()
            .OrderByDescending(side => side.Length).Take(2).ToList();
        Assert.Equal(300D, longSides.Average(side => (side.From.X + side.To.X) / 2D), 0.5D);
        Assert.Equal(180D, page.Height - longSides.Average(side => (side.From.Y + side.To.Y) / 2D), 0.5D);
        var longSide = longSides[0];
        double turned = Math.Atan2(longSide.From.Y - longSide.To.Y, longSide.To.X - longSide.From.X) * 180D / Math.PI - degrees;
        Assert.Equal(0D, Math.Sin(turned * Math.PI / 180D), 0.01D);
        // Neither drawing takes room in the flow.
        Assert.InRange(Baseline(pdf, "AFTER") - Baseline(pdf, "NEXT"), 5D, 20D);
        Assert.Single(pdf.GetPages());
    }

    // The text of the line already carries its leading, whether it stands before or after the box.
    [Theory]
    [InlineData("<w:t>ONE</w:t></w:r><w:r>{box}")]
    [InlineData("{box}</w:r><w:r><w:t>ONE</w:t>")]
    public void SaveAsPdf_TextBoxBesideTextAddsNoLeadingOfItsOwn(string content) {
        using PdfPigDocument lines = Render(Paragraph("TOP", 240) + Paragraph("LAST", 240));
        double pitch = Baseline(lines, "TOP") - Baseline(lines, "LAST");
        Assert.Equal(pitch, Height(480) - Height(240), 0.15D);

        double Height(int line) {
            using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Paragraph(null, line, content.Replace("{box}", InlineBox(0D, "<a:noFill/>"))) + Paragraph("BOTTOM", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "BOTTOM");
        }
    }

    // The room around a box moves to the next page with it, and none of the room below it is carried over without it.
    [Fact]
    public void SaveAsPdf_EffectExtentOfATextBoxStaysOnThePageOfTheBox() {
        string box = Paragraph(null, 240, InlineBox(10D, "<a:noFill/>")), bottom = Paragraph("BOTTOM", 240);
        double alone, next;
        using (PdfPigDocument pdf = Render(box + bottom)) alone = Baseline(pdf, "BOX");
        using (PdfPigDocument pdf = Render(bottom)) next = Baseline(pdf, "BOTTOM");
        int moved = 0, cut = 0;
        // Step the box over the page end, two points at a time.
        for (int space = 0; space <= 90; space += 2) {
            string filler = Paragraph("TOP", 240) + $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{(665 + space) * 20}\" w:lineRule=\"exact\"/></w:pPr></w:p>";
            using PdfPigDocument pdf = Render(filler + box + bottom);
            if (pdf.NumberOfPages == 1) continue;
            bool boxMoved = pdf.GetPage(2).GetWords().Any(word => word.Text == "BOX");
            if (boxMoved) { Assert.Equal(alone, Baseline(pdf.GetPage(2), "BOX"), 0.15D); moved++; }
            else { Assert.Equal(next, Baseline(pdf.GetPage(2), "BOTTOM"), 0.15D); cut++; }
        }
        Assert.True(moved > 0 && cut > 0);
    }

    // A box that grows with its text turns about the center of its grown size. Word keeps its upper edge at 150 pt or, when the
    // turn lays the box on its side, the left edge that its stored size has there, at 270 pt.
    [Theory]
    [InlineData(0, false)]
    [InlineData(44, false)]
    [InlineData(45, true)]
    [InlineData(90, true)]
    [InlineData(135, false)]
    [InlineData(180, false)]
    [InlineData(270, true)]
    public void SaveAsPdf_AnchoredTextBoxThatGrowsTurnsAboutItsGrownCenter(int degrees, bool sideways) {
        string text = string.Concat(Enumerable.Range(0, 8).Select(line => Paragraph("L" + line, 240)));
        UglyToad.PdfPig.Core.PdfRectangle Box(int turn) {
            using PdfPigDocument pdf = Render(Paragraph("AFTER", 240, AnchoredShape(1, turn, 60D, "339382", text, "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")));
            return Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && Math.Abs(path.FillColor.ToRGBValues().g - 0x93 / 255D) < 0.01D).GetBoundingRectangle()!.Value;
        }
        double grown = Box(0).Height;
        Assert.InRange(grown, 90D, 199D);
        var box = Box(degrees);
        Assert.Equal(sideways ? 270D + grown / 2D : 300D, (box.Left + box.Right) / 2D, 0.5D);
        Assert.Equal(sideways ? 180D : 150D + grown / 2D, 841.9D - (box.Bottom + box.Top) / 2D, 0.5D);
    }

    // The leading below a line that holds only a picture can reach past the end of the page, so it does not move the picture on.
    [Theory]
    [InlineData(259, 0.5D, 1)]
    [InlineData(480, 0.5D, 1)]
    [InlineData(480, -1D, 2)]
    public void SaveAsPdf_LeadingOfAPictureLineDoesNotMoveThePictureToTheNextPage(int line, double spare, int page) {
        double filler = 841.9D - 72D - BoxHeight - spare;
        using PdfPigDocument pdf = Render(Paragraph("FILLER", (int)Math.Round(filler * 20D)).Replace("w:lineRule=\"auto\"", "w:lineRule=\"exact\"") +
            Paragraph(null, line, InlinePicture(0D)) + Paragraph("AFTER", 240));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Single(pdf.GetPage(page).GetImages());
    }

    private static string PageContent(byte[] bytes) {
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        return string.Join("\n", pdf.GetPage(1).Operations.Select(operation => {
            using var stream = new MemoryStream();
            operation.Write(stream);
            return System.Text.Encoding.ASCII.GetString(stream.ToArray()).Trim();
        }));
    }

    private static string InlineBox(double extent, string outline) =>
        Inline(extent, Shape(0, 100D, BoxHeight, "<a:noFill/>", outline, Paragraph("BOX", 240), "t"));

    // The automatic color in a shape is the font color of the shape's style. Without one, text turns white on a dark fill.
    // Shading of the paragraph or the run is a backdrop of its own, and a highlight is not.
    [Theory]
    [InlineData("1F3864", "00AA00", null, "00AA00")]
    [InlineData("1F3864", "00AA00", "auto", "00AA00")]
    [InlineData("1F3864", "00AA00", "C00000", "C00000")]
    [InlineData("1F3864", null, null, "FFFFFF")]
    [InlineData("FFFFCC", null, null, "000000")]
    [InlineData("1F3864", "FFFFFF", null, "000000", "FFFFCC")]
    [InlineData("1F3864", "00AA00", "auto", "000000", "FFFFCC")]
    [InlineData("FFFFCC", "00AA00", null, "FFFFFF", "000000")]
    [InlineData("1F3864", "FFFFFF", null, "000000", null, "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFFCC\"/>")]
    [InlineData("1F3864", "FFFFFF", null, "FFFFFF", null, "<w:highlight w:val=\"yellow\"/>")]
    [InlineData("1F3864", null, null, "FFFFFF", null, "<w:highlight w:val=\"yellow\"/>")]
    public void SaveAsPdf_TextInAShapeTakesTheShapesFontColor(string fill, string? font, string? color, string expected, string? shading = null, string? backdrop = null) {
        string content = Paragraph(null, 240, $"<w:rPr>{(color == null ? null : $"<w:color w:val=\"{color}\"/>")}{backdrop}</w:rPr><w:t>SHAPE</w:t>");
        if (shading != null) content = content.Replace("<w:pPr>", $"<w:pPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{shading}\"/>");
        string shape = AnchoredShape(1, 0, 60D, fill, content, "t");
        if (font != null) shape = shape.Replace("</wps:spPr>", "</wps:spPr><wps:style><a:lnRef idx=\"0\"><a:srgbClr val=\"000000\"/></a:lnRef><a:fillRef idx=\"0\"><a:srgbClr val=\"000000\"/></a:fillRef>" +
            $"<a:effectRef idx=\"0\"><a:srgbClr val=\"000000\"/></a:effectRef><a:fontRef idx=\"minor\"><a:srgbClr val=\"{font}\"/></a:fontRef></wps:style>");
        using PdfPigDocument pdf = Render(Paragraph(null, 240, shape), styles: "<w:docDefaults></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Base\"><w:name w:val=\"Base\"/></w:style>");
        var (red, green, blue) = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "SHAPE").Letters[0].Color.ToRGBValues();
        Assert.Equal(expected, string.Concat(new[] { red, green, blue }.Select(part => ((int)Math.Round((double)part * 255D)).ToString("X2", CultureInfo.InvariantCulture))));
    }

    // A rule in a group, drawn a little thicker than the group's frame, shares its line with the space after it. The line
    // is as tall as the font of the rule's own run makes it, and the rule stands at its bottom.
    [Theory]
    [InlineData(24, 2D)]
    [InlineData(48, 3D)]
    public void SaveAsPdf_GroupedRuleBesideASpaceTakesOneLine(int size, double lines) {
        string Line(params string[] runs) => Paragraph(null, 240).Replace("</w:p>", string.Concat(runs) + "</w:p>");
        string Run(int halfPoints, string content) => $"<w:r><w:rPr><w:sz w:val=\"{halfPoints}\"/></w:rPr>{content}</w:r>";
        string Text(string text) => Run(24, $"<w:t xml:space=\"preserve\">{text}</w:t>");
        string rule = $"<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{Emus(144D)}\" cy=\"6097\"/><wp:docPr id=\"1\" name=\"Rule\"/><a:graphic>" +
            "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/>" +
            $"<wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(144D)}\" cy=\"6097\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{Emus(144D)}\" cy=\"6097\"/></a:xfrm></wpg:grpSpPr>" +
            $"<wps:wsp><wps:cNvPr id=\"2\" name=\"Line\"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(144D)}\" cy=\"9144\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" +
            "<a:solidFill><a:srgbClr val=\"434242\"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>";
        using PdfPigDocument pdf = Render(Line(Text("TOP")) + Line(Run(size, rule), Text(" ")) + Line(Text("END")) + Line(Text("LAST")));
        var page = pdf.GetPage(1);
        double line = Baseline(page, "END") - Baseline(page, "LAST");
        Assert.Equal(lines * line, Baseline(page, "TOP") - Baseline(page, "END"), 1);
        Assert.InRange(Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value.Bottom, Baseline(page, "END") + 0.7D * line, Baseline(page, "END") + 0.85D * line);
    }

    private static string AnchoredShape(int id, int degrees, double height, string fill, string? content, string anchor) =>
        $"<w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{id}\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
        $"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emus(200D)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}</wp:posOffset></wp:positionV>" +
        $"<wp:extent cx=\"{Emus(200D)}\" cy=\"{Emus(height)}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"{id}\" name=\"Shape{id}\"/>" +
        Shape(degrees, 200D, height, $"<a:solidFill><a:srgbClr val=\"{fill}\"/></a:solidFill>", "<a:noFill/>", content, anchor) + "</wp:anchor></w:drawing>";

    private static string Shape(int degrees, double width, double height, string fill, string outline, string? content, string anchor) =>
        "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr>" +
        $"<a:xfrm rot=\"{((degrees + 360) % 360 * 60000).ToString(CultureInfo.InvariantCulture)}\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/></a:xfrm>" +
        $"<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{fill}<a:ln w=\"12700\">{outline}</a:ln></wps:spPr>" +
        (content == null ? null : $"<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>") +
        $"<wps:bodyPr lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" anchor=\"{anchor}\"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>";
}
