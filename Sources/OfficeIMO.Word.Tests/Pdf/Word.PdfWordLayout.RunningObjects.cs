using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordPdfWordLayoutTests {
    // A group in the line of a header paragraph shows its words there, beside a table and inside one, as in the body.
    [Theory]
    [InlineData("none", null)]
    [InlineData("before", null)]
    [InlineData("around", null)]
    [InlineData("none", "LEAD")]
    [InlineData("before", "LEAD")]
    [InlineData("around", "LEAD")]
    public void SaveAsPdf_HeaderGroupInALineShowsItsText(string table, string? lead) {
        string Story() {
            string line = Paragraph(null, 240, (lead == null ? null : $"<w:t>{lead}</w:t></w:r><w:r>") + InlineGroup(100D, "<w:r><w:t>GROUPED</w:t></w:r>"));
            string cells = table == "around" ? line : Paragraph("CELL", 240);
            return table == "none" ? line : Table(300D, Row(Cell(300D, cells))) + (table == "around" ? "<w:p/>" : line);
        }
        using PdfPigDocument header = Render(Paragraph("BODY", 240), header: Story());
        using PdfPigDocument body = Render(Story());
        double Offset(PdfPigDocument pdf) => Baseline(pdf, "GROUPED") - (lead == null ? 0D : Baseline(pdf, lead));
        double Left(PdfPigDocument pdf) => pdf.GetPage(1).GetWords().Single(word => word.Text == "GROUPED").Letters[0].StartBaseLine.X;
        Assert.Equal(Left(body), Left(header), 0.1D);
        if (lead != null) Assert.Equal(Offset(body), Offset(header), 0.1D);
        Assert.True(Baseline(header, "BODY") < Baseline(header, "GROUPED"));
    }

    // The words of a group in a header cell are drawn, so the export has nothing to report about them.
    [Fact]
    public void SaveAsPdf_HeaderGroupInACellIsNotReported() {
        string line = Paragraph(null, 240, InlineGroup(100D, "<w:r><w:t>GROUPED</w:t></w:r>"));
        using WordDocument document = Load(Paragraph("BODY", 240), header: Table(300D, Row(Cell(300D, line))) + "<w:p/>");
        // A font that this machine lacks is a report of its own.
        Assert.DoesNotContain(document.ConvertToPdfWithEvidence().Warnings, warning => warning.Code != "font-family-substitution");
    }

    // The groups of a header line do not join the structure of a tagged PDF, which the body's own groups do.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_HeaderGroupInALineStaysOutOfTheStructureOfATaggedPdf(bool header) {
        string line = Paragraph(null, 240, InlineGroup(100D, "<w:r><w:t>GROUPED</w:t></w:r>"));
        byte[] bytes = header ? RenderTagged(Paragraph("BODY", 240), Table(300D, Row(Cell(300D, Paragraph("CELL", 240)))) + line) : RenderTagged(Paragraph("BODY", 240) + line);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "GROUPED");
        // Only BODY is content of the page itself.
        int content = PdfInspector.Inspect(bytes).TaggedContent!.StructureElements.Sum(element => element.MarkedContentReferenceCount);
        Assert.Equal(header, content == 1);
    }

    // A page number in a group counts the page that shows it, also when the file stores no number, the text runs down the box
    // or the group only draws it from a copy. Text that the group cannot lay out (numCol) keeps the route of a plain text box.
    [Theory]
    [InlineData("line", "", true, false)]
    [InlineData("line", "", false, false)]
    [InlineData("line", "", false, true)]
    [InlineData("line", "vert=\"vert\"", true, true)]
    [InlineData("line", "vert=\"vert270\"", true, true)]
    [InlineData("line", "numCol=\"2\"", true, true)]
    [InlineData("below", "", true, false)]
    [InlineData("cell", "", true, false)]
    [InlineData("cell", "", false, true)]
    [InlineData("cell", "vert=\"vert\"", true, true)]
    [InlineData("cell", "vert=\"vert270\"", true, false)]
    public void SaveAsPdf_HeaderGroupCountsItsPages(string place, string text, bool stored, bool anchored) {
        string group = InlineGroup(100D, "<w:fldSimple w:instr=\" PAGE \">" + (stored ? "<w:r><w:t>7</w:t></w:r>" : null) + "</w:fldSimple>").Replace("<wps:bodyPr ", "<wps:bodyPr " + text + " ");
        string line = Paragraph("LEAD", 240, anchored ? Anchored(group) : group);
        string table = Table(300D, Row(Cell(300D, place == "cell" ? line : Paragraph("CELL", 240))));
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240) + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + Paragraph("NEXT", 240),
            header: place switch { "line" => line, "below" => table + line, _ => table + "<w:p/>" });
        Assert.Equal(new[] { "1", "2" }, pdf.GetPages().Select(page => string.Concat(page.Letters.Select(letter => letter.Value).Where(value => char.IsDigit(value[0])))));
    }

    /// <summary>The same drawing, floating 50 points into the column and 5 points below the paragraph's top.</summary>
    private static string Anchored(string inline) => inline
        .Replace("<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">",
            "<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
            $"<wp:positionH relativeFrom=\"column\"><wp:posOffset>{Emus(50D)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{Emus(5D)}</wp:posOffset></wp:positionV>")
        .Replace("</wp:inline>", "</wp:anchor>").Replace("<wp:docPr", "<wp:wrapNone/><wp:docPr");

    // Text that runs down or up a box of a group starts at the side that its direction gives it. The insets stay with the sides
    // of the box: 20 points left, 5 above, 3 right and 10 below. The box is 100 by 40 points and starts at (86, 41).
    [Theory]
    [InlineData("vert", "t", true, 46D)]
    [InlineData("vert", "b", false, 46D)]
    [InlineData("vert270", "t", false, 71D)]
    [InlineData("vert270", "b", true, 71D)]
    public void SaveAsPdf_GroupTextRunsAlongItsBox(string direction, string anchor, bool right, double start) {
        string insets = $"lIns=\"{Emus(20D)}\" tIns=\"{Emus(5D)}\" rIns=\"{Emus(3D)}\" bIns=\"{Emus(10D)}\"";
        string group = Anchored(InlineGroup(100D, "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr><w:r><w:t>AB</w:t></w:r>"))
            .Replace("lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"", $"vert=\"{direction}\" anchor=\"{anchor}\" {insets}");
        using PdfPigDocument pdf = Render(Paragraph("LEAD", 240, group));
        Page page = pdf.GetPage(1);
        PdfPoint letter = page.Letters.Single(item => item.Value == "B").StartBaseLine, before = page.Letters.Single(item => item.Value == "A" && item.TextOrientation != TextOrientation.Horizontal).StartBaseLine;
        Assert.Equal(start, page.Height - before.Y, 0.1D);
        Assert.Equal(direction == "vert", letter.Y < before.Y);
        Assert.InRange(before.X, right ? 168D : 106D, right ? 183D : 121D);
    }

    // A group in a table cell is drawn or reported once: one that only the older markup holds, one that is turned as a whole, in
    // the line or floating, and one that floats in a cell with turned text are not drawn.
    [Theory]
    [InlineData("vml", "", true)]
    [InlineData("vml", "", false)]
    [InlineData("line", " rot=\"5400000\"", true)]
    [InlineData("line", " rot=\"5400000\"", false)]
    [InlineData("floating", " rot=\"5400000\"", true)]
    [InlineData("turned cell", "", true)]
    [InlineData("turned cell", "", false)]
    [InlineData("cell that was turned", "", false)]
    [InlineData("line", "", true)]
    [InlineData("floating", "", true)]
    [InlineData("upright cell", "", true)]
    [InlineData("upright cell", "", false)]
    public void SaveAsPdf_GroupInACellIsDrawnOrReported(string place, string transform, bool header) {
        const string content = "<w:r><w:t>GROUPED</w:t></w:r>";
        string group = InlineGroup(100D, content).Replace("<wpg:grpSpPr><a:xfrm>", "<wpg:grpSpPr><a:xfrm" + transform + ">");
        if (place == "vml") group = "<w:pict><v:group xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:100pt;height:50pt\" coordsize=\"1000,500\"><v:rect style=\"position:absolute;width:1000;height:500\">" +
            "<v:textbox><w:txbxContent><w:p>" + content + "</w:p></w:txbxContent></v:textbox></v:rect></v:group></w:pict>";
        else if (place != "line") group = Anchored(group);
        const string turned = "<w:textDirection w:val=\"btLr\"/>";
        string? direction = place switch {
            "turned cell" => turned,
            "cell that was turned" => "<w:tcPrChange w:id=\"1\" w:author=\"A\"><w:tcPr>" + turned + "</w:tcPr></w:tcPrChange>",
            "upright cell" => "<w:textDirection w:val=\"lrTb\"/>",
            _ => null
        };
        string table = Table(300D, Row(Cell(300D, Paragraph("LEAD", 240, group), direction), 100D)) + "<w:p/>";
        using WordDocument document = Load(Paragraph("BODY", 240) + (header ? null : table), header: header ? table : null);
        var result = document.ConvertToPdfWithEvidence();
        using PdfPigDocument pdf = PdfPigDocument.Open(result.ToBytes());
        bool drawn = pdf.GetPage(1).GetWords().Any(word => word.Text == "GROUPED");
        Assert.Equal(place is "line" or "floating" or "upright cell" && transform.Length == 0, drawn);
        Assert.Equal(drawn ? 0 : 1, result.Warnings.Count(warning => warning.Code is "native-shape-group-unsupported" or "native-mixed-text-box-layout-approximated"));
    }

    // The footnote of a later line has no room below the header's picture, so that page is laid out again over it. The
    // pictures of its lines stay, and so does one that waits for the next page. Each page has one line until then.
    [Fact]
    public void SaveAsPdf_PageLaidOutAgainForItsFootnoteKeepsItsPictures() {
        const string wrap = "<wp:wrapSquare wrapText=\"bothSides\"/>";
        string Picture(double x) => "<w:r>" + AnchoredPicture(50D, 50D, x, 0D, wrap, 0) + "</w:r>";
        using WordDocument document = Load(Exact("END", 20D, "<w:widowControl w:val=\"0\"/>", "<w:r><w:t>N1</w:t><w:br/></w:r>" + Picture(0D) + Picture(300D) +
            "<w:r><w:t>N2</w:t><w:br/></w:r>" + string.Concat(Enumerable.Range(3, 38).Select(line => $"<w:r><w:t>N{line}</w:t><w:br/></w:r>")) + Picture(0D)),
            Paragraph("HEAD", 240, AnchoredPicture(530D, 740D, 0D, 20D, wrap, 0)));
        AddFootnoteAt(document, "N2", "NOTE");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        // The header has a picture of its own on every page.
        Assert.Equal(new[] { 1, 3, 1, 1, 1, 2 }, pdf.GetPages().Select(page => page.GetImages().Count()));
        Assert.Equal(36D + 50D, pdf.GetPage(2).GetWords().Single(word => word.Text == "N3").Letters[0].StartBaseLine.X, 0.1D);
    }

    // A footnote takes room from the lines below its reference. A picture whose line goes on the next page for that goes with it.
    // Without notes a page has 38 lines.
    [Theory]
    [InlineData(5, 34, 1, 1)]
    [InlineData(5, 38, 1, 2)]
    [InlineData(5, 34, 12, 2)]
    [InlineData(35, 38, 4, 2)]
    [InlineData(43, 76, 1, 3)]
    [InlineData(43, 72, 12, 3)]
    public void SaveAsPdf_PictureGoesWithItsLineWhenAFootnoteTakesTheRoom(int reference, int anchor, int noteLines, int expected) {
        string picture = "<w:r>" + AnchoredPicture(50D, 20D, 300D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0) + "</w:r>";
        using WordDocument document = Load(Exact("N120", 20D, "<w:widowControl w:val=\"0\"/>",
            string.Concat(Enumerable.Range(1, 119).Select(line => (line == anchor ? picture : null) + $"<w:r><w:t>N{line}</w:t></w:r><w:r><w:br/></w:r>"))));
        AddFootnoteAt(document, "N" + reference, string.Join("\n", Enumerable.Repeat("NOTE", noteLines)));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(expected, Assert.Single(pdf.GetPages(), page => page.GetWords().Any(word => word.Text == "N" + anchor)).Number);
        Assert.Equal(new[] { expected }, pdf.GetPages().SelectMany(page => page.GetImages().Select(_ => page.Number)));
    }

    private static void AddFootnoteAt(WordDocument document, string word, string note) {
        document.Paragraphs[0].AddFootnote(note);
        WordPartXml.EditBody(document, body => {
            var reference = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.FootnoteReference>().Single().Parent!;
            reference.Remove();
            body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Single(text => text.Text == word).Parent!.InsertBeforeSelf(reference);
        });
    }

    // A content control in a frame's line leaves the frame where it stands, and the text that follows goes on without it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_FrameWithAContentControlKeepsItsPlace(bool header) {
        string Story(string content) => "<w:p><w:pPr><w:framePr w:wrap=\"around\" w:hAnchor=\"page\" w:x=\"6000\" w:y=\"1200\"/></w:pPr>" + content + "</w:p>" + Exact("AFTER", 20D);
        const string run = "<w:r><w:t>STATUS</w:t></w:r>";
        string control = "<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>" + run + "</w:sdtContent></w:sdt>";
        string[] Places(string content) {
            using PdfPigDocument pdf = header ? Render(Exact("BODY", 20D), header: Story(content)) : Render(Story(content));
            return pdf.GetPage(1).GetWords().Select(word => $"{word.Text} {word.Letters[0].StartBaseLine.X:0.0} {word.Letters[0].StartBaseLine.Y:0.0}").ToArray();
        }
        Assert.Equal(Places(run), Places(control));
        Assert.Contains(Places(control), place => place.StartsWith("STATUS 300", StringComparison.Ordinal));
    }

    // Tabs beside floating pictures: a tab that another one follows leaves a part of the line where it finds no stop, also an
    // empty one, for the next part. Only the last tab ends with the part it stands in.
    [Theory]
    [InlineData(1, 1)]
    [InlineData(2, 1)]
    [InlineData(3, 2)]
    [InlineData(4, 3)]
    public void SaveAsPdf_TabsBesideAPictureGoOnInTheNextPartOfTheLine(int tabs, int lines) {
        const string stops = "<w:tabs><w:tab w:val=\"center\" w:pos=\"6000\"/><w:tab w:val=\"right\" w:pos=\"11000\"/><w:tab w:val=\"right\" w:pos=\"12000\"/></w:tabs>";
        string picture = "<w:r>" + AnchoredPicture(80D, 200D, 120D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0) + "</w:r>";
        using PdfPigDocument pdf = Render(Exact("TOP", 20D, content: picture) +
            "<w:p><w:pPr>" + stops + "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r>" +
            string.Concat(Enumerable.Repeat("<w:tab/>", tabs)) + "</w:r></w:p>" + Exact("AFTER", 20D));
        Assert.Equal(20D * (lines + 1), Baseline(pdf, "TOP") - Baseline(pdf, "AFTER"), 0.1D);
    }

    // Default tab stops count from the margin on both sides of a picture.
    [Fact]
    public void SaveAsPdf_DefaultTabsBesideAPictureCountFromTheMargin() {
        string picture = "<w:r>" + AnchoredPicture(80D, 200D, 50D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0) + "</w:r>";
        using PdfPigDocument pdf = Render(Exact("TOP", 20D, content: picture) + Exact("WORD", 20D, content: "<w:r><w:tab/><w:tab/><w:tab/><w:tab/><w:tab/></w:r>"));
        Assert.Equal(0D, (pdf.GetPage(1).GetWords().Single(word => word.Text == "WORD").Letters[0].StartBaseLine.X - 36D) % 36D, 0.1D);
    }

    // Word underlines an inserted chart or shape like a word, also when its paragraph holds nothing else, and its line keeps the
    // font's room below it.
    [Theory]
    [InlineData("<w:ins w:id=\"8\" w:author=\"A\">", "</w:ins>", "")]
    [InlineData("", "", "<w:u w:val=\"single\"/>")]
    public void SaveAsPdf_UnderlinedShapeAloneInItsParagraphHasItsLine(string open, string close, string format) {
        string Body(bool marked, bool picture) => Exact("TOP", 20D) + "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" + (marked ? open : null) +
            "<w:r><w:rPr><w:sz w:val=\"48\"/>" + (marked ? format : null) + "</w:rPr>" + (picture ? InlinePicture(0D) : LineShape) + "</w:r>" + (marked ? close : null) + "</w:p>" + Exact("AFTER", 20D);
        (double Advance, int Rules) Measure(string body) {
            using PdfPigDocument pdf = Render(body);
            return (Baseline(pdf, "TOP") - Baseline(pdf, "AFTER"), HorizontalRules(pdf.GetPage(1)));
        }
        var shape = Measure(Body(true, false));
        var inserted = Measure(Body(true, true));
        Assert.Equal(inserted.Advance, shape.Advance, 0.1D);
        Assert.True(shape.Advance > Measure(Body(false, false)).Advance + 1D);
        Assert.Equal(1, shape.Rules);
    }

    private static string LineShape => Inline(0D, "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr>" +
        $"<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(101D)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>", 101D);

    // Word turns the outline of a VML box and leaves its text upright. The insets turn by the nearest quarter with the box: here
    // 20, 2, 4 and 10 points from the left, top, right and bottom of a box of 140 by 100 points, 60 points into the text area.
    [Theory]
    [InlineData(0, 80D, 62D)]
    [InlineData(90, 90D, 60D)]
    [InlineData(180, 64D, 70D)]
    [InlineData(270, 82D, 44D)]
    [InlineData(30, 80D, 62D)]
    public void SaveAsPdf_TurnedVmlBoxKeepsItsTextUpright(int rotation, double left, double top) {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;margin-left:60pt;margin-top:60pt;width:140pt;height:100pt;" +
            $"rotation:{rotation}\" stroked=\"f\"><v:textbox inset=\"20pt,2pt,4pt,10pt\"><w:txbxContent>{Exact("UPRIGHT", 20D)}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>");
        var first = pdf.GetPage(1).GetWords().Single(word => word.Text == "UPRIGHT").Letters[0];
        Assert.Equal(0D, first.EndBaseLine.Y - first.StartBaseLine.Y, 0.01D);
        using PdfPigDocument level = Render(Exact("UPRIGHT", 20D));
        Assert.Equal(36D + left, first.StartBaseLine.X, 0.1D);
        Assert.Equal(top, Baseline(level, "UPRIGHT") - first.StartBaseLine.Y, 0.1D);
    }

    // The shape type of a VML box gives its outline and the part of it that holds the text.
    [Fact]
    public void SaveAsPdf_VmlBoxTakesTheOutlineOfItsShapeType() {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">" +
            "<v:shapetype id=\"_x0000_t4\" coordsize=\"21600,21600\" o:spt=\"4\" path=\"m10800,l,10800,10800,21600,21600,10800xe\"><v:path textboxrect=\"5400,5400,16200,16200\"/></v:shapetype>" +
            "<v:shape type=\"#_x0000_t4\" style=\"position:absolute;margin-left:60pt;margin-top:60pt;width:200pt;height:100pt\" fillcolor=\"#00ff00\" stroked=\"f\">" +
            $"<v:textbox inset=\"0,0,0,0\"><w:txbxContent>{Exact("INSIDE", 20D)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>");
        Assert.Equal(36D + 60D + 50D, pdf.GetPage(1).GetWords().Single(word => word.Text == "INSIDE").Letters[0].StartBaseLine.X, 0.1D);
        var outline = Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (0D, 1D, 0D));
        // The last of the four sides closes the outline.
        Assert.Equal(3, outline.SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>().Count(line => line.From.X != line.To.X && line.From.Y != line.To.Y));
    }

    // A picture that text wraps around stands on the page of the line that holds its anchor, measured from the top of the
    // paragraph there or of the page. Only the lines of that page go around it. A page has 38 lines.
    [Theory]
    [InlineData(20, 1)]
    [InlineData(50, 2)]
    [InlineData(110, 3)]
    public void SaveAsPdf_WrappedPictureStandsOnThePageOfItsAnchor(int anchor, int page) {
        const string wrap = "<wp:wrapSquare wrapText=\"bothSides\"/>";
        string picture = "<w:r>" + AnchoredPicture(200D, 60D, 0D, 30D, wrap, 0) + "</w:r>";
        string lines = string.Concat(Enumerable.Range(1, 119).Select(line => $"<w:r><w:t>N{line}</w:t></w:r>" + (line == anchor ? picture : null) + "<w:r><w:br/></w:r>"));
        using PdfPigDocument pdf = Render(Exact("N120", 20D, "<w:widowControl w:val=\"0\"/>", lines));
        Assert.Equal(4, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(4).GetWords(), word => word.Text == "N120");
        foreach (Page part in pdf.GetPages()) {
            double[] beside = part.GetWords().Where(word => word.BoundingBox.Left > 200D).Select(word => Math.Round(part.Height - word.Letters[0].StartBaseLine.Y)).ToArray();
            Assert.Equal(part.Number == page ? 1 : 0, part.GetImages().Count());
            Assert.Equal(part.Number == page ? 4 : 0, beside.Length);
            if (part.Number == page) Assert.Equal(36D + 30D, part.Height - part.GetImages().Single().BoundingBox.Top, 0.5D);
        }
    }
}
