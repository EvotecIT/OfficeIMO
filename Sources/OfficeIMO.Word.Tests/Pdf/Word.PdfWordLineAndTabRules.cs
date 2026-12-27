using System.Globalization;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Expected positions follow Microsoft Word 16 PDF exports of documents with the same markup.
public partial class Word {
    [Theory]
    // Default stops stand half an inch apart from the margin, not from the paragraph's own indent.
    [InlineData("<w:ind w:left=\"360\"/>", 36D)]
    [InlineData("<w:ind w:left=\"1000\" w:firstLine=\"100\"/>", 72D)]
    // Text left of the margin reaches the margin first, however little it stands out.
    [InlineData("<w:ind w:left=\"-400\"/>", 0D)]
    [InlineData("<w:ind w:left=\"-3\"/>", 0D)]
    public void SaveAsPdf_DefaultTabStopsCountFromTheMargin(string indent, double expected) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{indent}</w:pPr><w:r><w:tab/><w:t>Stop</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + expected, TextFlowWord(pdf, "Stop").X, 1);
    }

    // A 52-point column has no room for the whole indent, which moves the text and not the stops.
    [Theory]
    [InlineData("<w:ind w:left=\"850\"/>", 50D)]
    [InlineData("<w:tabs><w:tab w:val=\"left\" w:pos=\"950\"/></w:tabs><w:ind w:left=\"850\"/>", 47.5D)]
    public void SaveAsPdf_TabStopsKeepTheirPlaceWhenTheIndentIsNarrowedToFit(string properties, double expected) {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr>" + properties + "</w:pPr><w:r><w:rPr><w:sz w:val=\"4\"/></w:rPr><w:t>i</w:t><w:tab/><w:t>j</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
            "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"1040\" w:space=\"400\"/><w:col w:w=\"7920\"/></w:cols></w:sectPr></w:pPr></w:p>",
            string.Format(TextFlowDefaults, string.Empty), settings: "<w:defaultTabStop w:val=\"200\"/>");
        Assert.Equal(72D + expected, TextFlowWord(pdf, "j").X, 1);
    }

    // The spaces take up the rest of the line, so both tabs stand on the next one.
    [Theory]
    [InlineData("")]
    [InlineData("<w:tab/>")]
    public void SaveAsPdf_TabAfterSpacesPastTheLineEndStartsTheNextLine(string beforeSpaces) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t>Start</w:t>{beforeSpaces}<w:t xml:space=\"preserve\">{new string(' ', 170)}</w:t><w:tab/><w:tab/><w:t>Next</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        Assert.True(TextFlowWord(pdf, "Start").Y > TextFlowWord(pdf, "Next").Y + 5D);
        Assert.Equal(72D + 72D, TextFlowWord(pdf, "Next").X, 1);
    }

    // The room ends between the first and the second default stop, so the second and the third tab each start a line of their own.
    [Fact]
    public void SaveAsPdf_TabToADefaultStopPastTheLineEndStartsTheNextLine() {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:ind w:right=\"{(int)((451.3D - 60D) * 20D)}\"/></w:pPr><w:r><w:t>Start</w:t><w:tab/><w:tab/><w:tab/><w:t>on</w:t></w:r></w:p><w:p><w:r><w:t>Next</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double line = TextFlowWord(pdf, "on").Y - TextFlowWord(pdf, "Next").Y;
        Assert.Equal(2D * line, TextFlowWord(pdf, "Start").Y - TextFlowWord(pdf, "on").Y, 1);
        Assert.Equal(72D + 36D, TextFlowWord(pdf, "on").X, 1);
    }

    [Theory]
    // The spaces of the line shrink to take the part of a word before its hyphen, as they do for a whole word.
    [InlineData(1.5D, true)]
    // Four spaces of 2.78 points give up a quarter of their width each.
    [InlineData(4D, false)]
    public void SaveAsPdf_JustifiedLineCompressesItsSpacesForTheStartOfAHyphenatedWord(double overflow, bool admitted) {
        string Body(string properties) => $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>Alpha gamma delta omega sub-division follows the line and wraps</w:t></w:r></w:p>";
        double end;
        using (PdfPigDocument free = RenderTextFlow(Body(string.Empty), string.Format(TextFlowDefaults, string.Empty)))
            end = free.GetPage(1).Letters.First(letter => letter.Value == "-").EndBaseLine.X;
        int right = (int)Math.Round((595.3D - 72D - (end - overflow)) * 20D);
        using PdfPigDocument pdf = RenderTextFlow(
            Body($"<w:ind w:right=\"{right.ToString(CultureInfo.InvariantCulture)}\"/><w:jc w:val=\"both\"/>"), string.Format(TextFlowDefaults, string.Empty));
        double first = TextFlowWord(pdf, "Alpha").Y;
        double hyphen = pdf.GetPage(1).Letters.First(letter => letter.Value == "-").StartBaseLine.Y;
        Assert.Equal(admitted, Math.Abs(first - hyphen) < 1D);
    }

    [Theory]
    [InlineData("\u00A0 ", true)]
    [InlineData(" ", false)]
    public void SaveAsPdf_SpaceAfterANoBreakSpaceDoesNotEndTheLine(string separator, bool moves) {
        string Body(string properties) => $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>Alpha gamma course.{separator}Sixth place</w:t></w:r></w:p>";
        double end;
        using (PdfPigDocument free = RenderTextFlow(Body(string.Empty), string.Format(TextFlowDefaults, string.Empty)))
            end = free.GetPage(1).Letters.First(letter => letter.Value == "S").StartBaseLine.X;
        int right = (int)Math.Round((595.3D - 72D - end - 5D) * 20D);
        using PdfPigDocument pdf = RenderTextFlow(
            Body($"<w:ind w:right=\"{right.ToString(CultureInfo.InvariantCulture)}\"/>"), string.Format(TextFlowDefaults, string.Empty));
        double course = pdf.GetPage(1).Letters.First(letter => letter.Value == "c").StartBaseLine.Y;
        Assert.Equal(moves, TextFlowWord(pdf, "Alpha").Y > course + 5D);
    }

    // Up to Word 2007 and without an East Asian default font, ideographs are the letters of one word: it starts
    // on a line of its own when it is wider than the line, and breaks wherever the line is full.
    [Fact]
    public void SaveAsPdf_IdeographsWithoutAnEastAsianDefaultFontWrapAsOneWordInWord2007Layout() {
        string part = string.Concat(Enumerable.Repeat("\u5DE5\u7A0B\u9020\u4EF7\uFF0C", 6)), word = part + part;
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:r><w:t xml:space=\"preserve\">Alpha {part}</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>{part}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty), compatibilityMode: 12);
        var lines = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).OrderByDescending(line => line.Key).Select(line => string.Concat(line.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value))).ToList();
        Assert.Equal("Alpha", lines[0]);
        Assert.Equal(word, string.Concat(lines.Skip(1)));
        Assert.Equal(3, lines.Count);
    }

    [Fact]
    public void SaveAsPdf_HeadingWithNegativeIndentsReachesIntoTheMargins() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:left=\"-400\"/></w:pPr><w:r><w:t>Opening</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:right=\"-600\"/><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>");
        Assert.Equal(72D - 20D, TextFlowWord(pdf, "Opening").X, 1);
        Assert.Equal(595.3D - 72D + 30D, pdf.GetPage(1).Letters.Last(letter => letter.Value == "g").EndBaseLine.X, 0);
    }

    [Theory]
    [InlineData("", 0D)]
    // An indent of the paragraph itself stays, without the hanging first line of the style.
    [InlineData("<w:ind w:left=\"800\"/>", 40D)]
    public void SaveAsPdf_ParagraphTakenOutOfTheListOfItsStyleLosesTheIndentsOfTheStyle(string indent, double expected) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:pStyle w:val=\"Listed\"/><w:numPr><w:numId w:val=\"0\"/></w:numPr>{indent}</w:pPr><w:r><w:t>First</w:t><w:br/><w:t>Second</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Listed\"/></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"Listed\"><w:name w:val=\"Listed\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr><w:ind w:left=\"600\" w:hanging=\"400\"/></w:pPr></w:style>");
        Assert.Equal(72D + expected, TextFlowWord(pdf, "First").X, 1);
        Assert.Equal(72D + expected, TextFlowWord(pdf, "Second").X, 1);
        Assert.Equal(72D + 30D, TextFlowWord(pdf, "Item").X, 1);
    }

    [Theory]
    [InlineData("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>", 129)]
    [InlineData("<w:dir>", "</w:dir>", 513)]
    public void SaveAsPdf_RejectsExcessiveStoryNestingBeforeLayout(string start, string end, int depth) {
        string body = string.Concat(Enumerable.Repeat(start, depth)) + "<w:p/>" + string.Concat(Enumerable.Repeat(end, depth));
        Assert.Throws<InvalidDataException>(() => RenderTextFlow(body, string.Format(TextFlowDefaults, string.Empty)));
    }

    [Fact]
    public void SaveAsPdf_TableOfContentsLinksIgnoreTheHyperlinkStyle() {
        const string link = "<w:hyperlink w:anchor=\"target\"><w:r><w:rPr><w:rStyle w:val=\"Hyperlink\"/>{1}</w:rPr><w:t>{0}</w:t></w:r></w:hyperlink>";
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> T</w:instrText></w:r><w:r><w:instrText>OC \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            string.Format(link, "Entry", string.Empty) + "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"box\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:250pt;margin-top:0;width:150pt;height:30pt;z-index:1\"><v:textbox><w:txbxContent><w:p>" +
            string.Format(link, "Boxed", string.Empty) + "</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p><w:p>" + string.Format(link, "Direct", "<w:sz w:val=\"30\"/>") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:p>" + string.Format(link, "Outside", string.Empty) + "</w:p><w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:r><w:t>Plain</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"character\" w:styleId=\"Hyperlink\"><w:name w:val=\"Hyperlink\"/><w:rPr><w:b/><w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/></w:rPr></w:style>");
        (string, double, string) Look(string text) {
            var letter = pdf.GetPage(1).GetWords().First(word => word.Text == text).Letters[0];
            return (letter.FontName!, Math.Round(letter.PointSize, 1), letter.Color.ToRGBValues().ToString()!);
        }
        Assert.Equal(Look("Plain"), Look("Entry"));
        Assert.NotEqual(Look("Plain"), Look("Outside"));
        // A text box anchored in the table of contents is not part of it.
        Assert.Equal(Look("Outside"), Look("Boxed"));
        // Formatting set on the run itself stays.
        Assert.Equal(15D, Look("Direct").Item2);
    }

    [Fact]
    public void SaveAsPdf_TabLeadersAlignFromLineToLine() {
        string Entry(string text) => $"<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9000\"/></w:tabs></w:pPr><w:r><w:t>{text}</w:t><w:tab/><w:t>1</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(Entry("Mill") + Entry("Remarks"), string.Format(TextFlowDefaults, string.Empty));
        var dots = pdf.GetPage(1).Letters.Where(letter => letter.Value == ".").ToList();
        double advance = dots[1].StartBaseLine.X - dots[0].StartBaseLine.X;
        // Every dot stands a whole number of dots from the left edge of the page.
        Assert.All(dots, dot => Assert.Equal(0D, Math.IEEERemainder(dot.StartBaseLine.X, advance), 1));
        double lastEnd = dots.Max(dot => dot.EndBaseLine.X);
        Assert.InRange(pdf.GetPage(1).Letters.First(letter => letter.Value == "1").StartBaseLine.X - lastEnd, 0D, advance);
    }

    // In a right-to-left paragraph the left indent, the first line and the number of a list item count from the right margin.
    [Theory]
    [InlineData("<w:ind w:left=\"1000\" w:right=\"400\"/>", 50D, false)]
    [InlineData("<w:ind w:left=\"1000\" w:firstLine=\"600\"/>", 80D, false)]
    [InlineData("<w:ind w:left=\"1000\" w:hanging=\"600\"/>", 20D, true)]
    [InlineData("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", 36D, false)]
    public void SaveAsPdf_RightToLeftParagraphCountsItsIndentsFromTheRight(string properties, double expected, bool inCell) {
        string body = $"<w:p><w:pPr>{properties}<w:bidi/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(inCell
                ? "<w:tbl><w:tblPr><w:tblW w:w=\"9026\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
                    $"<w:tblGrid><w:gridCol w:w=\"9026\"/></w:tblGrid><w:tr><w:tc>{body}</w:tc></w:tr></w:tbl><w:p/>"
                : body, string.Format(TextFlowDefaults, string.Empty));
        double RightEdge(string text) => pdf.GetPage(1).Letters.First(letter => letter.Value == text).EndBaseLine.X;
        Assert.Equal(595.3D - 72D - expected, RightEdge("t"), 1);
        if (properties.Contains("w:numPr")) Assert.Equal(595.3D - 72D - 18D, RightEdge("1"), 1);
    }

    // The stop counts from the right margin like the indent, which does not move it.
    [Fact]
    public void SaveAsPdf_RightToLeftTabStopsKeepTheirPlaceBesideAnIndent() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"2880\"/></w:tabs><w:bidi/><w:ind w:left=\"1440\"/></w:pPr><w:r><w:t>i</w:t><w:tab/><w:t>j</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(595.3D - 72D - 144D, pdf.GetPage(1).Letters.Single(letter => letter.Value == "j").EndBaseLine.X, 1);
    }

    // The bottom border of a paragraph in a cell spans the paragraph's indents and 1.5 points past them, which a right-to-left one counts from the right.
    [Theory]
    [InlineData("", 20D, 50D)]
    [InlineData("<w:bidi/>", 50D, 20D)]
    [InlineData("<w:bidi/>", 50D, 20D, true)]
    public void SaveAsPdf_CellParagraphBorderFollowsTheIndentsOfItsDirection(string direction, double left, double right, bool holdsTable = false) {
        string nested = holdsTable ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>" : string.Empty;
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:tbl><w:tblPr><w:tblW w:w=\"9026\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w=\"9026\"/></w:tblGrid><w:tr><w:tc>" +
            $"<w:p><w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>{direction}<w:ind w:left=\"1000\" w:right=\"1000\" w:hanging=\"600\"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>{nested}</w:tc></w:tr></w:tbl><w:p/>",
            string.Format(TextFlowDefaults, string.Empty));
        var rule = Assert.Single(pdf.GetPage(1).Paths, path => !path.IsClipping).GetBoundingRectangle()!.Value;
        Assert.Equal(72D + left - 1.5D, rule.Left, 0.3D);
        Assert.Equal(595.3D - 72D - right + 1.5D, rule.Right, 0.3D);
    }

    // Runs take their direction from their own mark, not from their letters, and follow each other in the paragraph's direction.
    // A right-to-left run reads its numbers one by one around a slash, but a decimal comma holds its number together.
    [Theory]
    [InlineData("", "<w:rtl/>", "12,34", "ab12,34cd")]
    [InlineData("", "<w:rtl/>", "12/34", "ab34/12cd")]
    [InlineData("<w:bidi/>", "<w:rtl/>", "12,34", "cd12,34ab")]
    [InlineData("<w:bidi/>", "<w:rtl/>", "12/34", "cd34/12ab")]
    [InlineData("<w:bidi/>", "", "12,34", "ab12,34cd")]
    public void SaveAsPdf_RunsAreOrderedByTheirStatedDirection(string paragraph, string run, string text, string expected) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{paragraph}</w:pPr><w:r><w:t>ab</w:t></w:r><w:r><w:rPr>{run}</w:rPr><w:t>{text}</w:t></w:r><w:r><w:t>cd</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(expected, string.Concat(pdf.GetPage(1).Letters.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)));
    }

    // Arabic letters connect across runs of one format, so a word that editing split keeps its shape and width.
    [Fact]
    public void SaveAsPdf_ArabicWordSplitIntoRunsIsSetAsOneWord() {
        string? family = new[] { "Arial", "DejaVu Sans" }.FirstOrDefault(name => OfficeIMO.Pdf.PdfEmbeddedFontFamily.TryFromSystem(name, out _));
        if (family == null) return;
        double Width(params string[] parts) {
            string runs = string.Concat(parts.Select(part =>
                $"<w:r><w:rPr><w:rFonts w:ascii=\"{family}\" w:hAnsi=\"{family}\" w:cs=\"{family}\"/><w:rtl/></w:rPr><w:t>{part}</w:t></w:r>"));
            using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:bidi/></w:pPr>{runs}</w:p>", string.Format(TextFlowDefaults, string.Empty));
            return 595.3D - 72D - pdf.GetPage(1).Letters.Min(letter => letter.StartBaseLine.X);
        }
        Assert.Equal(Width("\u0633\u0645\u0633\u0645"), Width("\u0633", "\u0645\u0633", "\u0645"), 1);
    }

    private static string FloatingRectangle(string wrap) =>
        "<w:r><w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
        "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV>" +
        $"<wp:extent cx=\"1270000\" cy=\"508000\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>{wrap}<wp:docPr id=\"1\" name=\"Shape\"/><wp:cNvGraphicFramePr/>" +
        "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr/>" +
        "<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"508000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"00BFB3\"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";

    [Fact]
    public void SaveAsPdf_TextWrapsAroundAFloatingShape() {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p>{FloatingRectangle("<wp:wrapSquare wrapText=\"bothSides\"/>")}<w:r><w:t>Beside</w:t></w:r></w:p><w:p><w:r><w:t>Below</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + 100D, TextFlowWord(pdf, "Beside").X, 1);
        Assert.Equal(72D + 100D, TextFlowWord(pdf, "Below").X, 1);
        // The shape takes no room of its own in the text.
        Assert.InRange(TextFlowWord(pdf, "Beside").Y - TextFlowWord(pdf, "Below").Y, 10D, 13D);
        Assert.InRange(TextFlowWord(pdf, "Beside").Y, 841.9D - 72D - 13D, 841.9D - 72D);
    }

    // Ten points are free before the shape, less than the first line's indent of 18, so the line starts after the shape with its indent.
    [Fact]
    public void SaveAsPdf_FirstLineIndentPassesRoomBeforeAShapeThatIsNarrower() {
        string shape = FloatingRectangle("<wp:wrapSquare wrapText=\"bothSides\"/>").Replace("relativeFrom=\"column\"><wp:posOffset>0<", "relativeFrom=\"column\"><wp:posOffset>127000<");
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:ind w:firstLine=\"360\"/></w:pPr>{shape}<w:r><w:t>I am</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + 110D + 18D, TextFlowWord(pdf, "I").X, 1);
    }

    // The runs before the shape keep the order they have on a line of their own.
    [Fact]
    public void SaveAsPdf_StatedDirectionsHoldOnALineThatAShapeDivides() {
        string shape = FloatingRectangle("<wp:wrapSquare wrapText=\"bothSides\"/>").Replace("relativeFrom=\"column\"><wp:posOffset>0<", "relativeFrom=\"column\"><wp:posOffset>1270000<");
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:bidi/></w:pPr>{shape}<w:r><w:rPr><w:rtl/></w:rPr><w:t>12</w:t></w:r><w:r><w:t>34 {new string('m', 11)}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        var letters = pdf.GetPage(1).Letters;
        double X(string value) => letters.First(letter => letter.Value == value).StartBaseLine.X;
        Assert.Equal(letters.First(letter => letter.Value == "1").StartBaseLine.Y, letters.First(letter => letter.Value == "m").StartBaseLine.Y, 1);
        Assert.True(Math.Abs(X("m") - X("1")) > 100D);
        Assert.True(X("4") < X("1"), $"34 stands at {X("3"):F1} and 12 at {X("1"):F1}.");
    }

    // The shape starts 15 points below the line's top. Only a line with text raised or lowered by 5 points reaches it. Checked against Word.
    [Theory]
    [InlineData(0, 0D)]
    [InlineData(-10, 100D)]
    [InlineData(10, 100D)]
    public void SaveAsPdf_LineWithRaisedOrLoweredTextStandsBesideAShapeItReaches(int position, double indent) {
        string shape = FloatingRectangle("<wp:wrapSquare wrapText=\"bothSides\"/>")
            .Replace("relativeFrom=\"paragraph\"><wp:posOffset>0<", "relativeFrom=\"paragraph\"><wp:posOffset>190500<");
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:spacing w:line=\"480\" w:lineRule=\"auto\"/></w:pPr>{shape}<w:r><w:t xml:space=\"preserve\">Plain </w:t></w:r>" +
            $"<w:r><w:rPr><w:position w:val=\"{position}\"/></w:rPr><w:t>Moved</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + indent, TextFlowWord(pdf, "Plain").X, 1);
    }

    [Fact]
    public void SaveAsPdf_TabsNextToAFloatingShapeFillTheirLines() {
        string Body(string drawing) => $"<w:p>{drawing}<w:r>{string.Concat(Enumerable.Repeat("<w:tab/>", 14))}</w:r></w:p><w:p><w:r><w:t>Next</w:t></w:r></w:p>";
        using PdfPigDocument plain = RenderTextFlow(Body(string.Empty), string.Format(TextFlowDefaults, string.Empty));
        using PdfPigDocument pdf = RenderTextFlow(Body(FloatingRectangle("<wp:wrapNone/>")), string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(TextFlowWord(plain, "Next").Y, TextFlowWord(pdf, "Next").Y, 1);
    }

    [Fact]
    public void SaveAsPdf_ListItemTextStopsAtItsTabStops() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:tabs><w:tab w:val=\"left\" w:pos=\"5000\"/></w:tabs></w:pPr><w:r><w:t>Item</w:t><w:tab/><w:t>Stop</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + 250D, TextFlowWord(pdf, "Stop").X, 1);
    }

    [Fact]
    public void SaveAsPdf_StruckListItemStrikesItsNumber() {
        const string struck = "<w:rPr><w:strike/></w:rPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>{struck}</w:pPr><w:r>{struck}<w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double number = TextFlowWord(pdf, "Item").X - 1D;
        Assert.Contains(pdf.GetPage(1).Paths, path => path.GetBoundingRectangle() is { } rule && rule.Width > 1D && rule.Left < number);
    }

    [Fact]
    public void SaveAsPdf_NumberingLevelAlignsItsParagraphBeforeTheStyle() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:pStyle w:val=\"Centered\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Centered\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>Own</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"Centered\"><w:name w:val=\"Centered\"/><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:style>",
            numberingLevel: "<w:pPr><w:jc w:val=\"left\"/><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>");
        Assert.Equal(72D + 36D, TextFlowWord(pdf, "Item").X, 1);
        Assert.True(TextFlowWord(pdf, "Own").X > 400D);
    }

    [Fact]
    public void SaveAsPdf_EastAsianLineEndsBeforeALatinWordOfTheNextRun() {
        const string ideograph = "\u5DE5";
        string text = string.Concat(Enumerable.Repeat(ideograph, 44));
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t>{text}</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>MR</w:t></w:r><w:r><w:t>{text}</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty).Replace("<w:sz w:val=\"20\"/>", "<w:sz w:val=\"20\"/><w:lang w:val=\"en-US\" w:eastAsia=\"zh-CN\"/>"));
        var letters = pdf.GetPage(1).Letters;
        var first = letters.First(letter => letter.Value == "M").StartBaseLine;
        Assert.Equal(first.Y, letters.First(letter => letter.Value == "R").StartBaseLine.Y, 1);
        Assert.Equal(72D, first.X, 1);
    }

    // An en space ends a line like any other space, also in text whose formatting changes before the next ordinary space.
    [Fact]
    public void SaveAsPdf_LineEndsAtAnEnSpaceOfALongUnspacedText() {
        string text = string.Concat(Enumerable.Repeat("trial\u2002phase\u2002", 5));
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t xml:space=\"preserve\">Alpha {text}</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(TextFlowWord(pdf, "Alpha").Y, pdf.GetPage(1).Letters.First(letter => letter.Value == "t").StartBaseLine.Y, 1);
    }

    // A document without a theme part takes its theme colours from Word's own current theme, whatever value it states beside them.
    [Theory]
    [InlineData("w:themeColor=\"text2\"", 0x0E2841)]
    [InlineData("w:val=\"112233\" w:themeColor=\"hyperlink\"", 0x467886)]
    [InlineData("w:themeColor=\"accent1\"", 0x156082)]
    public void SaveAsPdf_ThemeColorsWithoutAThemePartComeFromTheDefaultTheme(string color, int expected) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:rPr><w:color {color}/></w:rPr><w:t>Text</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        var (red, green, blue) = pdf.GetPage(1).Letters[0].Color!.ToRGBValues();
        Assert.Equal(expected, (int)Math.Round(red * 255D) << 16 | (int)Math.Round(green * 255D) << 8 | (int)Math.Round(blue * 255D));
    }

    // Wide spaces at a line end hang past it, as ordinary ones do. A thin space keeps the words around it together.
    [Theory]
    [InlineData("\u2003", true)]
    [InlineData("\u2009", false)]
    public void SaveAsPdf_RightAlignedLineEndsBeforeItsWideSpaces(string space, bool hangs) {
        List<UglyToad.PdfPig.Content.Letter> Render(string between) {
            string text = "Alpha " + string.Concat(Enumerable.Repeat("trial" + between, 30));
            using PdfPigDocument pdf = RenderTextFlow(
                $"<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
            return pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        }
        List<UglyToad.PdfPig.Content.Letter> letters = Render(space);
        double first = letters[0].StartBaseLine.Y;
        var line = letters.Where(letter => Math.Abs(letter.StartBaseLine.Y - first) < 1D).ToList();
        Assert.Equal(hangs, line.Count > "Alpha".Length);
        Assert.Equal(hangs ? "l" : "a", line[line.Count - 1].Value);
        if (!hangs) return;
        Assert.Equal(595.3D - 72D, line[line.Count - 1].EndBaseLine.X, 1);
        Assert.Equal(595.3D - 72D, letters[letters.Count - 1].EndBaseLine.X, 1);
        // A space in a run of its own does the same.
        List<UglyToad.PdfPig.Content.Letter> runs = Render($"</w:t></w:r><w:r><w:t>{space}</w:t></w:r><w:r><w:t>");
        Assert.Equal(letters.Count, runs.Count);
        Assert.All(letters.Zip(runs, (together, apart) => apart.StartBaseLine.X - together.StartBaseLine.X), shift => Assert.InRange(shift, -1D, 1D));
    }

    // Word underlines only what fits of the spaces, whichever runs they are in.
    [Fact]
    public void SaveAsPdf_RightAlignedLineEndsBeforeAnUnderlinedWideSpaceInItsOwnRun() {
        double End(string spaces) {
            using PdfPigDocument pdf = RenderTextFlow("<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t xml:space=\"preserve\">" + new string('n', 60) + "</w:t></w:r>" + spaces + "<w:r><w:t>" + new string('n', 60) + "</w:t></w:r></w:p>",
                string.Format(TextFlowDefaults, string.Empty));
            var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "n").ToList();
            return letters.Where(letter => Math.Abs(letter.StartBaseLine.Y - letters[0].StartBaseLine.Y) < 1D).Max(letter => letter.EndBaseLine.X);
        }
        const string underlined = "<w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t>\u2003</w:t></w:r>";
        string many = string.Concat(Enumerable.Repeat("\u2003", 20));
        Assert.InRange(End("<w:r><w:t>" + many + "</w:t></w:r>" + underlined), 595.3D - 72D - 13D, 595.3D - 72D + 0.5D);
    }

    // Word underlines the wide space that ends a line, but not past the edge of the text. Checked against Word.
    [Theory]
    [InlineData("Alpha ", false)]
    [InlineData("", false)]
    [InlineData("A ", true)]
    [InlineData("AA", true)]
    [InlineData("AA", true, "<w:jc w:val=\"both\"/>")]
    [InlineData("", false, "<w:jc w:val=\"both\"/>")]
    public void SaveAsPdf_UnderlineCoversAWideSpaceAtTheLineEndUpToTheEdge(string before, bool reachesEdge, string alignment = "") {
        string text = before + string.Concat(Enumerable.Repeat("trial\u2003", 30));
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{alignment}</w:pPr><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        double first = letters[0].StartBaseLine.Y;
        double end = letters.Where(letter => Math.Abs(letter.StartBaseLine.Y - first) < 1D).Max(letter => letter.EndBaseLine.X);
        double underline = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()!.Value).Where(line => Math.Abs(line.Bottom - first) < 4D).Max(line => line.Right);
        Assert.Equal(reachesEdge, end + 10D > 595.3D - 72D);
        Assert.Equal(Math.Min(end + 10D, 595.3D - 72D), underline, 0);
    }

    // A justified line that is not stretched keeps the underline of the wide space that ends it.
    [Theory]
    [InlineData("", "Alpha beta", "<w:doNotExpandShiftReturn/>")]
    [InlineData("<w:tabs><w:tab w:val=\"center\" w:pos=\"3000\"/></w:tabs>", "Alpha beta</w:t><w:tab/><w:t>gamma", null)]
    public void SaveAsPdf_UnderlineCoversTheWideSpaceOfAJustifiedLineThatIsNotStretched(string tabs, string text, string? compatibility) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{tabs}<w:jc w:val=\"both\"/></w:pPr><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t>{text}\u2003</w:t><w:br/></w:r><w:r><w:t>Next</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), compatibility: compatibility);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        double first = letters[0].StartBaseLine.Y;
        double end = letters.Where(letter => Math.Abs(letter.StartBaseLine.Y - first) < 1D).Max(letter => letter.EndBaseLine.X);
        double underline = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()!.Value).Where(line => Math.Abs(line.Bottom - first) < 4D).Max(line => line.Right);
        Assert.True(end < 400D);
        Assert.Equal(end + 10D, underline, 0);
    }

    // The underlined space hangs past a justified line, so the text before it reaches the edge.
    [Theory]
    [InlineData(15)]
    [InlineData(14)]
    public void SaveAsPdf_JustifiedLineBeforeAnUnderlinedWideSpaceReachesTheEdge(int compatibilityMode) {
        string text = "Alpha " + string.Concat(Enumerable.Repeat("trial\u2003", 30));
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty), compatibilityMode: compatibilityMode);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        Assert.Equal(595.3D - 72D, letters.Where(letter => Math.Abs(letter.StartBaseLine.Y - letters[0].StartBaseLine.Y) < 1D).Max(letter => letter.EndBaseLine.X), 1);
    }

    // The space before the tab stands inside the line, so the leader still reaches its stop.
    [Fact]
    public void SaveAsPdf_LeaderAfterAWideSpaceReachesItsStop() {
        double LastDot(string space) {
            using PdfPigDocument pdf = RenderTextFlow(
                $"<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:leader=\"dot\" w:pos=\"4000\"/></w:tabs></w:pPr><w:r><w:t>Name{space}</w:t><w:tab/></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
            return pdf.GetPage(1).Letters.Where(letter => letter.Value == ".").Max(letter => letter.EndBaseLine.X);
        }
        Assert.Equal(LastDot(string.Empty), LastDot("\u2003"), 1);
    }

    // A page break inside a list item leaves the number where it is; the text after it keeps the item's indent.
    [Fact]
    public void SaveAsPdf_ListItemKeepsItsIndentsAcrossAPageBreak() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Before</w:t><w:br w:type=\"page\"/><w:t>After</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:br w:type=\"page\"/><w:t>Later</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double Left(int page, string text) => pdf.GetPage(page).GetWords().First(word => word.Text.StartsWith(text, StringComparison.Ordinal)).Letters[0].StartBaseLine.X;
        Assert.Equal(72D + 18D, Left(1, "1"), 1);
        Assert.Equal(72D + 36D, Left(1, "Before"), 1);
        Assert.Equal(72D + 36D, Left(2, "After"), 1);
        Assert.Equal(72D + 18D, Left(3, "2"), 1);
        Assert.Equal(72D + 36D, Left(3, "Later"), 1);
    }

    // The text of a box or a nested content control is drawn in its own font also when nothing else in the document uses it.
    [Theory]
    [InlineData("<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"box\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:50pt;margin-top:20pt;width:200pt;height:40pt\"><v:textbox><w:txbxContent>{0}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>")]
    [InlineData("<w:sdt><w:sdtContent><w:sdt><w:sdtContent>{0}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>")]
    public void SaveAsPdf_TextInABoxOrContentControlUsesItsOwnFont(string container) {
        string? family = new[] { "Georgia", "DejaVu Serif" }.FirstOrDefault(name => OfficeIMO.Pdf.PdfEmbeddedFontFamily.TryFromSystem(name, out _));
        if (family == null) return;
        string paragraph = $"<w:p><w:r><w:rPr><w:rFonts w:ascii=\"{family}\" w:hAnsi=\"{family}\"/></w:rPr><w:t>Boxed</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:t>Plain</w:t></w:r></w:p>" + string.Format(container, paragraph), string.Format(TextFlowDefaults, string.Empty));
        Assert.Contains(family.Replace(" ", string.Empty), pdf.GetPage(1).Letters.First(letter => letter.Value == "B").FontName!.Replace(" ", string.Empty));
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:rPr><w:b/></w:rPr></w:r>")]
    public void SaveAsPdf_SectionMarkWithoutTextAddsNoLine(string run) {
        const string section = "<w:sectPr><w:type w:val=\"continuous\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:pPr>{section}</w:pPr>{run}</w:p>" +
            $"<w:p><w:r><w:t>Second</w:t></w:r></w:p><w:p><w:pPr>{section}</w:pPr><w:r><w:t>Third</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(TextFlowWord(pdf, "Second").Y - TextFlowWord(pdf, "Third").Y, TextFlowWord(pdf, "First").Y - TextFlowWord(pdf, "Second").Y, 1);
    }

    [Theory]
    [InlineData("", "", true)]
    [InlineData("<w:bidi/>", "", true)]
    [InlineData("<w:bidi/>", "<w:rtl/>", false)]
    public void SaveAsPdf_DirectionComesFromTheSettingsAndNotFromTheText(string bidi, string mark, bool leftToRight) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{bidi}</w:pPr><w:r><w:rPr>{mark}</w:rPr><w:t xml:space=\"preserve\">\u05E9\u05DC\u05D5\u05DD \u05D0\u05D1\u05D2 </w:t></w:r><w:r><w:t>Latin</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        double latin = letters.First(letter => letter.Value == "L").StartBaseLine.X;
        double hebrew = letters.First(letter => letter.Value == "\u05E9").StartBaseLine.X;
        Assert.Equal(leftToRight, hebrew < latin);
        // The Hebrew words keep their own order either way.
        Assert.True(letters.First(letter => letter.Value == "\u05D0").StartBaseLine.X < hebrew - 10D);
        double edge = bidi.Length == 0 ? letters.Min(letter => letter.GlyphRectangle.Left) - 72D : 595.3D - 72D - letters.Max(letter => letter.GlyphRectangle.Right);
        Assert.InRange(edge, -1D, 2D);
    }

    [Fact]
    public void SaveAsPdf_SpacesPastTheEndOfAJustifiedLineKeepTheNextWordOffIt() {
        string Body(string properties) => $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t xml:space=\"preserve\">Alpha gamma delta omega{new string(' ', 20)}z more words follow the line and wrap</w:t></w:r></w:p>";
        double end;
        using (PdfPigDocument free = RenderTextFlow(Body(string.Empty), string.Format(TextFlowDefaults, string.Empty)))
            end = free.GetPage(1).Letters.First(letter => letter.Value == "z").StartBaseLine.X;
        // The spaces are 55.6 points wide and give up a quarter of that, far less than they run past the line.
        int right = (int)Math.Round((595.3D - 72D - (end - 30D)) * 20D);
        using PdfPigDocument pdf = RenderTextFlow(
            Body($"<w:ind w:right=\"{right.ToString(CultureInfo.InvariantCulture)}\"/><w:jc w:val=\"both\"/>"), string.Format(TextFlowDefaults, string.Empty));
        Assert.True(TextFlowWord(pdf, "Alpha").Y > TextFlowWord(pdf, "z").Y + 5D);
    }
}
