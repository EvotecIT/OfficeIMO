using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Word rounds what it paints to a device grid: steps of 1/600 inch in Word for Windows, which writes its page slightly larger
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

    // The positions in the tests below are the ones Word for Windows writes for the same text, in steps of 1/600 inch from the page's top left corner.
    // The tests bring fonts with the metrics Word used.
    private const string SingleSpacing = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>";

    private static string GridRun(string text, int halfPoints, string font = "Arial", string? formatting = null) =>
        $"<w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"/>{formatting}<w:sz w:val=\"{halfPoints}\"/></w:rPr>{text}</w:r>";

    private static string GridText(string text, int halfPoints, string font = "Arial", string? formatting = null) =>
        GridRun("<w:t>" + text + "</w:t>", halfPoints, font, formatting);

    private static string GridParagraph(string runs, string properties = SingleSpacing) => "<w:p><w:pPr>" + properties + "</w:pPr>" + runs + "</w:p>";

    // Puts the content on a page of its own whose left margin is the given number of twentieths of a point.
    private static PdfPigDocument RenderOnDeviceGrid(string body, int left, WordPdfWordEdition edition = WordPdfWordEdition.WordForWindows,
        WordCompatibilityMode mode = WordCompatibilityMode.Word2013, bool tagged = false) {
        using var document = Load(body + "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
            $"<w:pgMar w:top=\"720\" w:right=\"1134\" w:bottom=\"720\" w:left=\"{left}\" w:header=\"300\" w:footer=\"300\" w:gutter=\"0\"/></w:sectPr></w:pPr></w:p>");
        document.CompatibilitySettings.CompatibilityMode = mode;
        PdfCreateOptions options = WordPdfTestFonts.CreateOptions();
        if (tagged) options.TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers;
        return PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, WordEdition = edition, UseExactPlacement = false, PdfOptions = options
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    // The device writes its page 0.04 mm larger than it is.
    private static int Step(double position, double pageExtent) => (int)Math.Round(position / 0.12D / (1D + 0.04D * 72D / 25.4D / pageExtent));

    private static int[] Columns(PdfPigDocument pdf, string letters) {
        var page = pdf.GetPage(1);
        return letters.Select(letter => Step(Assert.Single(page.Letters, candidate => candidate.Value == letter.ToString()).StartBaseLine.X, page.Width)).ToArray();
    }

    // A4 is 595.3 by 841.9 points in the document and 4961 by 7016 steps on the device. Rows count from the top of the device's page.
    [Fact]
    public void ThePageIsAsLargeAsTheDevicesPage() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("A", 22)), 1440);

        var page = pdf.GetPage(1);
        Assert.Equal(595.32D, page.Width, 3);
        Assert.Equal(841.92D, page.Height, 3);
        Assert.Equal(46.32D, page.Height - Assert.Single(page.Letters).StartBaseLine.Y, 2);
    }

    // A left margin of 20 mm lies halfway between two columns. The text and the table count from the lower one, and every cell counts from its own edge.
    [Fact]
    public void TextCellsAndTableRulesCountFromTheRoundedMargin() {
        int[] widths = { 579, 583, 587 };
        string borders = string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side => $"<w:{side} w:val=\"single\" w:sz=\"4\" w:color=\"000000\"/>"));
        string[] alignments = { string.Empty, "<w:jc w:val=\"center\"/>", "<w:jc w:val=\"right\"/>" };
        string cells = string.Concat(widths.Select((width, index) =>
            $"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/></w:tcPr>" + GridParagraph(GridText("LCR"[index].ToString(), 20), SingleSpacing + alignments[index]) + "</w:tc>"));
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("E", 20)) +
            $"<w:tbl><w:tblPr><w:tblW w:w=\"1749\" w:type=\"dxa\"/><w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type=\"fixed\"/>" +
            "<w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>" +
            string.Concat(widths.Select(width => $"<w:gridCol w:w=\"{width}\"/>")) + "</w:tblGrid><w:tr>" + cells + "</w:tr></w:tbl>", 1134);

        var page = pdf.GetPage(1);
        Assert.Equal(new[] { 472, 520, 807, 1099 }, Columns(pdf, "ELCR"));
        Assert.Equal(new[] { 472, 713, 956, 1201 }, page.Paths.Where(path => path.IsFilled).SelectMany(path => path).Select(part => part.GetBoundingRectangle()!.Value)
            .Where(rule => rule.Height > rule.Width).Select(rule => Step(rule.Left, page.Width)).Distinct().OrderBy(column => column));
    }

    // The space above a paragraph, its text and what follows the text, leading and space together, are each rounded.
    [Theory]
    [InlineData("w:before=\"0\" w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"", 387, 500, 681, 794)]
    [InlineData("w:before=\"0\" w:after=\"0\" w:line=\"257\" w:lineRule=\"exact\"", 386, 493, 600, 707, 814, 921, 1029, 1136, 1243, 1350)]
    public void LinesOfAParagraphAreRoundedPartByPart(string spacing, params int[] expected) {
        string body = string.Concat(Enumerable.Range(0, expected.Length / 2).Select(index =>
            GridParagraph(GridText(((char)('A' + index * 2)).ToString(), 22) + "<w:r><w:br/></w:r>" + GridText(((char)('B' + index * 2)).ToString(), 22), $"<w:spacing {spacing}/>")));
        using PdfPigDocument pdf = RenderOnDeviceGrid(body, 1440);

        Assert.Equal(expected, Rows(pdf, expected.Length));
    }

    // Arial reaches higher and Times New Roman lower. Triple spacing adds twice the taller of the two boxes, not twice the height of the line.
    [Fact]
    public void LineSpacingIsAShareOfTheTallestRun() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(string.Concat("ABCDE".Select(letter => GridParagraph(GridText(letter.ToString(), 22) + GridText("m", 22, "Times New Roman"),
            "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"720\" w:lineRule=\"auto\"/>"))), 1440);

        Assert.Equal(new[] { 386, 703, 1019, 1336, 1653 }, Rows(pdf, 5));
    }

    private static int[] Rows(PdfPigDocument pdf, int count) {
        var page = pdf.GetPage(1);
        return Enumerable.Range('A', count).Select(letter =>
            Step(page.Height - Assert.Single(page.Letters, candidate => candidate.Value == ((char)letter).ToString()).StartBaseLine.Y, page.Height)).ToArray();
    }

    // Text in another font starts where the painted text ends, not where the unrounded layout does.
    [Fact]
    public void RunsContinueWhereThePaintedTextEnds() {
        const string Times = "Times New Roman";
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("A", 21, Times) + GridText("B", 21, Times, "<w:b/>") + GridText("C", 21, Times) +
            GridText("D", 21) + GridText("E", 21, Times, "<w:i/>") + GridText("F", 21, Times)), 1440);

        Assert.Equal(new[] { 600, 664, 722, 780, 844, 897 }, Columns(pdf, "ABCDEF"));
    }

    // The font gives "w" 1479 of 2048 units. The width a PDF lists for it, 722 thousandths, would round to a step less.
    [Fact]
    public void GlyphsAdvanceByTheWidthOfTheirFont() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("wZ", 28)), 1440);

        Assert.Equal(new[] { 600, 685 }, Columns(pdf, "wZ"));
    }

    // A ten point "i" is 18.4 steps wide and the space between the letters 2.1. Word rounds them one by one, to 18 and 2.
    [Fact]
    public void SpaceBetweenLettersIsRoundedByItself() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText(new string('i', 40), 20, formatting: "<w:spacing w:val=\"5\"/>") + GridText("B", 20)), 1440);

        Assert.Equal(new[] { 1424 }, Columns(pdf, "B"));
    }

    // The page is written slightly larger than it is, by a whole step at its end. An underline goes with its text.
    [Fact]
    public void UnderlinesKeepTheirDistanceDownThePage() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(string.Concat("ABCDEFGHIJ".Select(letter =>
            GridParagraph(GridText(letter.ToString(), 20, formatting: "<w:u w:val=\"single\"/>"), "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"1440\" w:lineRule=\"exact\"/>"))), 1440);

        var page = pdf.GetPage(1);
        double[] lines = page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()!.Value.Top).OrderByDescending(top => top).ToArray();
        double[] distances = page.Letters.OrderByDescending(letter => letter.StartBaseLine.Y).Select((letter, index) => letter.StartBaseLine.Y - lines[index]).ToArray();
        Assert.Equal(10, distances.Length);
        Assert.InRange(distances.Max() - distances.Min(), 0D, 0.03D);
    }

    // Word paints a run in blocks of 256 characters, each of which starts on a whole step. The letters before it lag a little behind, which leaves
    // 21.67 steps between the last of them and the block. The gap is what the reader of the file does not round.
    [Fact]
    public void EveryBlockOfALongRunStartsOnAWholeStep() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText(new string('i', 256) + "A" + new string('i', 40), 17, "Times New Roman")), 1440);

        var letters = pdf.GetPage(1).Letters;
        int block = letters.ToList().FindIndex(letter => letter.Value == "A");
        Assert.InRange((letters[block].StartBaseLine.X - letters[block - 1].StartBaseLine.X) / 0.12D, 21.5D, 21.8D);
    }

    // The layouts of Word 2010 and before paint a run in one piece, so its 257th letter follows the one before it like any other.
    [Fact]
    public void OlderLayoutsPaintALongRunInOnePiece() {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText(new string('i', 256) + "A" + new string('i', 40), 17, "Times New Roman")), 1440, mode: WordCompatibilityMode.Word2010);

        var letters = pdf.GetPage(1).Letters;
        int block = letters.ToList().FindIndex(letter => letter.Value == "A");
        Assert.Equal(letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, letters[block].StartBaseLine.X - letters[block - 1].StartBaseLine.X, 2);
    }

    // The margins, indents and spacing here all lie halfway between two steps. Word goes up from 102, 426 and 990 twips and down from 414, 714 and 1134.
    [Theory]
    [InlineData(1440, 102, 643, 43)]
    [InlineData(1440, 414, 772, 172)]
    [InlineData(1440, 426, 778, 178)]
    [InlineData(1440, 714, 897, 297)]
    [InlineData(1134, 714, 769, 297)]
    [InlineData(990, 990, 826, 413)]
    public void LengthsHalfwayBetweenTwoStepsRoundAsInWord(int margin, int length, int column, int rows) {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("A", 20), ExactSpacing(0)) + GridParagraph(GridText("B", 20), ExactSpacing(length) + $"<w:ind w:left=\"{length}\"/>"), margin);

        Assert.Equal(new[] { column }, Columns(pdf, "B"));
        int[] lines = Rows(pdf, 2);
        Assert.Equal(100 + rows, lines[1] - lines[0]);

        static string ExactSpacing(int before) => $"<w:spacing w:before=\"{before}\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/>";
    }

    // 7.5, 13.5 and 19.5 points are 62.5, 112.5 and 162.5 steps, and Word paints the larger size.
    [Theory]
    [InlineData(15, 7.56D)]
    [InlineData(27, 13.56D)]
    [InlineData(39, 19.56D)]
    public void FontSizesHalfwayBetweenTwoStepsRoundUp(int halfPoints, double size) {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("E", halfPoints)), 1440);

        Assert.Equal(size, Assert.Single(pdf.GetPage(1).Letters).FontSize, 3);
    }

    // The blocks are those of the run, wherever its words, its lines and the changes of direction in it fall, and whatever run follows.
    [Theory]
    [InlineData("", 256, "A", "")]
    [InlineData("a ", 254, "AB", "")]
    [InlineData("a ", 254, "A", "E")]
    [InlineData(".", 255, "A", "", "<w:bidi/>")]
    public void EveryBlockStartsOnAWholeStepWhereverItLiesInItsRun(string before, int count, string blocks, string next, string direction = "") {
        string text = before + new string('i', count) + string.Join(new string('i', 255), blocks.Select(block => block.ToString())) + new string('i', 20);
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText(text, 5, "Times New Roman") + (next.Length > 0 ? GridText(next, 5) : ""), SingleSpacing + direction), 1440);

        var page = pdf.GetPage(1);
        var grid = new PdfTextPlacement(0.12D, WholeAdvances: true, 0.024D, page.Width);
        Assert.All(blocks, block => {
            double x = Assert.Single(page.Letters, letter => letter.Value == block.ToString()).StartBaseLine.X;
            Assert.Equal(grid.GetX(Step(x, page.Width), page.Width), x, 2);
        });
    }

    // The shadow of a glyph starts from the step that the glyph stands on.
    [Fact]
    public void AShadowStandsAtTheSameDistanceFromEveryGlyph() {
        string shadow = $"<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"0\" w14:dist=\"{Emus(6D)}\" w14:dir=\"0\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            "w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"FF0000\"/></w14:shadow>";
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText(new string('I', 40), 27, formatting: shadow)), 1440);
        var page = pdf.GetPage(1);
        double[] letters = page.Letters.Select(letter => letter.StartBaseLine.X).ToArray();
        double[] shadows = page.Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()!.Value.Left).ToArray();

        Assert.Equal(letters.Length, shadows.Length);
        double[] distances = shadows.Zip(letters, (cast, letter) => cast - letter).ToArray();
        Assert.InRange(distances.Max() - distances.Min(), 0D, 0.05D);
    }

    // The margin of 56.7 points lies halfway between columns 472 and 473. What follows a picture or a leader counts from the lower one as well.
    [Theory]
    [InlineData("picture", 1305)]
    [InlineData("leader", 1305)]
    public void TextCountsFromTheRoundedMarginBehindOtherContent(string content, int column) {
        string before = content == "picture" ? "<w:r>" + InlinePicture(0D) + "</w:r>" : GridRun("<w:tab/>", 20);
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(before + GridText("E", 20), "<w:tabs><w:tab w:val=\"left\" w:leader=\"dot\" w:pos=\"2000\"/></w:tabs>" + SingleSpacing), 1134);

        Assert.Equal(new[] { column }, Columns(pdf, "E"));
    }

    // A link is a text object of its own in a tagged file. The text after it still goes on where the link ends.
    [Fact]
    public void TextAfterALinkStandsInTheSamePlaceInATaggedFile() {
        Assert.Equal(Places(false), Places(true));

        static int[] Places(bool tagged) {
            using PdfPigDocument pdf = RenderOnDeviceGrid("<w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/></w:p>" + string.Concat(Enumerable.Range(1, 8).Select(count =>
                GridParagraph("<w:hyperlink w:anchor=\"target\">" + GridText(new string('A', count), 20) + "</w:hyperlink>" + GridText("E", 20), SingleSpacing))), 1440, tagged: tagged);
            var page = pdf.GetPage(1);
            return page.Letters.Where(letter => letter.Value == "E").Select(letter => Step(letter.StartBaseLine.X, page.Width)).ToArray();
        }
    }

    // Margins of 56.7 and 72.6 points are 236.25 and 302.5 of the 1/300 inch steps of Word for Mac.
    [Theory]
    [InlineData(1134, 236D)]
    [InlineData(1452, 302D)]
    public void WordForMacStartsALineOnAWholeStep(int left, double column) {
        using PdfPigDocument pdf = RenderOnDeviceGrid(GridParagraph(GridText("E", 20)), left, WordPdfWordEdition.WordForMac);

        Assert.Equal(column * 0.24D, Assert.Single(pdf.GetPage(1).Letters).StartBaseLine.X, 2);
    }

    // An upright border is centred on the 1/300 inch step of its edge, 300 for one inch. The larger half of an odd number of steps lies before it.
    [Theory]
    [InlineData(1, 299D, 1D)]
    [InlineData(4, 299D, 2D)]
    [InlineData(6, 298D, 3D)]
    public void WordForMacCentresUprightBordersOnTheirEdge(int size, double first, double steps) {
        string border = $"w:val=\"single\" w:sz=\"{size}\" w:color=\"FF0000\"/>";
        using PdfPigDocument pdf = RenderOnDeviceGrid("<w:tbl><w:tblPr><w:tblW w:w=\"2000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid>" +
            $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/><w:tcBorders><w:left {border}</w:tcBorders></w:tcPr><w:p/></w:tc></w:tr></w:tbl>" +
            GridParagraph(GridText("E", 20)), 440, WordPdfWordEdition.WordForMac);

        var line = Assert.Single(pdf.GetPage(1).Paths.Where(path => path.IsFilled).SelectMany(path => path)).GetBoundingRectangle()!.Value;
        Assert.Equal(first * 0.24D, line.Left, 2);
        Assert.Equal(steps * 0.24D, line.Width, 2);
    }

    // Both edges lie exactly between two steps of 4.8 twentieths of a point, 127.5 and 377.5 steps. Half the border moves the table right.
    [Fact]
    public void WordForMacRoundsBordersBetweenTwoStepsAwayFromTheMargin() {
        const string border = "w:val=\"single\" w:sz=\"4\" w:color=\"FF0000\"/>";
        using PdfPigDocument pdf = RenderOnDeviceGrid("<w:tbl><w:tblPr><w:tblW w:w=\"1200\" w:type=\"dxa\"/><w:tblInd w:w=\"-833\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/>" +
            "<w:tblCellMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w=\"1200\"/></w:tblGrid>" +
            $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"1200\" w:type=\"dxa\"/><w:tcBorders><w:left {border}<w:right {border}</w:tcBorders></w:tcPr><w:p/></w:tc></w:tr></w:tbl>" +
            GridParagraph(GridText("E", 20)), 1440, WordPdfWordEdition.WordForMac);

        double[] lines = pdf.GetPage(1).Paths.Where(path => path.IsFilled).SelectMany(path => path)
            .Select(path => path.GetBoundingRectangle()!.Value.Left).OrderBy(left => left).ToArray();
        Assert.Equal(new[] { 126D, 377D }, lines.Select(left => Math.Round(left / 0.24D)));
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
        // The text follows the painted text before it, which can leave it a step beside the layout's position.
        Assert.InRange(Math.Abs(letters[0].StartBaseLine.X - box.Left), 0D, 0.13D);
        Assert.Equal(letters[letters.Length - 1].EndBaseLine.X, box.Right, 0);
    }

    // Rounding moves the text by up to one step and not the clip of its cell, so letters that just fit their row are not cut off.
    [Fact]
    public void TextThatFitsItsRowIsNotReportedAsClipped() {
        const string Cell = "<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:ascii=\"Flat\" w:hAnsi=\"Flat\"/><w:sz w:val=\"{0}\"/></w:rPr><w:t>aaaa</w:t></w:r></w:p></w:tc>";
        string rows = string.Concat(Enumerable.Range(16, 24).Select(size => "<w:tr>" + string.Format(Cell, size) + "</w:tr>"));
        using var document = Load("<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" + rows + "</w:tbl><w:p/>");
        // Letters of this font stand on the bottom edge of their line.
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Flat", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(2048, 1854, 0, 1854, 0, new Dictionary<int, ushort> { ['a'] = 1139 })));
        OfficeConversionReport? report = null;
        document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, WordEdition = WordPdfWordEdition.WordForWindows, UseExactPlacement = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value });

        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Code == "table-cell-paint-clipped");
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
