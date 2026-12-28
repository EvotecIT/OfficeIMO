using System.IO.Compression;
using System.Text;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Expected positions follow Microsoft Word 16 PDF exports of documents with the same markup. The packages are written
// as raw markup because the rules depend on what a producer left out of the styles.
public partial class Word {
    private const string TextFlowDefaults = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault>" +
        "<w:pPrDefault><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"auto\"/>{0}</w:pPr></w:pPrDefault></w:docDefaults>";

    [Fact]
    public void SaveAsPdf_DocumentDefaultIndentationAppliesUntilAParagraphReplacesIt() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Inherited</w:t></w:r></w:p><w:p><w:pPr><w:ind w:left=\"0\"/></w:pPr><w:r><w:t>Own</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, "<w:ind w:left=\"360\"/>"));
        Assert.Equal(18D, TextFlowWord(pdf, "Inherited").X - TextFlowWord(pdf, "Own").X, 0);
    }

    [Fact]
    public void SaveAsPdf_ListItemsWithoutDeclaredSpacingStepByOneLine() {
        const string numbering = "<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Plain</w:t></w:r></w:p><w:p><w:r><w:t>Next</w:t></w:r></w:p>" +
            $"<w:p>{numbering}<w:r><w:t>One</w:t></w:r></w:p><w:p>{numbering}<w:r><w:t>Two</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double line = TextFlowWord(pdf, "Plain").Y - TextFlowWord(pdf, "Next").Y;
        Assert.Equal(line, TextFlowWord(pdf, "One").Y - TextFlowWord(pdf, "Two").Y, 1);
    }

    [Theory]
    // A level without an indent keeps its marker at the margin and its text at the next default stop, half an inch away.
    [InlineData("", 0D, 36D)]
    [InlineData("<w:pPr><w:ind w:left=\"720\" w:firstLine=\"360\"/></w:pPr>", 54D, 72D)]
    // Word 95's numbering gives the marker a least width instead of a tab.
    [InlineData("<w:legacy w:legacy=\"1\" w:legacySpace=\"0\" w:legacyIndent=\"274\"/>", 0D, 13.7D)]
    [InlineData("<w:legacy w:legacy=\"0\" w:legacySpace=\"0\" w:legacyIndent=\"274\"/>", 0D, 36D)]
    public void SaveAsPdf_NumberingLevelPlacesItsMarkerAndText(string level, double marker, double text) {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Margin</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), numberingLevel: level);
        var letters = pdf.GetPage(1).Letters;
        double margin = letters[0].StartBaseLine.X;
        Assert.Equal(marker, letters.First(letter => letter.Value == "1").StartBaseLine.X - margin, 1);
        Assert.Equal(text, letters.First(letter => letter.Value == "I").StartBaseLine.X - margin, 1);
    }

    [Theory]
    // A floating table on the page.
    [InlineData("<w:tbl><w:tblPr><w:tblpPr w:horzAnchor=\"margin\" w:vertAnchor=\"text\" w:tblpX=\"5000\" w:tblpY=\"200\"/><w:tblW w:w=\"2000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>", "")]
    // A section of another width before this one.
    [InlineData("<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"16838\" w:h=\"11906\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr></w:pPr><w:r><w:t>Wide</w:t></w:r></w:p>", "")]
    // A field in the note itself.
    [InlineData("", "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> SEQ x </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")]
    public void SaveAsPdf_FootnoteStaysAtTheBottomOfItsPage(string before, string inNote) {
        using PdfPigDocument pdf = RenderTextFlow(
            before + "<w:p><w:r><w:t>Reference</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Later</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty),
            footnotes: "<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> Notetext </w:t></w:r>" + inNote + "</w:p></w:footnote>");
        int PageOf(string text) => pdf.GetPages().Single(page => page.GetWords().Any(word => word.Text.Contains(text))).Number;
        Assert.Equal(PageOf("Reference"), PageOf("Notetext"));
        Assert.InRange(TextFlowWord(pdf, "Notetext").Y, 72D, 90D);
    }

    [Theory]
    [InlineData(14, 10, "w:line=\"1440\" w:lineRule=\"auto\"")]
    [InlineData(15, 9, "w:line=\"1440\" w:lineRule=\"auto\"")]
    [InlineData(14, 10, "w:after=\"1150\"")]
    [InlineData(15, 9, "w:after=\"1150\"")]
    public void SaveAsPdf_SpaceBelowTheLastLineRunsIntoTheFootnotesInWord2010Layout(int compatibilityMode, int linesOnFirstPage, string spacing) {
        // The spacing leaves 57 pt below each line's text. The tenth line's text ends 634 pt down the page, above the note,
        // while its spacing would end 690 pt down, below the note's start.
        string wide = $"<w:pPr><w:spacing {spacing}/></w:pPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p>{wide}<w:r><w:t>Line</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>" + string.Concat(Enumerable.Repeat($"<w:p>{wide}<w:r><w:t>Line</w:t></w:r></w:p>", 12)),
            string.Format(TextFlowDefaults, string.Empty),
            footnotes: "<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Notetext</w:t></w:r></w:p></w:footnote>", compatibilityMode: compatibilityMode);
        Assert.Equal(linesOnFirstPage, pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("Line", StringComparison.Ordinal)));
    }

    [Fact]
    public void SaveAsPdf_FootnoteSeparatorStaysOffTheLineGrid() {
        // Lines are 40 pt high on the grid. The separator keeps its own line height, so its rule is less than a grid line above the note.
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/>" +
            "<w:docGrid w:type=\"lines\" w:linePitch=\"800\"/></w:sectPr></w:pPr><w:r><w:t>Line</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty),
            footnotes: "<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> Notetext</w:t></w:r></w:p></w:footnote>");
        double rule = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()!.Value.Bottom).Single();
        Assert.InRange(rule - TextFlowWord(pdf, "Notetext").Y, 20D, 32D);
    }

    [Fact]
    public void SaveAsPdf_NumberingLevelWithEmptyTextShowsNoNumber() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), numberingLevel: "<w:lvlText w:val=\"\"/>");
        Assert.Equal("Item", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Trim());
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:rPr><w:moveTo w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"/></w:rPr>")]
    public void SaveAsPdf_EmptyNumberedParagraphShowsItsNumber(string mark) {
        const string numbering = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";
        string move = mark.Length == 0 ? string.Empty : "<w:moveToRangeStart w:id=\"2\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\" w:name=\"m\"/>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{numbering}{mark}</w:pPr>{move}</w:p><w:p><w:pPr>{numbering}</w:pPr><w:r><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double Baseline(string text) => pdf.GetPage(1).Letters.First(letter => letter.Value == text).StartBaseLine.Y;
        Assert.Equal(11.5D, Baseline("1") - Baseline("2"), 1);
    }

    [Fact]
    public void SaveAsPdf_NumberTabPassesAParagraphStopWhenTheNumberFillsItsIndent() {
        // The number is wider than the 10 pt it hangs, so its tab goes on to the paragraph's own stop at 54 pt.
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Margin</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:tabs><w:tab w:val=\"left\" w:pos=\"1080\"/></w:tabs><w:rPr><w:sz w:val=\"28\"/></w:rPr></w:pPr>" +
            "<w:del w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:rPr><w:sz w:val=\"28\"/></w:rPr><w:delText>Item</w:delText></w:r></w:del></w:p>",
            string.Format(TextFlowDefaults, string.Empty), numberingLevel: "<w:lvlText w:val=\"%1.11\"/><w:pPr><w:ind w:left=\"400\" w:hanging=\"200\"/></w:pPr>");
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(54D, letters.First(letter => letter.Value == "I").StartBaseLine.X - letters[0].StartBaseLine.X, 1);
    }

    [Fact]
    public void SaveAsPdf_NumberTakesTheFormattingOfTheParagraphMark() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:rPr><w:sz w:val=\"28\"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:sz w:val=\"16\"/></w:rPr><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        var number = pdf.GetPage(1).Letters.First(letter => letter.Value == "1");
        Assert.Equal(14D, number.PointSize, 1);
        Assert.DoesNotContain("Bold", number.FontName, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SaveAsPdf_NestedListItemStartsAndWrapsAtItsOwnIndents() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"2\"/><w:numId w:val=\"1\"/></w:numPr><w:ind w:right=\"5000\"/></w:pPr><w:r><w:t>" + string.Join(" ", Enumerable.Repeat("words", 40)) + "</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty),
            "<w:pPr/></w:lvl><w:lvl w:ilvl=\"2\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%3.\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"360\"/></w:pPr>");
        Assert.Equal(72D + 54D, pdf.GetPage(1).Letters.First(letter => letter.Value == "1").StartBaseLine.X, 1);
        Assert.InRange(pdf.GetPage(1).Letters.Max(letter => letter.BoundingBox.Right), 230D, 595.3D - 72D - 250D);
    }

    [Fact]
    public void SaveAsPdf_EmptyParagraphsKeptWithNextMoveToItsPage() {
        // The page holds 60 lines. After 56 of them the kept paragraphs fit, but not with the line that follows them.
        const string kept = "<w:pPr><w:keepNext/><w:spacing w:after=\"120\"/></w:pPr>";
        string document = string.Concat(Enumerable.Repeat("<w:p><w:r><w:t>Line</w:t></w:r></w:p>", 56)) +
            $"<w:p>{kept}</w:p><w:p>{kept}</w:p><w:p>{kept}<w:r><w:t>Title</w:t></w:r></w:p><w:p><w:r><w:t>Body</w:t></w:r></w:p>" +
            string.Concat(Enumerable.Repeat("<w:p><w:r><w:t>Line</w:t></w:r></w:p>", 8));
        using PdfPigDocument pdf = RenderTextFlow(document, string.Format(TextFlowDefaults, string.Empty));
        using PdfPigDocument plain = RenderTextFlow($"<w:p>{kept}</w:p><w:p>{kept}</w:p><w:p>{kept}<w:r><w:t>Title</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        double titleTop = plain.GetPage(1).GetWords().Single().BoundingBox.Bottom;
        Assert.Equal(titleTop, pdf.GetPage(2).GetWords().Single(word => word.Text == "Title").BoundingBox.Bottom, 1);
    }

    [Fact]
    public void SaveAsPdf_EmptyParagraphsShareTheBottomRuleOfTheTextAfterThem() {
        const string rule = "<w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"12\" w:space=\"10\" w:color=\"auto\"/></w:pBdr></w:pPr>";
        using PdfPigDocument ruled = RenderTextFlow($"<w:p>{rule}</w:p><w:p>{rule}</w:p><w:p>{rule}<w:r><w:t>Title</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        using PdfPigDocument plain = RenderTextFlow("<w:p/><w:p/><w:p><w:r><w:t>Title</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(plain.GetPage(1).GetWords().Single().BoundingBox.Bottom, ruled.GetPage(1).GetWords().Single().BoundingBox.Bottom, 1);
    }

    [Fact]
    public void SaveAsPdf_DocumentDefaultAlignmentAppliesUntilAParagraphReplacesIt() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Inherited</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val=\"left\"/></w:pPr><w:r><w:t>Own</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, "<w:jc w:val=\"right\"/>"));
        Assert.Equal(595.3D - 72D, pdf.GetPage(1).Letters.Single(letter => letter.Value == "d").EndBaseLine.X, 0);
        Assert.Equal(72D, TextFlowWord(pdf, "Own").X, 0);
    }

    [Fact]
    public void SaveAsPdf_EmptyParagraphTakesTheCharacterStyleOfItsMark() {
        string styles = string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"character\" w:styleId=\"Tall\"><w:name w:val=\"Tall\"/><w:rPr><w:sz w:val=\"60\"/></w:rPr></w:style>";
        using PdfPigDocument styled = RenderTextFlow("<w:p><w:pPr><w:rPr><w:rStyle w:val=\"Tall\"/></w:rPr></w:pPr></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>", styles);
        using PdfPigDocument sized = RenderTextFlow("<w:p><w:pPr><w:rPr><w:sz w:val=\"60\"/></w:rPr></w:pPr></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>", styles);
        Assert.Equal(TextFlowWord(sized, "After").Y, TextFlowWord(styled, "After").Y, 1);
    }

    [Theory]
    [InlineData(15, 680, 2)]
    [InlineData(15, 690, 3)]
    [InlineData(14, 690, 2)]
    public void SaveAsPdf_PageBreakWithoutRoomForItsLineLeavesABlankPageInWord2013Layout(int compatibilityMode, int usedPoints, int expectedPages) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:spacing w:line=\"{usedPoints * 20}\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>" +
            "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), compatibilityMode: compatibilityMode);
        Assert.Equal(expectedPages, pdf.NumberOfPages);
        Assert.Contains("Second", pdf.GetPage(expectedPages).Text);
    }

    [Fact]
    public void SaveAsPdf_RightTabReachesItsStopPastTheRightIndent() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9000\"/></w:tabs><w:ind w:right=\"1440\"/></w:pPr><w:r><w:t>Entry</w:t></w:r><w:r><w:tab/><w:t>17</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + 450D, pdf.GetPage(1).Letters.Single(letter => letter.Value == "7").EndBaseLine.X, 0);
    }

    [Fact]
    public void SaveAsPdf_MovedParagraphKeepsItsNumberWithoutCountingInItsList() {
        const string item = "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>{0}</w:pPr><w:r><w:t>{1}</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(
            string.Format(item, "<w:rPr><w:moveFrom w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"/></w:rPr>", "Moved") + string.Format(item, string.Empty, "Next"),
            string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(2, pdf.GetPage(1).Letters.Count(letter => letter.Value == "1"));
    }

    [Fact]
    public void SaveAsPdf_BookmarkAfterAPageBreakTakesNoLineOnTheNextPage() {
        double Top(string bookmark) {
            using PdfPigDocument pdf = RenderTextFlow(
                $"<w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:br w:type=\"page\"/></w:r>{bookmark}</w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>",
                string.Format(TextFlowDefaults, string.Empty), compatibilityMode: 15);
            return TextFlowWord(pdf, "Second").Y;
        }
        Assert.Equal(Top(string.Empty), Top("<w:bookmarkStart w:id=\"1\" w:name=\"Target\"/><w:bookmarkEnd w:id=\"1\"/>"), 1);
    }

    [Fact]
    public void SaveAsPdf_AutomaticSpacingSeparatesAListFromTheTextAroundIt() {
        const string item = "<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:spacing w:beforeAutospacing=\"1\" w:afterAutospacing=\"1\"/></w:pPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t>Plain</w:t></w:r></w:p><w:p>{item}<w:r><w:t>One</w:t></w:r></w:p><w:p>{item}<w:r><w:t>Two</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double line = TextFlowWord(pdf, "One").Y - TextFlowWord(pdf, "Two").Y;
        Assert.Equal(11.5D, line, 1);
        Assert.Equal(line + 14D, TextFlowWord(pdf, "Plain").Y - TextFlowWord(pdf, "One").Y, 0);
    }

    [Fact]
    public void SaveAsPdf_ShadedParagraphsKeepContextualSpacingClosed() {
        const string shaded = "<w:pPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"DDDDDD\"/><w:spacing w:before=\"280\"/><w:contextualSpacing/></w:pPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p>{shaded}<w:r><w:t>One</w:t></w:r></w:p><w:p>{shaded}<w:r><w:t>Two</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(11.5D, TextFlowWord(pdf, "One").Y - TextFlowWord(pdf, "Two").Y, 1);
    }

    [Fact]
    public void SaveAsPdf_BoxedHeadingTakesTheRoomOfItsBorders() {
        double Step(string borders) {
            using PdfPigDocument pdf = RenderTextFlow(
                $"<w:p><w:r><w:t>Above</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"H\"/><w:pBdr>{borders}</w:pBdr></w:pPr><w:r><w:t>Title</w:t></w:r></w:p><w:p><w:r><w:t>Below</w:t></w:r></w:p>",
                string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"heading 1\"/></w:style>");
            return TextFlowWord(pdf, "Above").Y - TextFlowWord(pdf, "Below").Y;
        }
        string box = string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side => $"<w:{side} w:val=\"single\" w:sz=\"8\" w:space=\"3\" w:color=\"auto\"/>"));
        // One line width and the border space above the text and again below it.
        Assert.Equal(8D, Step(box) - Step(string.Empty), 1);
    }

    [Fact]
    public void SaveAsPdf_HiddenParagraphLeavesNoSpacingOrBorder() {
        const string hidden = "<w:p><w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"3\" w:color=\"auto\"/></w:pBdr><w:spacing w:before=\"400\" w:after=\"400\"/><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t>Above</w:t></w:r></w:p>{hidden}<w:p><w:r><w:t>Below</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(11.5D, TextFlowWord(pdf, "Above").Y - TextFlowWord(pdf, "Below").Y, 1);
        Assert.Empty(pdf.GetPage(1).Paths);
    }

    [Fact]
    public void SaveAsPdf_DoubleParagraphBorderTakesThreeTimesItsLineWidth() {
        double Step(string style) {
            using PdfPigDocument pdf = RenderTextFlow(
                $"<w:p><w:pPr><w:pBdr><w:bottom w:val=\"{style}\" w:sz=\"6\" w:space=\"1\" w:color=\"auto\"/></w:pBdr></w:pPr><w:r><w:t>Above</w:t></w:r></w:p><w:p><w:r><w:t>Below</w:t></w:r></w:p>",
                string.Format(TextFlowDefaults, string.Empty));
            return TextFlowWord(pdf, "Above").Y - TextFlowWord(pdf, "Below").Y;
        }
        Assert.Equal(1.5D, Step("double") - Step("single"), 1);
    }

    [Fact]
    public void SaveAsPdf_BreakBesideTheRunsStartsANewLine() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>First</w:t></w:r><w:br/><w:r><w:t>Second</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.True(TextFlowWord(pdf, "First").Y - TextFlowWord(pdf, "Second").Y > 9D);
    }

    [Fact]
    public void SaveAsPdf_StyleNamedNormalIsTheDefaultWhenNoneIsMarked() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Unstyled</w:t></w:r></w:p><w:p><w:pPr><w:ind w:left=\"0\"/></w:pPr><w:r><w:t>Own</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) +
            "<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:name w:val=\"Normal\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:style>");
        Assert.Equal(36D, TextFlowWord(pdf, "Unstyled").X - TextFlowWord(pdf, "Own").X, 0);
    }

    [Fact]
    public void SaveAsPdf_DocumentWithoutDefaultsTakesWordsBlankDocumentSpacing() {
        const string font = "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"20\"/></w:rPr>";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{font}</w:pPr><w:r>{font}<w:t>First</w:t></w:r></w:p><w:p><w:pPr>{font}</w:pPr><w:r>{font}<w:t>Second</w:t></w:r></w:p>", string.Empty);
        // One 10 pt Arial line at 278/240 lines and 8 pt after.
        Assert.Equal(11.5D * 278D / 240D + 8D, TextFlowWord(pdf, "First").Y - TextFlowWord(pdf, "Second").Y, 0);
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:t>.</w:t></w:r>")]
    public void SaveAsPdf_AddressWiderThanTheLineStartsOnTheCurrentLine(string following) {
        string address = "https://example.org/" + string.Concat(Enumerable.Repeat("section-", 16)) + "end";
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t xml:space=\"preserve\">Source </w:t></w:r><w:r><w:t>{address}</w:t></w:r>{following}</w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        var start = pdf.GetPage(1).GetWords().First(word => word.Text.StartsWith("https", StringComparison.Ordinal));
        Assert.Equal(TextFlowWord(pdf, "Source").Y, start.Letters[0].StartBaseLine.Y, 1);
        Assert.EndsWith("-", start.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_EmptyParagraphsDoNotSplitTheirLineAcrossPages() {
        // The text after the empties starts on the grid of whole lines from the top of page 2.
        string empties = string.Concat(Enumerable.Repeat("<w:p><w:pPr><w:rPr><w:sz w:val=\"60\"/></w:rPr></w:pPr></w:p>", 22));
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:r><w:t>Start</w:t></w:r></w:p>" + empties + "<w:p><w:r><w:t>After</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Top</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double lines = (TextFlowWord(pdf, "Top").Y - TextFlowWord(pdf, "After").Y) / (30D * 1.15D);
        Assert.Equal(2, pdf.GetPages().First(page => page.GetWords().Any(word => word.Text == "After")).Number);
        Assert.Equal(Math.Round(lines), lines, 1);
    }

    // The paragraph mark alone sizes the line of an empty paragraph, not the run that anchors a floating shape, shown or hidden.
    [Theory]
    [InlineData("")]
    [InlineData(";visibility:hidden")]
    public void SaveAsPdf_EmptyParagraphLineIsAsTallAsItsMarkBesideAnAnchoredShape(string visibility) {
        double After(int markSize, int runSize) {
            using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:rPr><w:sz w:val=\"{markSize}\"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val=\"{runSize}\"/></w:rPr>" +
                "<w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;margin-left:0;margin-top:0;width:20pt;height:90pt;z-index:1" + visibility + "\"/></w:pict></w:r></w:p>" +
                "<w:p><w:r><w:t>After</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
            return TextFlowWord(pdf, "After").Y;
        }
        double small = After(16, 16);
        Assert.Equal(small, After(16, 40), 1);
        // The mark's line of 8 or 20 points is 1.15 times as tall.
        Assert.InRange(small - After(40, 16), 12D, 17D);
    }

    [Fact]
    public void SaveAsPdf_SingleLevelListNumbersEveryParagraphAtItsFirstLevel() {
        using PdfPigDocument pdf = RenderTextFlow(string.Concat(new[] { 0, 1, 0 }.Select(level =>
                $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>")),
            string.Format(TextFlowDefaults, string.Empty), multiLevelType: "singleLevel");
        Assert.Equal(new[] { "1.", "Item", "2.", "Item", "3.", "Item" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    [Theory]
    [InlineData("(a)", "none", new[] { "(a)", "Item" })]
    [InlineData("%1", "none", new[] { "Item" })]
    // A label that asks for the number of a deeper level is not drawn at all.
    [InlineData("%2.", "none", new[] { "Item" })]
    [InlineData("%1 %2.", "decimal", new[] { "Item" })]
    public void SaveAsPdf_LabelShowsItsTextAndTheNumbersOfItsOwnAndHigherLevels(string label, string numberFormat, string[] expected) {
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty),
            $"<w:lvlText w:val=\"{label}\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>", numberFormat: numberFormat);
        Assert.Equal(expected, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    [Fact]
    public void SaveAsPdf_SectionMarkAfterATableTakesPartOfTheNextHeadingsSpaceBefore() {
        const string Page = "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/>";
        double Heading(int after) {
            using PdfPigDocument pdf = RenderTextFlow(
                "<w:tbl><w:tblPr><w:tblW w:w=\"2000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>" +
                $"<w:p><w:pPr><w:sectPr>{Page}</w:sectPr></w:pPr></w:p>" +
                "<w:p><w:pPr><w:spacing w:before=\"480\"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>",
                string.Format(TextFlowDefaults, string.Empty).Replace("<w:spacing ", $"<w:spacing w:after=\"{after}\" "));
            return TextFlowWord(pdf, "Heading").Y;
        }
        Assert.Equal(10D, Heading(200) - Heading(0), 0);
    }

    [Fact]
    public void SaveAsPdf_DrawsASoftHyphenTypedAsText() {
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:t>Corpo\u00ADMente</w:t></w:r></w:p><w:p><w:r><w:t>Corpo-Mente</w:t></w:r></w:p><w:p><w:r><w:t>Corpo</w:t><w:softHyphen/><w:t>Mente</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        double[] ends = pdf.GetPage(1).Letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).Select(line => line.Max(letter => letter.EndBaseLine.X)).ToArray();
        Assert.Equal(3, ends.Length);
        Assert.Equal(ends[1], ends[0], 1);
        Assert.True(ends[2] < ends[1] - 1D);
    }

    [Fact]
    public void SaveAsPdf_CheckBoxComesFromTheSymbolFont() {
        // Meiryo, which serves East Asian text, has a check box as well and is much taller.
        if (!OfficeIMO.Pdf.PdfEmbeddedFontFamily.TryFromSystem("Segoe UI Symbol", out _) || !OfficeIMO.Pdf.PdfEmbeddedFontFamily.TryFromSystem("Meiryo", out _)) return;
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:t>\u2610 Yes</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Contains("Symbol", pdf.GetPage(1).Letters.First(letter => letter.Value == "\u2610").FontName, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SaveAsPdf_ThaiTextShowsInAFontWithoutThaiLetters() {
        // Windows installs Leelawadee UI for Thai; other systems have other Thai fonts.
        if (!OfficeIMO.Pdf.PdfEmbeddedFontFamily.TryFromSystem("Leelawadee UI", out _)) return;
        const string thai = "\u0E44\u0E17\u0E22";
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:r><w:t>{thai}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(thai, string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Trim());
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains("Leelawadee", letter.FontName, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("\u0E9E\u0EB2\u0EAA\u0EB2\u0EA5\u0EB2\u0EA7\u0EC0\u0E88\u0EBB\u0EC9\u0EB2", "Leelawadee UI")]
    [InlineData("\u1781\u17D2\u1789\u17BB\u17C6\u179F\u17D2\u179A\u17A1\u17B6\u1789\u17CB", "Leelawadee UI")]
    [InlineData("\u1019\u103C\u1014\u103A\u1019\u102C\u1014\u102D\u102F\u1004\u103A\u1004\u1036", "Myanmar Text")]
    public void SaveAsPdf_LaoKhmerAndBurmeseTextUsesTheWindowsFontOfTheScript(string text, string family) {
        if (!OfficeIMO.Pdf.PdfEmbeddedFontFamily.TryFromSystem(family, out _)) return;
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.NotEmpty(pdf.GetPage(1).Letters);
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains(family.Split(' ')[0], letter.FontName, StringComparison.Ordinal));
    }

    // A number that starts left of the margin hangs out into it, also when its text starts right of the margin.
    [Fact]
    public void SaveAsPdf_ListMarkerLeftOfTheMarginHangsIntoIt() {
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), "<w:pPr><w:ind w:left=\"360\" w:hanging=\"720\"/></w:pPr>");
        Assert.Equal(54D, TextFlowWord(pdf, "1.").X, 0);
        Assert.Equal(90D, TextFlowWord(pdf, "Item").X, 0);
    }

    // A numbering level that names a style doesn't number its paragraphs when the style has no numbering of its own.
    [Theory]
    [InlineData("", new[] { "Item" })]
    [InlineData("<w:numPr><w:numId w:val=\"1\"/></w:numPr>", new[] { "1.", "Item" })]
    public void SaveAsPdf_StyleIsNumberedOnlyByItsOwnNumbering(string numbering, string[] expected) {
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:pPr><w:pStyle w:val=\"Linked\"/></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Linked\"><w:name w:val=\"Linked\"/><w:pPr>{numbering}</w:pPr></w:style>",
            "<w:pStyle w:val=\"Linked\"/><w:lvlText w:val=\"%1.\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>");
        Assert.Equal(expected, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // Lowered text makes its line taller beside a number and the gap after it, as it does without them.
    [Theory]
    [InlineData("")]
    [InlineData("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>")]
    public void SaveAsPdf_LoweredTextInACellMakesItsLineTaller(string numbering) {
        double Next(int position) {
            using PdfPigDocument pdf = RenderTextFlow("<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr>" +
                $"<w:p><w:pPr>{numbering}</w:pPr><w:r><w:rPr><w:position w:val=\"{position}\"/></w:rPr><w:t xml:space=\"preserve\">Low </w:t></w:r><w:r><w:t>Text</w:t></w:r></w:p><w:p><w:r><w:t>Next</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
                string.Format(TextFlowDefaults, string.Empty));
            return TextFlowWord(pdf, "Next").Y;
        }
        Assert.Equal(12D, Next(0) - Next(-24), 0.15D);
    }

    private static (double X, double Y) TextFlowWord(PdfPigDocument pdf, string text) {
        var letter = pdf.GetPages().SelectMany(page => page.GetWords()).First(word => word.Text == text).Letters[0];
        return (letter.StartBaseLine.X, letter.StartBaseLine.Y);
    }

    // Placing the note of the first line does not end the page there, so the heading has no reason to move.
    [Fact]
    public void SaveAsPdf_HeadingWithANoteStaysOnThePageThatHoldsBoth() {
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:t>Before</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>H1</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r>" +
            "<w:r><w:br/><w:t>H2</w:t><w:br/><w:t>H3</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>",
            footnotes: "<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> Notetext</w:t></w:r></w:p></w:footnote>");
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "H3");
    }

    // A new page keeps the whole space before its first paragraph where the document adds up paragraph spacing.
    [Theory]
    [InlineData("", 2D)]
    [InlineData("<w:doNotUseHTMLParagraphAutoSpacing/>", 12D)]
    public void SaveAsPdf_FirstParagraphOfASectionKeepsItsSpace(string compatibility, double space) {
        const string page = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        double Baseline(int before) {
            using PdfPigDocument pdf = RenderTextFlow("<w:p><w:pPr><w:spacing w:after=\"200\"/><w:sectPr>" + page + "</w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>" +
                "<w:p><w:pPr><w:spacing w:before=\"" + before + "\"/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty), compatibility: compatibility);
            return pdf.GetPage(2).Letters[0].StartBaseLine.Y;
        }
        Assert.Equal(space, Baseline(0) - Baseline(240), 1);
    }

    // Word starts the borders and the shading at the indent, wherever the alignment of the number puts it. The items have
    // numbers of different widths, and still share one box.
    [Theory]
    [InlineData("left")]
    [InlineData("center")]
    [InlineData("right")]
    public void SaveAsPdf_AlignmentOfAListNumberLeavesTheBordersOfItsItemsAtTheIndent(string alignment) {
        string Item(string text) => "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/><w:left w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/></w:pBdr></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(Item("One") + Item("Two") + "<w:p/>", string.Format(TextFlowDefaults, string.Empty),
            "<w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"" + alignment + "\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"360\"/></w:pPr>", numberFormat: "lowerRoman");
        var rules = pdf.GetPage(1).Paths.Where(path => path.IsStroked || path.IsFilled).Select(path => path.GetBoundingRectangle()!.Value).ToList();
        Assert.Single(rules, rule => rule.Width > 100D);
        // The number hangs 54 points right of the margin, at 126, and the border stands just left of that.
        Assert.All(rules, rule => Assert.InRange(rule.Left, 123D, 125D));
    }

    // Without default run formatting in the document, Word takes that of its blank document, which kerns text.
    [Theory]
    [InlineData("", true)]
    [InlineData("<w:docDefaults><w:pPrDefault/></w:docDefaults>", true)]
    [InlineData("<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>", false)]
    public void SaveAsPdf_TextIsKernedWhereTheDocumentHasNoRunDefaults(string defaults, bool kerned) {
        double Distance(string properties) {
            using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\"/>" + properties + "<w:sz w:val=\"40\"/></w:rPr><w:t>To</w:t></w:r></w:p>", defaults);
            var letters = pdf.GetPage(1).Letters;
            return letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
        }
        double plain = Distance("<w:kern w:val=\"0\"/>");
        Assert.True(plain - Distance("<w:kern w:val=\"2\"/>") > 0.5D, "The font has no kerning pair to test with.");
        Assert.Equal(kerned, plain - Distance(string.Empty) > 0.5D);
    }

    // A list definition can hold no levels of its own and only name a numbering style. Its levels are those of the definition
    // that belongs to the style.
    [Fact]
    public void SaveAsPdf_ListThatNamesANumberingStyleLooksLikeThatStyle() {
        string Item(int list, string text) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(Item(1, "Direct") + Item(2, "Linked"),
            "<w:style w:type=\"numbering\" w:styleId=\"ListLook\"><w:name w:val=\"ListLook\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>",
            "<w:lvlText w:val=\"Note\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"720\"/></w:pPr>", numberingStyle: "ListLook");
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.Equal(new[] { "Note", "Direct", "Note", "Linked" }, words.Select(word => word.Text));
        Assert.Equal(words[0].Letters[0].StartBaseLine.X, words[2].Letters[0].StartBaseLine.X, 1);
        Assert.Equal(words[1].Letters[0].StartBaseLine.X, words[3].Letters[0].StartBaseLine.X, 1);
    }

    // Up to Word 2010's layout the grid of a table without an indent starts at the margin, however thick its border is, and
    // the text of a floating table starts at its position. The text stays inside the border.
    [Theory]
    [InlineData(4, 0, 72D, 72.25D)]
    [InlineData(36, 0, 72D, 74.25D)]
    [InlineData(36, 108, 72D, 77.4D)]
    [InlineData(12, 0, 71.25D, 72D, true)]
    [InlineData(36, 30, 69.75D, 72D, true)]
    public void SaveAsPdf_ThickTableBorderBeforeWord2013MovesTheTextInsteadOfTheGrid(int size, int margin, double border, double text, bool floating = false) {
        string sides = string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side => $"<w:{side} w:val=\"single\" w:sz=\"{size}\" w:space=\"0\" w:color=\"000000\"/>"));
        using PdfPigDocument pdf = RenderTextFlow("<w:tbl><w:tblPr>" + (floating ? "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"/>" : null) +
            $"<w:tblW w:w=\"6000\" w:type=\"dxa\"/><w:tblBorders>{sides}</w:tblBorders><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"{margin}\" w:type=\"dxa\"/><w:right w:w=\"{margin}\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
            string.Format(TextFlowDefaults, string.Empty), compatibilityMode: 14);
        var left = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()!.Value).Where(box => box.Height > 10D && box.Width < 6D).OrderBy(box => box.Left).First();
        Assert.Equal(border, (left.Left + left.Right) / 2D, 0.3D);
        Assert.Equal(text, pdf.GetPage(1).Letters[0].StartBaseLine.X, 0.3D);
    }

    // The number of a dark cell paragraph is white like its text. A color of its own stays.
    [Theory]
    [InlineData("", 1D)]
    [InlineData("<w:rPr><w:color w:val=\"FF0000\"/></w:rPr>", 0D)]
    public void SaveAsPdf_NumberOfADarkCellParagraphIsWhite(string numberFormatting, double green) {
        using PdfPigDocument pdf = RenderTextFlow(GeometryTable("", new[] { 4000 }, "<w:tr>" + GeometryCell(4000, "",
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"000000\"/></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>") + "</w:tr>"),
            string.Format(TextFlowDefaults, string.Empty), numberingLevel: "<w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>" + numberFormatting);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal((1D, 1D, 1D), letters.First(letter => letter.Value == "I").Color.ToRGBValues());
        Assert.Equal((1D, green, green), letters.First(letter => letter.Value == "1").Color.ToRGBValues());
    }

    private static PdfPigDocument RenderTextFlow(string body, string styles,
        string numberingLevel = "<w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>", string? footnotes = null, int compatibilityMode = 15,
        WordPdfMarkupView? markup = null, string multiLevelType = "multilevel", string numberFormat = "decimal", string? settings = null,
        OfficeIMO.Pdf.PdfTableStyle? tableStyle = null, string? compatibility = null, string? numberingStyle = null) {
        const string ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const string relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            void Add(string name, string xml) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + xml);
            }
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{types}styles+xml\"/><Override PartName=\"/word/footnotes.xml\" ContentType=\"{types}footnotes+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"{types}numbering+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"{types}settings+xml\"/>" + "</Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Add("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}styles\" Target=\"styles.xml\"/><Relationship Id=\"rId2\" Type=\"{relations}numbering\" Target=\"numbering.xml\"/><Relationship Id=\"rId4\" Type=\"{relations}settings\" Target=\"settings.xml\"/><Relationship Id=\"rId5\" Type=\"{relations}footnotes\" Target=\"footnotes.xml\"/>" + "</Relationships>");
            Add("word/styles.xml", $"<w:styles {ns}>{styles}</w:styles>");
            Add("word/footnotes.xml", $"<w:footnotes {ns}><w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>{footnotes}</w:footnotes>");
            Add("word/settings.xml", $"<w:settings {ns}>{settings}<w:compat>{compatibility}<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{compatibilityMode}\"/></w:compat></w:settings>");
            Add("word/numbering.xml", $"<w:numbering {ns}><w:abstractNum w:abstractNumId=\"0\"><w:multiLevelType w:val=\"{multiLevelType}\"/>{(numberingStyle == null ? null : $"<w:styleLink w:val=\"{numberingStyle}\"/>")}<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"{numberFormat}\"/>{(numberingLevel.Contains("<w:lvlText") ? string.Empty : "<w:lvlText w:val=\"%1.\"/>")}{numberingLevel}</w:lvl></w:abstractNum>" +
                (numberingStyle == null ? null : $"<w:abstractNum w:abstractNumId=\"1\"><w:multiLevelType w:val=\"multilevel\"/><w:numStyleLink w:val=\"{numberingStyle}\"/></w:abstractNum>") +
                "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>" + (numberingStyle == null ? null : "<w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>") + "</w:numbering>");
            Add("word/document.xml", $"<w:document {ns}><w:body>{body}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        stream.Position = 0;
        using WordDocument document = WordDocument.Load(stream);
        var options = new WordPdfExportOptions { IncludePageNumbers = false };
        if (markup.HasValue) options.Markup = markup.Value;
        if (tableStyle != null) options.PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions { DefaultTableStyle = tableStyle };
        return PdfPigDocument.Open(document.ToPdf(options)
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
    }
}
