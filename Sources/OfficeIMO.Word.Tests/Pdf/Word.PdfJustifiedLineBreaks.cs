using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Expected line ends follow Microsoft Word 16 PDF exports. Every character is 6 pt wide and a space can shrink by 1.5 pt.
public partial class Word {
    private const string MonospacedDefaults = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault>" +
        "<w:pPrDefault><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>";

    [Theory]
    // The part before the hyphen fits when the spaces give up 2 of their 7.5 pt.
    [InlineData(178, "aaaa bbbb cccc dddd eeee abcd-efghijkl mnop", "abcd-")]
    [InlineData(178, "aaaa bbbb cccc dddd eeee ab|cd|-|efghijkl mnop", "abcd-")]
    // The spaces cannot shrink by the 17 pt that the last space and the word need.
    [InlineData(103, "a b c d e f g h i be jk lm", "i")]
    // The whole word needs 5 pt of the 6 pt the spaces can give, so stretching the line from the last hyphen is the smaller change.
    [InlineData(181, "Qaaaa aaaa bbbb cccc 2023-11-21 dddd", "2023-11-")]
    [InlineData(181, "Qaaaa aaaa bbbb cccc 2023|-|11|-|21 dddd", "2023-11-")]
    [InlineData(183, "Qaaaa aaaa bbbb cccc 2023|-|11|-|21 dddd", "2023-11-21")]
    // A word longer than a line starts on a line of its own, also when its formatting changes.
    [InlineData(178, "aaaa bbbb cccccccccc|ddddddddddddddddddddddddd eeee", "bbbb")]
    public void SaveAsPdf_JustifiedLineEndsAtTheWordOrHyphenItsSpacesCanReach(int width, string text, string lastWord) {
        using PdfPigDocument pdf = RenderTextFlow(JustifiedParagraph(text, 9026 - width * 20), MonospacedDefaults);
        Assert.Equal(lastWord, FirstLineWords(pdf).Last().Text);
    }

    [Fact]
    public void SaveAsPdf_JustifiedLineKeepsTheWidthOfTheSpacesBeforeItsFirstWord() {
        using PdfPigDocument pdf = RenderTextFlow(JustifiedParagraph("  aaaa bbbb cccccccccccccccccccc", 9026 - 178 * 20) + "<w:p><w:r><w:t>Margin</w:t></w:r></w:p>", MonospacedDefaults);
        Assert.Equal(TextFlowWord(pdf, "Margin").X + 12D, TextFlowWord(pdf, "aaaa").X, 0);
    }

    [Theory]
    [InlineData("aaaa 28-(30)cd", "28-")]
    [InlineData("aaaa ab--cdefg", "ab--")]
    [InlineData("aaaa -\u201Dcdefgh", "-")]
    [InlineData("aaaa 2023\u201324cd", "2023\u2013")]
    [InlineData("aaaa ab\u2011cdefg", "aaaa")]
    // Word 2007 layout knows no break after the hyphen character.
    [InlineData("aaaa ab\u2010cdefg", "ab-")]
    [InlineData("aaaa ab\u2010cdefg", "aaaa", 12)]
    // Older layouts that compress punctuation keep hyphens inside words when the document's default East Asian font is one.
    [InlineData("aaaa ab-cdefgh", "aaaa", 14, "compressPunctuation", "<w:rFonts w:eastAsia=\"Arial\"/>", null, "SimSun")]
    [InlineData("aaaa ab\u2013cdefgh", "ab\u2013", 14, "compressPunctuation", null, null, "SimSun")]
    [InlineData("aaaa ab-cdefgh", "ab-", 14, "compressPunctuation", "<w:rFonts w:eastAsia=\"SimSun\"/>", null, "Arial")]
    [InlineData("aaaa ab-cdefgh", "ab-", 14, "doNotCompress", null, null, "SimSun")]
    // The current layout keeps the characters an East Asian language does not start a line with.
    [InlineData("aaaa ab-)cdefg", "aaaa", 15, null, "<w:lang w:eastAsia=\"zh-CN\"/>")]
    [InlineData("aaaa ab-)cdefg", "ab-", 15, null, "<w:lang w:eastAsia=\"zh-CN\"/>", "<w:kinsoku w:val=\"0\"/>")]
    [InlineData("aaaa ab-(cdefg", "ab-", 15, null, "<w:lang w:eastAsia=\"zh-CN\"/>")]
    public void SaveAsPdf_LineEndsAfterTheDashesWordBreaksAt(string text, string lastWord, int mode = 15, string? punctuation = null, string? run = null, string? paragraph = null, string defaultFont = "Courier New") {
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr>{paragraph}<w:ind w:right=\"{9026 - 64 * 20}\"/></w:pPr><w:r><w:rPr>{run}</w:rPr><w:t>{text}</w:t></w:r></w:p>",
            MonospacedDefaults.Replace("<w:rFonts", $"<w:rFonts w:eastAsia=\"{defaultFont}\""), compatibilityMode: mode, settings: punctuation == null ? null : $"<w:characterSpacingControl w:val=\"{punctuation}\"/>");
        // A font with the hyphen character keeps it; others draw the hyphen-minus.
        Assert.Equal(lastWord, FirstLineWords(pdf).Last().Text.Replace('\u2010', '-'));
    }

    // The line is 7 of its 114 points too long: more than a quarter of its three spaces, less than the half that older layouts take
    // from the spaces of every line, whatever its alignment.
    [Theory]
    [InlineData(14, "compressPunctuation", "SimSun", "left", "bbbb")]
    [InlineData(14, "compressPunctuation", "SimSun", "both", "bbbb")]
    [InlineData(14, "doNotCompress", "SimSun", "left", "aaaa")]
    [InlineData(14, "compressPunctuation", "Arial", "left", "aaaa")]
    [InlineData(15, "compressPunctuation", "SimSun", "both", "aaaa")]
    public void SaveAsPdf_OlderLayoutOfAnEastAsianDocumentNarrowsSpacesToFitAWord(int mode, string punctuation, string defaultFont, string alignment, string lastWord) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr><w:ind w:right=\"{9026 - 107 * 20}\"/><w:jc w:val=\"{alignment}\"/></w:pPr><w:r><w:t>aaaa aaaa aaaa bbbb cccc</w:t></w:r></w:p>",
            MonospacedDefaults.Replace("<w:rFonts", $"<w:rFonts w:eastAsia=\"{defaultFont}\""), compatibilityMode: mode, settings: $"<w:characterSpacingControl w:val=\"{punctuation}\"/>");
        Assert.Equal(lastWord, FirstLineWords(pdf).Last().Text);
    }

    [Theory]
    [InlineData("", "ab-")]
    [InlineData("<w:kinsoku/>", "aaaa")]
    public void SaveAsPdf_TableStyleDecidesWhichCharactersCanStartALine(string paragraph, string lastWord) {
        using PdfPigDocument pdf = RenderTextFlow("<w:tbl><w:tblPr><w:tblStyle w:val=\"Free\"/><w:tblW w:w=\"1280\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/>" +
            "<w:tblCellMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w=\"1280\"/></w:tblGrid><w:tr><w:tc>" +
            $"<w:p><w:pPr>{paragraph}</w:pPr><w:r><w:rPr><w:lang w:eastAsia=\"zh-CN\"/></w:rPr><w:t>aaaa ab-)cdefg</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
            MonospacedDefaults + "<w:style w:type=\"table\" w:styleId=\"Free\"><w:name w:val=\"Free\"/><w:pPr><w:kinsoku w:val=\"0\"/></w:pPr></w:style>");
        Assert.Equal(lastWord, FirstLineWords(pdf).Last().Text);
    }

    // The run of the character after a dash decides whether that character may start a line.
    [Theory]
    [InlineData("aaaa ab-|)cdefg", "zh-CN", "en-US", "aaaa ab-")]
    [InlineData("aaaa ab-|)cdefg", "en-US", "zh-CN", "aaaa")]
    [InlineData("aaaa ab-|\u2013cdefg", "en-US", "zh-TW", "aaaa ab-\u2013")]
    [InlineData("aaaa ab|-)cdefg", "en-US", "zh-CN", "aaaa")]
    [InlineData("abcdefg-|)hijklmnop", "zh-CN", "en-US", "abcdefg-")]
    [InlineData("abcdefg-|)hijklmnop", "en-US", "zh-CN", "abcdefg-)h")]
    [InlineData("ab-cdefg-|)hijklmnop", "en-US", "zh-CN", "ab-")]
    public void SaveAsPdf_DashBeforeAnotherRunFollowsTheLanguageOfThatRun(string text, string first, string second, string line) {
        string[] runs = text.Split('|');
        string Run(string part, string language) => $"<w:r><w:rPr><w:lang w:eastAsia=\"{language}\"/></w:rPr><w:t>{part}</w:t></w:r>";
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:ind w:right=\"{9026 - 64 * 20}\"/></w:pPr>{Run(runs[0], first)}{Run(runs[1], second)}</w:p>", MonospacedDefaults);
        Assert.Equal(line, string.Join(" ", FirstLineWords(pdf).Select(word => word.Text)));
    }

    // The word goes on in a wider column, where its second run still keeps the bracket off the start of a line.
    [Theory]
    [InlineData(1500, "aaaa- bbb-)ccc")]
    [InlineData(2000, "aaaa-bbb-)ccc")]
    public void SaveAsPdf_WordOfTwoRunsKeepsTheLineBreakRulesOfEachInTheNextColumn(int wide, string expected) {
        static string Run(string text, string language) => $"<w:r><w:rPr><w:lang w:val=\"en-US\" w:eastAsia=\"{language}\"/></w:rPr><w:t>{text}</w:t></w:r>";
        using PdfPigDocument pdf = RenderTextFlow(NarrowThenWideColumn(Run("zzzzzzzz zzzzzzzz aaaa-", "en-US") + Run("bbb-)ccc", "zh-CN"), wide), MonospacedDefaults, settings: "<w:autoHyphenation/>");
        Assert.Equal("zzzzzzzz zzzzzzzz " + expected, string.Join(" ", pdf.GetPage(1).GetWords()
            .OrderBy(word => Math.Round(word.Letters[0].StartBaseLine.X)).ThenByDescending(word => word.Letters[0].StartBaseLine.Y).Select(word => word.Text)));
    }

    // A comment starts or ends between the two runs of a word that breaks there again in a wider column, or goes on whole in one wide enough.
    [Theory]
    [InlineData(1500, true, "bbbbbbbb")]
    [InlineData(1500, false, "aaaa-")]
    [InlineData(2000, true, "aaaa-bbbbbbbb")]
    [InlineData(2000, false, "aaaa-bbbbbbbb")]
    public void SaveAsPdf_CommentAtTheSecondRunOfAWordHangsFromItsLineInTheNextColumn(int wide, bool starts, string target) {
        static string Run(string text) => BalloonRun(text, "<w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/><w:sz w:val=\"20\"/>");
        string word = Run("zzzzzzzz zzzzzzzz aaaa-") + (starts ? CommentStart : CommentEnd + CommentMark) + Run("bbbbbbbb");
        // A comment that ends right behind a table hangs from its start.
        string body = NarrowThenWideColumn(starts ? word : CommentStart + word, wide) + (!starts ? "" :
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>" + CommentEnd + BalloonParagraph(CommentMark));
        using WordDocument document = LoadReviewMarkupDocument(starts ? body.Replace("<w:p/><w:tbl>", "<w:tbl>") : body,
            "<w:comments " + ReviewMarkupWordNamespaces + ">" + BalloonComment(1, "Check") + "</w:comments>");
        document.Settings.AutoHyphenation = true;
        // Word for Mac draws no balloon for a comment that crosses a table boundary.
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.AllMarkup, WordEdition = WordPdfWordEdition.WordForWindows })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(BalloonBaseline(pdf, target), BalloonBaseline(pdf, "[AS1]:"), 3D);
    }

    // Two runs of a word too wide for its line of ten characters, in East Asian layout. A line can't end after a hyphen character
    // in the layout of Word 2007, nor after a solidus in any, so the second run fills the line. Expected lines come from Word.
    [Theory]
    [InlineData(12, "aa\u2010", "bbbbbbbbbbbbbb", "aa-bbbbbbb")]
    [InlineData(15, "aa\u2010", "bbbbbbbbbbbbbb", "aa-")]
    [InlineData(12, "aaaaaa/", "bbbbbbbb", "aaaaaa/bbb")]
    [InlineData(15, "aaaaaa/", "bbbbbbbb", "aaaaaa/bbb")]
    public void SaveAsPdf_LongWordOfTwoRunsEndsLinesWhereItsLayoutAllows(int mode, string first, string second, string line) {
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:ind w:right=\"{9026 - 64 * 20}\"/></w:pPr><w:r><w:t>{first}</w:t></w:r><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t>{second}</w:t></w:r></w:p>",
            MonospacedDefaults, compatibilityMode: mode, settings: "<w:themeFontLang w:eastAsia=\"zh-CN\"/>");
        Assert.Equal(line, string.Concat(FirstLineWords(pdf).Select(word => word.Text)).Replace('\u2010', '-'));
    }

    // Two lines of ten characters in a first column and wider lines in the second, where the rest of the paragraph wraps again.
    private static string NarrowThenWideColumn(string runs, int wide, string properties = "") =>
        "<w:p><w:pPr>" + properties + "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"3360\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/>" +
        "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"1280\" w:space=\"400\"/><w:col w:w=\"" + wide + "\"/></w:cols></w:sectPr></w:pPr>" + runs + "</w:p><w:p/>";

    // Spaces after a no-break space (~) don't end a line, wherever the runs begin. A line has room for six letters.
    [Theory]
    [InlineData("X AB CDE", "X AB/CDE")]
    [InlineData("X AB~ CDE", "X/AB CD/E")]
    [InlineData("X AB~| CDE", "X/AB CD/E")]
    [InlineData("X AB~ |CDE", "X/AB CD/E")]
    [InlineData("X AB|~ CDE", "X/AB CD/E")]
    [InlineData("X AB~| |CDE", "X/AB CD/E")]
    [InlineData("X A|B~ CDE", "X/AB CD/E")]
    [InlineData("X ABC~  ", "X ABC")]
    public void SaveAsPdf_SpacesAfterANoBreakSpaceKeepAWordOfSeveralRunsTogether(string text, string expected) {
        using PdfPigDocument pdf = RenderTextFlow(JustifiedParagraph(text.Replace('~', '\u00A0'), 9026 - 37 * 20).Replace("both", "left"), MonospacedDefaults);
        Assert.Equal(expected, string.Join("/", pdf.GetPage(1).GetWords().GroupBy(word => Math.Round(word.Letters[0].StartBaseLine.Y)).OrderByDescending(line => line.Key)
            .Select(line => string.Join(" ", line.OrderBy(word => word.BoundingBox.Left).Select(word => word.Text.Trim('\u00A0', ' ')).Where(word => word.Length > 0)))));
    }

    // A mark that needs two UTF-16 units; few systems have a font to draw it with.
    [Fact]
    public void DashKeepsACombiningMarkOutsideTheBasicPlane() {
        Assert.False(OfficeIMO.Pdf.PdfTextLineBreakRules.Default.BreaksBetween('-', "\U0001D165c", 0));
        Assert.True(OfficeIMO.Pdf.PdfTextLineBreakRules.Default.BreaksBetween('-', "\U0001D400c", 0));
    }

    [Theory]
    // Only dashes end a line inside a word too long for it; without one that fits, the line ends anywhere.
    [InlineData("ab.cd/efghijklmn", "ab.cd/efgh")]
    [InlineData("ab-cd/efghijklmn", "ab-")]
    [InlineData("ab|-cd/ef|ghijklmn", "ab-")]
    [InlineData("aa ab.cd/efghijklmn", "aa")]
    [InlineData("aa ab-cd/ef|ghijklmn", "aa ab-")]
    public void SaveAsPdf_WordLongerThanTheLineEndsItAtADash(string text, string firstLine) {
        using PdfPigDocument pdf = RenderTextFlow(JustifiedParagraph(text, 9026 - 64 * 20).Replace("both", "left"), MonospacedDefaults);
        Assert.Equal(firstLine, string.Join(" ", FirstLineWords(pdf).Select(word => word.Text)));
    }

    [Fact]
    public void SaveAsPdf_TextThatSetsItsColumnWidthStaysOnOneLine() {
        string[] texts = { "abcd-efgh ij abcd-ez", "abcd-efgh ij abcd-efgh ij abcz", "abcd-efgh ij abcd-efgh ij abcd-efgh ijz" };
        using PdfPigDocument pdf = RenderTextFlow(string.Concat(texts.Select(text =>
            $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>")), MonospacedDefaults);
        Assert.Equal(texts.Length, pdf.GetPage(1).Letters.Where(letter => letter.Value.Trim().Length > 0).Select(letter => Math.Round(letter.StartBaseLine.Y)).Distinct().Count());
    }

    private static string JustifiedParagraph(string runs, int right) => $"<w:p><w:pPr><w:ind w:right=\"{right}\"/><w:jc w:val=\"both\"/></w:pPr>" +
        string.Concat(runs.Split('|').Select(run => $"<w:r><w:t xml:space=\"preserve\">{run}</w:t></w:r>")) + "</w:p>";

    private static List<UglyToad.PdfPig.Content.Word> FirstLineWords(PdfPigDocument pdf) {
        var words = pdf.GetPage(1).GetWords().ToList();
        double top = words.Max(word => word.Letters[0].StartBaseLine.Y);
        return words.Where(word => word.Letters[0].StartBaseLine.Y > top - 1D).OrderBy(word => word.Letters[0].StartBaseLine.X).ToList();
    }
}
