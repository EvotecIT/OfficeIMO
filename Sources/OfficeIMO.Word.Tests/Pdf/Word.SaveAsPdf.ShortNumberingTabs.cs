using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PdfShortNumberingTabTests {
    [Theory]
    [InlineData(WordCompatibilityMode.Word2003, false, false, false, true, 18)]
    [InlineData(WordCompatibilityMode.Word2003, true, false, false, true, 18)]
    [InlineData(WordCompatibilityMode.Word2013, true, false, false, true, 18)]
    [InlineData(WordCompatibilityMode.Word2003, false, false, true, true, 18)]
    [InlineData(WordCompatibilityMode.Word2003, true, false, true, true, 18)]
    [InlineData(WordCompatibilityMode.Word2013, true, false, true, true, 18)]
    [InlineData(WordCompatibilityMode.Word2003, false, true, false, true, 18)]
    [InlineData(WordCompatibilityMode.Word2003, true, true, false, true, 18)]
    [InlineData(WordCompatibilityMode.Word2013, true, true, false, true, 18)]
    [InlineData(WordCompatibilityMode.Word2003, true, false, false, false, 18)]
    [InlineData(WordCompatibilityMode.Word2003, false, false, false, false, 54)]
    [InlineData(WordCompatibilityMode.Word2013, true, false, false, false, 54)]
    public void ShortNumberingTabsKeepFirstLineIndependentOfContinuationIndent(
        WordCompatibilityMode mode, bool ignoreIndent, bool table, bool inline, bool authored, double firstLineAdvance) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode;
        document.CompatibilitySettings.DoNotUseIndentAsNumberingTabStop = ignoreIndent;
        WordList list = document.AddCustomList();
        ConfigureShortNumbering(document, list, authored);
        WordParagraph paragraph = table ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : list.AddItem("BODY\nNEXT");
        paragraph.Text = "BODY\nNEXT";
        paragraph.FontFamily = "Courier New"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (inline) paragraph.CharacterScale = 95;
        if (table) paragraph.Edit(p => p.ParagraphProperties = new ParagraphProperties(new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId })));
        using var pdf = OpenPdf(document);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("1.BODYNEXT", string.Concat(letters.Select(letter => letter.Value)));
        Assert.InRange(Math.Abs(letters[2].StartBaseLine.X - letters[0].StartBaseLine.X - firstLineAdvance), 0D, 0.03D);
        Assert.InRange(Math.Abs(letters[6].StartBaseLine.X - letters[0].StartBaseLine.X - 54D), 0D, 0.03D);
    }

    [Theory]
    [InlineData(false, WordCompatibilityMode.Word2003, true, 18)]
    [InlineData(true, WordCompatibilityMode.Word2003, true, 18)]
    [InlineData(false, WordCompatibilityMode.Word2003, false, 18)]
    [InlineData(true, WordCompatibilityMode.Word2003, false, 18)]
    [InlineData(false, WordCompatibilityMode.Word2013, true, 18)]
    [InlineData(true, WordCompatibilityMode.Word2013, true, 18)]
    [InlineData(false, WordCompatibilityMode.Word2013, false, 54)]
    [InlineData(true, WordCompatibilityMode.Word2013, false, 54)]
    public void PlainRunningListsUseParagraphNumberingTabsAndMarkerTypography(
        bool footer, WordCompatibilityMode mode, bool authored, double firstLineAdvance) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode;
        document.CompatibilitySettings.DoNotUseIndentAsNumberingTabStop = true;
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordList list = story.AddList(WordListStyle.Custom);
        ConfigureShortNumbering(document, list, authored);
        WordParagraph paragraph = list.AddItem("RUNNING");
        paragraph.FontFamily = "Courier New"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        document.AddParagraph("BODY");
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenPdf(document);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        var marker = letters.First(letter => letter.Value == "1");
        var text = letters.First(letter => letter.Value == "R");
        Assert.Contains("RUNNING", pdf.GetPage(1).Text);
        Assert.InRange(Math.Abs(text.StartBaseLine.X - marker.StartBaseLine.X - firstLineAdvance), 0D, 0.03D);
    }

    private static void ConfigureShortNumbering(WordDocument document, WordList list, bool authored) {
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D); level.HangingIndent= global::OfficeIMO.OfficeLength.Points(54D);
        WordNodeXml.Edit<Level>(document, level.Node, xml => {
            if (authored) xml.PreviousParagraphProperties!.InsertAt(new Tabs(
                new TabStop { Val = TabStopValues.Number, Position = 720 }), 0);
            xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
                new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" });
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NumberedRunningStoriesKeepBoundedExportWhenPageOverridesConsumeTheirTextFrame(bool footer) {
        using WordDocument document = WordDocument.Create();
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordList list = story.AddList(WordListStyle.Custom);
        ConfigureShortNumbering(document, list, true);
        list.AddItem("RUNNING"); document.AddParagraph("BODY");
        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(200D),OfficeIMO.OfficeLength.Points(300D))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        string text = OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(bytes),
            new OfficeIMO.Pdf.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("RUNNING", text); Assert.Contains("BODY", text);
        Assert.InRange(bytes.Length, 1, 1_000_000);
    }

    [Theory]
    [InlineData("body", OfficeHorizontalAlignment.Right, WordListLevelSuffix.Nothing)]
    [InlineData("body", OfficeHorizontalAlignment.Center, WordListLevelSuffix.Nothing)]
    [InlineData("body", OfficeHorizontalAlignment.Right, WordListLevelSuffix.Space)]
    [InlineData("body", OfficeHorizontalAlignment.Center, WordListLevelSuffix.Space)]
    [InlineData("table", OfficeHorizontalAlignment.Right, WordListLevelSuffix.Nothing)]
    [InlineData("table", OfficeHorizontalAlignment.Center, WordListLevelSuffix.Nothing)]
    [InlineData("table", OfficeHorizontalAlignment.Right, WordListLevelSuffix.Space)]
    [InlineData("table", OfficeHorizontalAlignment.Center, WordListLevelSuffix.Space)]
    [InlineData("header", OfficeHorizontalAlignment.Right, WordListLevelSuffix.Nothing)]
    [InlineData("header", OfficeHorizontalAlignment.Center, WordListLevelSuffix.Nothing)]
    [InlineData("header", OfficeHorizontalAlignment.Right, WordListLevelSuffix.Space)]
    [InlineData("header", OfficeHorizontalAlignment.Center, WordListLevelSuffix.Space)]
    public void AlignedNumberingAnchorsIncludeTheSpaceSuffixAndRetainItsText(
        string scope, OfficeHorizontalAlignment alignment, WordListLevelSuffix suffix) {
        using WordDocument document = WordDocument.Create();
        WordList list = scope == "header" ? document.PageSetup.Header.AddList(WordListStyle.Custom) : document.AddCustomList();
        ConfigureShortNumbering(document, list, false);
        WordListLevel level = list.Numbering.Levels[0];
        level.StartNumberingValue(9); level.IndentStart = global::OfficeIMO.OfficeLength.Points(90D); level.HangingIndent= global::OfficeIMO.OfficeLength.Points(36D);
        level.Alignment = alignment; level.LevelSuffix = suffix;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties!.FontSize = new FontSize { Val = "36" });
        WordTableCell? cell = scope == "table" ? document.AddTable(1, 1).Rows[0].Cells[0] : null;
        WordParagraph first = cell == null ? list.AddItem("FIRST") : cell.Paragraphs[0];
        WordParagraph second = cell == null ? list.AddItem("SECOND") : cell.AddParagraph("SECOND");
        first.Text = "FIRST";
        foreach (WordParagraph paragraph in new[] { first, second }) {
            paragraph.FontFamily = "Courier New"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(9);
            if (cell != null) paragraph.Edit(p => p.ParagraphProperties = new ParagraphProperties(new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId })));
        }
        if (scope == "header") document.AddParagraph("BODY");
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { FontFamily = "Courier" } }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        string visible = string.Concat(letters.Select(letter => letter.Value));
        double shift = letters[visible.IndexOf("SECOND", StringComparison.Ordinal)].StartBaseLine.X -
            letters[visible.IndexOf("FIRST", StringComparison.Ordinal)].StartBaseLine.X;
        Assert.InRange(Math.Abs(shift - (alignment == OfficeHorizontalAlignment.Center ? 5.4D : 0D)), 0D, 0.03D);
        if (suffix == WordListLevelSuffix.Space) {
            string text = OfficeIMO.Pdf.PdfReadDocument.Open(bytes,
                new OfficeIMO.Pdf.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
            Assert.Contains("9. FIRST", text); Assert.Contains("10. SECOND", text);
        }
    }

    private static PdfPigDocument OpenPdf(WordDocument document) => PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = { FontFamily = "Courier" }
    }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

    [Theory]
    [InlineData(false, "same-story")]
    [InlineData(true, "same-story")]
    [InlineData(false, "first-variant")]
    [InlineData(true, "first-variant")]
    [InlineData(false, "even-variant")]
    [InlineData(true, "even-variant")]
    [InlineData(false, "numbered-first-line")]
    [InlineData(true, "numbered-first-line")]
    [InlineData(false, "unnumbered-first-line")]
    [InlineData(true, "unnumbered-first-line")]
    public void NumberedRunningFamiliesKeepBoundedExportForEveryParagraphTextFrame(bool footer, string route) {
        using WordDocument document = WordDocument.Create();
        WordHeaderFooter normal = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordList list = normal.AddList(WordListStyle.Custom);
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
        list.Numbering.Levels[0].IndentStart = global::OfficeIMO.OfficeLength.Points(36D);
        list.Numbering.Levels[0].HangingIndent= global::OfficeIMO.OfficeLength.Points(18D);
        WordParagraph numbered = list.AddItem("RUNNING");
        WordHeaderFooter siblingStory = normal;
        if (route == "first-variant") {
            document.Sections[0].PageSetup.DifferentFirstPage = true;
            siblingStory = footer ? document.PageSetup.FirstPageFooter : document.PageSetup.FirstPageHeader;
        } else if (route == "even-variant") {
            document.Sections[0].PageSetup.DifferentOddAndEvenPages = true;
            siblingStory = footer ? document.PageSetup.EvenPageFooter : document.PageSetup.EvenPageHeader;
        }
        WordParagraph paragraph = route == "numbered-first-line" ? numbered : siblingStory.AddParagraph("SIBLING");
        paragraph.Edit(p => {
            p.ParagraphProperties ??= new ParagraphProperties();
            p.ParagraphProperties.Indentation = route.EndsWith("first-line", StringComparison.Ordinal)
                ? new Indentation { Left = route == "numbered-first-line" ? "720" : "0", FirstLine = "2000" }
                : new Indentation { Left = "1440" };
        });
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); document.AddParagraph("BODY");
        Assert.Empty(document.ValidateDocument());
        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(200D),OfficeIMO.OfficeLength.Points(300D)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72D))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        string text = OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(bytes),
            new OfficeIMO.Pdf.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("RUNNING", text); Assert.Contains("BODY", text);
        if (route != "numbered-first-line") Assert.Contains("SIBLING", text);
    }
}
