using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PdfListMarkerAnchorTests {
    [Fact]
    public void HyphenatedFirstListWordRetainsTheContinuationMinimumInAutomaticTables() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points(36D);
        level.Alignment = OfficeHorizontalAlignment.Right;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" }));
        WordTable table = document.AddTable(1, 1);
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "a-abcdefghij";
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        paragraph.Edit(paragraphXml => paragraphXml.ParagraphProperties = new ParagraphProperties(new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId })));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var lines = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2))
            .Select(line => string.Concat(line.Select(letter => letter.Value))).ToArray();
        Assert.Contains(lines, line => line.EndsWith("abcdefghij", StringComparison.Ordinal));
        double cellRight = pdf.GetPage(1).Paths.Where(path => path.IsStroked)
            .Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue)
            .Max(bounds => bounds!.Value.Right);
        Assert.InRange(pdf.GetPage(1).Letters.Max(letter => letter.EndBaseLine.X), 0D, cellRight);
    }

    [Theory]
    [InlineData(false, false, 0)]
    [InlineData(false, true, 0)]
    [InlineData(true, false, 0)]
    [InlineData(false, false, 1)]
    [InlineData(false, true, 1)]
    [InlineData(true, false, 1)]
    [InlineData(false, false, 2)]
    [InlineData(false, true, 2)]
    [InlineData(true, false, 2)]
    [InlineData(false, false, 3)]
    [InlineData(true, false, 3)]
    [InlineData(false, false, 4)]
    [InlineData(true, false, 4)]
    public void NumberingLevelTabsRespectParagraphClearsAndFullOverrides(bool table, bool inline, int mode) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Zero;
        level.Alignment = OfficeHorizontalAlignment.Left;
        WordNodeXml.Edit<Level>(document, level.Node, xml => {
            xml.PreviousParagraphProperties!.InsertAt(new Tabs(
                new TabStop { Val = TabStopValues.Number, Position = 3000 }), 0);
            xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
                new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" });
        });
        WordParagraph paragraph = table ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : list.AddItem("BODY");
        paragraph.Text = "BODY";
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (inline) paragraph.CharacterScale = 95;
        paragraph.Edit(paragraphXml => {
            paragraphXml.ParagraphProperties ??= new ParagraphProperties();
            if (table) paragraphXml.ParagraphProperties.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId });
            if (mode == 1) paragraphXml.ParagraphProperties.Tabs = new Tabs(
                new TabStop { Val = TabStopValues.Left, Position = 2000 });
            if (mode == 2) paragraphXml.ParagraphProperties.Tabs = new Tabs(
                new TabStop { Val = TabStopValues.Clear, Position = 3000 });
        });
        if (mode >= 3) {
            var replacement = (Level)WordNodeXml.Read<Level>(level.Node).CloneNode(true);
            replacement.PreviousParagraphProperties!.RemoveAllChildren<Tabs>();
            if (mode == 3) replacement.PreviousParagraphProperties.InsertAt(new Tabs(
                new TabStop { Val = TabStopValues.Number, Position = 2000 }), 0);
            WordPartXml.EditNumbering(document, numbering => numbering
                .Elements<NumberingInstance>().Single().Append(new LevelOverride(replacement) { LevelIndex = 0 }));
        }
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("12.BODY", string.Concat(letters.Select(letter => letter.Value)));
        double expectedOffset = mode switch { 1 or 3 => 28D, 2 or 4 => 36D, _ => 78D };
        Assert.InRange(Math.Abs(letters[3].StartBaseLine.X - letters[0].StartBaseLine.X - expectedOffset), 0D, 0.03D);
    }

    [Theory]
    [InlineData(OfficeHorizontalAlignment.Left, false, false, 720, 0, 108)]
    [InlineData(OfficeHorizontalAlignment.Center, false, false, 720, 0, 108)]
    [InlineData(OfficeHorizontalAlignment.Right, false, false, 720, 0, 72)]
    [InlineData(OfficeHorizontalAlignment.Left, false, true, 720, 0, 108)]
    [InlineData(OfficeHorizontalAlignment.Center, false, true, 720, 0, 108)]
    [InlineData(OfficeHorizontalAlignment.Right, false, true, 720, 0, 72)]
    [InlineData(OfficeHorizontalAlignment.Left, true, false, 720, 0, 108)]
    [InlineData(OfficeHorizontalAlignment.Center, true, false, 720, 0, 108)]
    [InlineData(OfficeHorizontalAlignment.Right, true, false, 720, 0, 72)]
    [InlineData(OfficeHorizontalAlignment.Left, false, false, 400, 0, 100)]
    [InlineData(OfficeHorizontalAlignment.Left, true, false, 400, 0, 100)]
    [InlineData(OfficeHorizontalAlignment.Left, false, true, 720, 2000, 100)]
    [InlineData(OfficeHorizontalAlignment.Left, true, false, 720, 2000, 100)]
    public void TabSuffixUsesTheNextStopWhenTheMarkerOverrunsTheBodyIndent(
        OfficeHorizontalAlignment alignment, bool table, bool inline, int defaultTabTwips, int explicitTabTwips, double expectedBodyOffset) {
        using WordDocument document = WordDocument.Create();
        document.Settings.DefaultTabStop = OfficeIMO.OfficeLength.Points(defaultTabTwips / 20D);
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Zero;
        level.Alignment = alignment;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" }));
        WordParagraph paragraph = table ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : list.AddItem("BODY");
        paragraph.Text = "BODY\nNEXT";
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (inline) paragraph.CharacterScale = 95;
        paragraph.Edit(paragraphXml => {
            paragraphXml.ParagraphProperties ??= new ParagraphProperties();
            if (table) paragraphXml.ParagraphProperties.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId });
            if (explicitTabTwips > 0) paragraphXml.ParagraphProperties.Tabs = new Tabs(
                new TabStop { Val = TabStopValues.Left, Position = explicitTabTwips });
        });
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("12.BODYNEXT", string.Concat(letters.Select(letter => letter.Value)));
        double markerAnchor = alignment switch {
            OfficeHorizontalAlignment.Right => letters[2].EndBaseLine.X,
            OfficeHorizontalAlignment.Center => (letters[0].StartBaseLine.X + letters[2].EndBaseLine.X) / 2D,
            _ => letters[0].StartBaseLine.X
        };
        Assert.InRange(Math.Abs(letters[3].StartBaseLine.X - markerAnchor - (expectedBodyOffset - 72D)), 0D, 0.03D);
        Assert.InRange(Math.Abs(letters[7].StartBaseLine.X - markerAnchor), 0D, 0.03D);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void OmittedNumberingJustificationRetainsLeftAlignment(bool table, bool inline) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Zero;
        level.Alignment = OfficeHorizontalAlignment.Left;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" }));
        WordParagraph paragraph = table ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : list.AddItem("BODY");
        paragraph.Text = "BODY";
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (inline) paragraph.CharacterScale = 95;
        if (table) paragraph.Edit(paragraphXml => paragraphXml.ParagraphProperties = new ParagraphProperties(new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId })));
        var options = new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { FontFamily = "Courier" } };
        using var explicitPdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var expected = explicitPdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        // Remove last: the public getter can materialize Word's left default.
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.LevelJustification = null);
        using var omittedPdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var actual = omittedPdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("12.BODY", string.Concat(actual.Select(letter => letter.Value)));
        Assert.InRange(Math.Abs(actual[0].StartBaseLine.X - expected[0].StartBaseLine.X), 0D, 0.03D);
        Assert.InRange(Math.Abs(actual[3].StartBaseLine.X - expected[3].StartBaseLine.X), 0D, 0.03D);
    }

    [Theory]
    [InlineData(OfficeHorizontalAlignment.Left, WordListLevelSuffix.Nothing, 12, 100)]
    [InlineData(OfficeHorizontalAlignment.Center, WordListLevelSuffix.Nothing, 12, 100)]
    [InlineData(OfficeHorizontalAlignment.Right, WordListLevelSuffix.Nothing, 12, 100)]
    [InlineData(OfficeHorizontalAlignment.Left, WordListLevelSuffix.Space, 12, 100)]
    [InlineData(OfficeHorizontalAlignment.Center, WordListLevelSuffix.Space, 12, 100)]
    [InlineData(OfficeHorizontalAlignment.Right, WordListLevelSuffix.Space, 12, 100)]
    [InlineData(OfficeHorizontalAlignment.Left, WordListLevelSuffix.Space, 20, 100)]
    [InlineData(OfficeHorizontalAlignment.Left, WordListLevelSuffix.Space, 12, 50)]
    public void SpaceAndNothingSuffixesFollowEachItemsActualMarkerWidth(OfficeHorizontalAlignment alignment, WordListLevelSuffix suffix, int markerFontSize, int widthPercentage) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(9));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points(36D);
        level.Alignment = alignment;
        level.LevelSuffix = suffix;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = (markerFontSize * 2).ToString() }));
        foreach (string text in new[] { "FIRST", "SECOND" }) {
            WordParagraph paragraph = list.AddItem(text);
            paragraph.FontFamily = "Courier New";
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph.Edit(paragraphXml => {
                paragraphXml.ParagraphProperties ??= new ParagraphProperties();
                paragraphXml.ParagraphProperties.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(
                    new RunFonts { Ascii = "Times New Roman", HighAnsi = "Times New Roman" },
                    new CharacterScale { Val = widthPercentage }, new FontSize { Val = "40" });
            });
        }
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var lines = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2)).ToArray();
        Assert.Equal(2, lines.Length);
        for (int i = 0; i < lines.Length; i++) {
            var letters = lines[i].ToArray();
            int markerLength = i == 0 ? 2 : 3;
            Assert.Equal(i == 0 ? "9.FIRST" : "10.SECOND", string.Concat(letters.Select(letter => letter.Value)));
            double gap = letters[markerLength].StartBaseLine.X - letters[markerLength - 1].EndBaseLine.X;
            // The Arial suffix uses the numbering size independently of the
            // Courier marker/body and the Times20 paragraph mark.
            double expectedGap = suffix == WordListLevelSuffix.Space ? 0.278D * markerFontSize * widthPercentage / 100D : 0D;
            Assert.InRange(Math.Abs(gap - expectedGap), 0D, 0.03D);
        }
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 0)]
    [InlineData(false, 40)]
    [InlineData(true, 40)]
    public void ListMarkerTrackingUsesTheParagraphMarkInsteadOfDirectBodyRunFormatting(bool table, int markerSpacingTwips) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points(36D);
        level.Alignment = OfficeHorizontalAlignment.Right;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" }));
        WordParagraph paragraph = table ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : list.AddItem("MARKER BODY");
        paragraph.Text = "MARKER BODY";
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        paragraph.CharacterSpacing = OfficeLength.Emus((long)(20) * 635);
        paragraph.Edit(paragraphXml => {
            paragraphXml.ParagraphProperties ??= new ParagraphProperties();
            paragraphXml.ParagraphProperties.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId });
            paragraphXml.ParagraphProperties.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(
                new Spacing { Val = markerSpacingTwips });
        });
        Assert.Empty(document.ValidateDocument());
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("12.MARKERBODY", string.Concat(letters.Select(letter => letter.Value)));
        double markerAdvance = letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
        double bodyAdvance = letters[4].StartBaseLine.X - letters[3].StartBaseLine.X;
        Assert.InRange(Math.Abs(markerAdvance - 7.2D - markerSpacingTwips / 20D), 0D, 0.03D);
        Assert.InRange(Math.Abs(bodyAdvance - 8.2D), 0D, 0.03D);
    }

    [Theory]
    [InlineData(OfficeHorizontalAlignment.Left, 720)]
    [InlineData(OfficeHorizontalAlignment.Right, 720)]
    [InlineData(OfficeHorizontalAlignment.Center, 720)]
    [InlineData(OfficeHorizontalAlignment.Right, 0)]
    [InlineData(OfficeHorizontalAlignment.Center, 0)]
    public void TableListMarkersKeepTheirAnchorSeparateFromTheBodyIndent(OfficeHorizontalAlignment alignment, int hangingTwips) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points((hangingTwips) / 20D);
        level.Alignment = alignment;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" }));
        WordParagraph paragraph = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "MARKER BODY";
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        paragraph.Edit(paragraphXml => paragraphXml.ParagraphProperties = new ParagraphProperties(new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId })));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("12.MARKERBODY", string.Concat(letters.Select(letter => letter.Value)));
        Assert.InRange(Math.Abs(letters[3].StartBaseLine.Y - letters[0].StartBaseLine.Y), 0D, 0.03D);
        double anchor = alignment switch {
            OfficeHorizontalAlignment.Right => letters[2].EndBaseLine.X,
            OfficeHorizontalAlignment.Center => (letters[0].StartBaseLine.X + letters[2].EndBaseLine.X) / 2D,
            _ => letters[0].StartBaseLine.X
        };
        if (alignment == OfficeHorizontalAlignment.Right || hangingTwips > 0)
            Assert.InRange(Math.Abs(letters[3].StartBaseLine.X - anchor - hangingTwips / 20D), 0D, 0.03D);
    }

    [Theory]
    [InlineData(OfficeHorizontalAlignment.Left, 720, false)]
    [InlineData(OfficeHorizontalAlignment.Right, 720, false)]
    [InlineData(OfficeHorizontalAlignment.Center, 720, false)]
    [InlineData(OfficeHorizontalAlignment.Right, 0, false)]
    [InlineData(OfficeHorizontalAlignment.Center, 0, false)]
    [InlineData(OfficeHorizontalAlignment.Left, 720, true)]
    [InlineData(OfficeHorizontalAlignment.Right, 720, true)]
    [InlineData(OfficeHorizontalAlignment.Center, 720, true)]
    [InlineData(OfficeHorizontalAlignment.Right, 0, true)]
    [InlineData(OfficeHorizontalAlignment.Center, 0, true)]
    public void BodyListMarkersAlignAtTheAuthoredHangingAnchor(OfficeHorizontalAlignment alignment, int hangingTwips, bool inline) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddCustomList();
        list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot).StartNumberingValue(12));
        WordListLevel level = list.Numbering.Levels[0];
        level.IndentStart = global::OfficeIMO.OfficeLength.Points(72D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points((hangingTwips) / 20D);
        level.Alignment = alignment;
        WordNodeXml.Edit<Level>(document, level.Node, xml => xml.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(
            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" }, new FontSize { Val = "24" }, new CharacterScale { Val = 100 }));
        WordParagraph paragraph = list.AddItem("MARKER BODY");
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (inline) paragraph.CharacterScale = 95;
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Courier" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("12.MARKERBODY", string.Concat(letters.Select(letter => letter.Value)));
        double start = letters[0].StartBaseLine.X;
        double end = letters[2].EndBaseLine.X;
        double actualAnchor = alignment switch {
            OfficeHorizontalAlignment.Right => end,
            OfficeHorizontalAlignment.Center => (start + end) / 2D,
            _ => start
        };
        double expectedAnchor = 72D + 72D - hangingTwips / 20D;
        Assert.InRange(Math.Abs(actualAnchor - expectedAnchor), 0D, 0.03D);
        // A tab suffix retains the body indent when the marker ends at its anchor.
        if (alignment == OfficeHorizontalAlignment.Right || hangingTwips > 0)
            Assert.InRange(Math.Abs(letters[3].StartBaseLine.X - 144D), 0D, 0.03D);
    }
}
