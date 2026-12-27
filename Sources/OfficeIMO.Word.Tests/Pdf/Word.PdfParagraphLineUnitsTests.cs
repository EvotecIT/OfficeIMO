using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(true, OfficeLineSpacingRule.Multiple, 240, false, 36D)]
    [InlineData(true, OfficeLineSpacingRule.Multiple, 240, true, 36D)]
    [InlineData(true, OfficeLineSpacingRule.Multiple, 360, false, 45D)]
    [InlineData(true, OfficeLineSpacingRule.AtLeast, 600, false, 48D)]
    [InlineData(true, OfficeLineSpacingRule.Exact, 240, false, 30D)]
    [InlineData(false, OfficeLineSpacingRule.Multiple, 240, false, 28.5D)]
    [InlineData(false, OfficeLineSpacingRule.Multiple, 360, false, 36.75D)]
    [InlineData(false, OfficeLineSpacingRule.Exact, 240, false, 24D)]
    public void SaveAsPdf_ParagraphSpacingInLinesUsesSectionUnitsRatherThanTheLineAdvance(
        bool grid, OfficeLineSpacingRule rule, int line, bool after, double expected) {
        using WordDocument source = CreateLineUnitsDocument(grid, rule, line);
        foreach (WordParagraph paragraph in source.Paragraphs) {
            paragraph.Edit(p => {
                SpacingBetweenLines spacing = p.ParagraphProperties!.SpacingBetweenLines!;
                if (after) spacing.AfterLines = 100; else spacing.BeforeLines = 100;
            });
        }
        double[] baselines = ExportGridDocumentBaselines(source);
        Assert.Equal(expected, baselines[0] - baselines[1], 3);
        Assert.Equal(expected, baselines[1] - baselines[2], 3);
    }

    [Theory]
    [InlineData("style", 36D)]
    [InlineData("document", 36D)]
    [InlineData("snap-disabled", 34.5D)]
    public void SaveAsPdf_InheritedLineUnitsTakePrecedenceOverDirectPointSpacing(string route, double expected) {
        using WordDocument source = CreateLineUnitsDocument(true, OfficeLineSpacingRule.Multiple, 240);
        WordPartXml.EditStyles(source, styles => {
            if (route == "document") {
                ParagraphPropertiesBaseStyle defaults = styles.DocDefaults!.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!;
                (defaults.SpacingBetweenLines ??= new SpacingBetweenLines()).BeforeLines = 100;
            } else {
                Style normal = styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal");
                StyleParagraphProperties properties = normal.StyleParagraphProperties ??= new StyleParagraphProperties();
                (properties.SpacingBetweenLines ??= new SpacingBetweenLines()).BeforeLines = 100;
            }
        });
        if (route == "snap-disabled") foreach (WordParagraph paragraph in source.Paragraphs)
            paragraph.Edit(p => p.ParagraphProperties!.Append(new SnapToGrid { Val = false }));
        double[] baselines = ExportGridDocumentBaselines(source);
        Assert.Equal(expected, baselines[0] - baselines[1], 3);
        Assert.Equal(expected, baselines[1] - baselines[2], 3);
    }

    [Fact]
    public void SaveAsPdf_ZeroLineUnitsInATableStyleLeaveThePointSpacing() {
        static double Gap(string units) {
            using WordDocument document = LoadReviewMarkupDocument(
                "<w:tbl><w:tblPr><w:tblStyle w:val=\"Spaced\"/><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" +
                "<w:tr><w:tc><w:p><w:r><w:t>First</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>");
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"table\" w:styleId=\"Spaced\"><w:name w:val=\"Spaced\"/>" +
                "<w:pPr><w:spacing " + units + " w:before=\"400\" w:after=\"200\"/></w:pPr></w:style>")));
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new OfficeIMO.Word.Pdf.WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToList();
            return words.Single(word => word.Text == "First").BoundingBox.Bottom - words.Single(word => word.Text == "Second").BoundingBox.Bottom;
        }

        double points = Gap("");
        Assert.True(points > 30D);
        Assert.Equal(points, Gap("w:beforeLines=\"0\" w:afterLines=\"0\""), 1);
    }

    [Fact]
    public void SaveAsPdf_TableParagraphLineUnitsUseTheGridPitchWithoutEnablingTableLineHeightAdjustment() {
        using WordDocument source = CreateLineUnitsDocument(true, OfficeLineSpacingRule.Multiple, 240);
        WordParagraph[] paragraphs = source.Paragraphs.ToArray();
        source.AddTable(1, 1);
        foreach (WordParagraph paragraph in paragraphs) {
            paragraph.Edit(p => p.ParagraphProperties!.SpacingBetweenLines!.BeforeLines = 100);
        }
        MoveLineUnitsParagraphsIntoTable(source);
        double[] baselines = ExportGridDocumentBaselines(source);
        Assert.Equal(34.5D, baselines[0] - baselines[1], 3);
        Assert.Equal(34.5D, baselines[1] - baselines[2], 3);
    }

    [Theory]
    [InlineData("points", 30D)]
    [InlineData("line-units", 18D)]
    [InlineData("explicit-break", 30D)]
    [InlineData("automatic-break", 30D)]
    [InlineData("columns", 18D)]
    [InlineData("list", 18D)]
    public void SaveAsPdf_InitialParagraphSpacingIsPreservedAndSuppressedAtLaterPageStarts(string route, double expected) {
        bool grid = route is "line-units" or "columns" or "list";
        using WordDocument plain = CreateLineUnitsDocument(grid, OfficeLineSpacingRule.Multiple, 240, route);
        using WordDocument spaced = CreateLineUnitsDocument(grid, OfficeLineSpacingRule.Multiple, 240, route);
        if (route == "columns") { plain.Sections[0].ColumnCount = 2; spaced.Sections[0].ColumnCount = 2; }
        if (route == "automatic-break") {
            WordPartXml.EditSectionProperties(plain.Sections[0], properties => properties.GetFirstChild<PageSize>()!.Height = 5000);
            WordPartXml.EditSectionProperties(spaced.Sections[0], properties => properties.GetFirstChild<PageSize>()!.Height = 5000);
        }
        WordParagraph[] paragraphs = spaced.Paragraphs.ToArray();
        for (int index = 0; index < paragraphs.Length; index++) {
            if (grid) paragraphs[index].Edit(p => p.ParagraphProperties!.SpacingBetweenLines!.BeforeLines = 100);
            else paragraphs[index].SpacingBefore = global::OfficeIMO.OfficeLength.Points(30D);
            if (route == "explicit-break" && index > 0) {
                paragraphs[index].Edit(p => p.ParagraphProperties!.Append(new PageBreakBefore()));
                plain.Paragraphs[index].Edit(p => p.ParagraphProperties!.Append(new PageBreakBefore()));
            }
        }
        double[] original = ExportGridDocumentBaselines(plain);
        double[] result = ExportGridDocumentBaselines(spaced);
        Assert.Equal(expected, original[0] - result[0], 3);
        if (route == "explicit-break") {
            Assert.Equal(original[1], result[1], 3);
            Assert.Equal(original[2], result[2], 3);
        }
        if (route == "automatic-break") Assert.Equal(original[0], result[2], 3);
    }

    [Fact]
    public void SaveAsPdf_ListItemsRetainIndividualGridSnappingWhenTheirMinimumAdvancesMatch() {
        using WordDocument snapped = CreateLineUnitsDocument(true, OfficeLineSpacingRule.AtLeast, 600, "list");
        using WordDocument mixed = CreateLineUnitsDocument(true, OfficeLineSpacingRule.AtLeast, 600, "list");
        mixed.Paragraphs[1].Edit(p => p.ParagraphProperties!.Append(new SnapToGrid { Val = false }));
        double[] original = ExportGridDocumentBaselines(snapped);
        double[] result = ExportGridDocumentBaselines(mixed);
        Assert.Equal(original[0], result[0], 3);
        Assert.Equal(.75D, original[1] - result[1], 3);
        Assert.Equal(original[2], result[2], 3);
    }

    [Theory]
    [InlineData(true, 100, 0, false, 36D)]
    [InlineData(true, 100, 50, false, 36D)]
    [InlineData(true, 50, 100, false, 36D)]
    [InlineData(false, 100, 0, false, 28.5D)]
    [InlineData(true, 100, 50, true, 18D)]
    [InlineData(false, 100, 50, true, 16.5D)]
    public void SaveAsPdf_ListParagraphLineUnitsPreserveCollapsedItemSpacing(
        bool grid, int before, int after, bool contextual, double expected) {
        using WordDocument source = CreateLineUnitsDocument(grid, OfficeLineSpacingRule.Multiple, 240, "list");
        foreach (WordParagraph paragraph in source.Paragraphs) {
            paragraph.Edit(p => {
                SpacingBetweenLines spacing = p.ParagraphProperties!.SpacingBetweenLines!;
                spacing.BeforeLines = before;
                spacing.AfterLines = after;
                p.ParagraphProperties.Append(new ContextualSpacing { Val = contextual });
            });
        }
        double[] baselines = ExportGridDocumentBaselines(source);
        Assert.Equal(expected, baselines[0] - baselines[1], 3);
        Assert.Equal(expected, baselines[1] - baselines[2], 3);
    }

    [Theory]
    [InlineData("list", "010", 27D, 27D)]
    [InlineData("list", "101", 27D, 27D)]
    [InlineData("inline", "010", 27D, 27D)]
    [InlineData("inline", "101", 27D, 27D)]
    [InlineData("body", "010", 27D, 27D)]
    [InlineData("body", "101", 27D, 27D)]
    [InlineData("table", "010", 25.5D, 25.5D)]
    [InlineData("table", "101", 25.5D, 25.5D)]
    public void SaveAsPdf_ParagraphLineUnitsHonorEachItemsContextualSpacing(
        string route, string flags, double firstAdvance, double secondAdvance) {
        using WordDocument source = CreateLineUnitsDocument(true, OfficeLineSpacingRule.Multiple, 240, route);
        WordParagraph[] paragraphs = source.Paragraphs.ToArray();
        for (int i = 0; i < paragraphs.Length; i++) {
            bool contextual = flags[i] == '1';
            paragraphs[i].Edit(p => {
                ParagraphProperties properties = p.ParagraphProperties!;
                properties.SpacingBetweenLines!.BeforeLines = 100;
                properties.SpacingBetweenLines.AfterLines = 50;
                properties.Append(new ContextualSpacing { Val = contextual });
            });
        }
        if (route == "table") {
            source.AddTable(1, 1);
            MoveLineUnitsParagraphsIntoTable(source);
        }
        double[] baselines = ExportGridDocumentBaselines(source);
        Assert.Equal(firstAdvance, baselines[0] - baselines[1], 3);
        Assert.Equal(secondAdvance, baselines[1] - baselines[2], 3);
    }

    [Theory]
    [InlineData("document")]
    [InlineData("paragraph-style")]
    [InlineData("table-style")]
    public void SaveAsPdf_OmittedAutomaticRuleRetainsInheritedLineUnits(string location) {
        using WordDocument explicitRule = CreateOmittedAutomaticLineUnitsDocument(location, true);
        using WordDocument omittedRule = CreateOmittedAutomaticLineUnitsDocument(location, false);
        // Exercise persisted native declarations, not only an in-memory typed round trip.
        using WordDocument explicitSaved = WordDocument.Load(new System.IO.MemoryStream(explicitRule.ToBytes()));
        using WordDocument omittedSaved = WordDocument.Load(new System.IO.MemoryStream(omittedRule.ToBytes()));
        double[] expected = ExportGridDocumentBaselines(explicitSaved);
        double[] actual = ExportGridDocumentBaselines(omittedSaved);
        Assert.Equal(3, expected.Length);
        Assert.Equal(expected.Length, actual.Length);
        for (int index = 0; index < expected.Length; index++) Assert.Equal(expected[index], actual[index], 3);
    }

    private static WordDocument CreateOmittedAutomaticLineUnitsDocument(string location, bool explicitRule) {
        WordDocument document = CreateLineUnitsDocument(false, OfficeLineSpacingRule.Multiple, 360);
        WordPartXml.EditStyles(document, styles => {
            foreach (Style style in styles.Elements<Style>())
                if (style.StyleParagraphProperties != null) style.StyleParagraphProperties.SpacingBetweenLines = null;
            styles.DocDefaults!.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines = null;
        });
        WordParagraph[] paragraphs = document.Paragraphs.ToArray();
        foreach (WordParagraph paragraph in paragraphs) paragraph.LineSpacing = null;
        var spacing = new SpacingBetweenLines { Line = "360", BeforeLines = 100,
            LineRule = explicitRule ? LineSpacingRuleValues.Auto : null };
        if (location == "document") {
            WordPartXml.EditStyles(document, styles =>
                styles.DocDefaults!.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines = spacing);
        } else if (location == "paragraph-style") {
            WordPartXml.EditStyles(document, styles => {
                Style normal = styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal");
                (normal.StyleParagraphProperties ??= new StyleParagraphProperties()).SpacingBetweenLines = spacing;
            });
        } else {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.ConditionalFormattingFirstRow = false;
            WordPartXml.EditStyles(document, styles => {
                Style grid = styles.Elements<Style>().Single(style => style.StyleId?.Value == "TableGrid");
                (grid.StyleParagraphProperties ??= new StyleParagraphProperties()).SpacingBetweenLines = spacing;
            });
            MoveLineUnitsParagraphsIntoTable(document);
        }
        return document;
    }

    /// <summary>Moves the body paragraphs ahead of the last table into its first cell, replacing the cell's paragraphs.</summary>
    private static void MoveLineUnitsParagraphsIntoTable(WordDocument document) {
        WordPartXml.EditBody(document, body => {
            Table table = body.Elements<Table>().Last();
            Paragraph[] moved = table.ElementsBefore().OfType<Paragraph>().ToArray();
            TableCell cell = table.Descendants<TableCell>().First();
            cell.RemoveAllChildren<Paragraph>();
            foreach (Paragraph paragraph in moved) {
                paragraph.Remove();
                cell.Append(paragraph);
            }
        });
    }

    private static WordDocument CreateLineUnitsDocument(bool grid, OfficeLineSpacingRule rule, int line, string route = "body") {
        WordDocument source = WordDocument.Create();
        if (grid) WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.Append(new DocGrid { Type = DocGridValues.Lines, LinePitch = 360 }));
        WordList? list = route is "list" or "inline" ? source.AddCustomList() : null;
        list?.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot) {
            LevelSuffix = route == "inline" ? WordListLevelSuffix.Space : WordListLevelSuffix.Tab
        });
        foreach (char text in "ABC") {
            WordParagraph paragraph = list?.AddItem(text.ToString()) ?? source.AddParagraph(text.ToString());
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(11);
            paragraph.FontFamily = "Arial";
            paragraph.LineSpacing = (rule) switch { global::OfficeIMO.OfficeLineSpacingRule.Exact => global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(line) * 635))), global::OfficeIMO.OfficeLineSpacingRule.AtLeast => global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Emus(checked((long)(line) * 635))), _ => global::OfficeIMO.OfficeLineSpacing.Multiple((line) / 240D) };
            paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        return source;
    }
}
