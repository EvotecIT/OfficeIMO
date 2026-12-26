using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(11, OfficeLineSpacingRule.Multiple, 240, 18D)]
    [InlineData(20, OfficeLineSpacingRule.Multiple, 240, 36D)]
    [InlineData(11, OfficeLineSpacingRule.Multiple, 360, 27D)]
    [InlineData(20, OfficeLineSpacingRule.Multiple, 360, 36D)]
    [InlineData(11, OfficeLineSpacingRule.AtLeast, 600, 30D)]
    [InlineData(20, OfficeLineSpacingRule.AtLeast, 600, 36D)]
    [InlineData(11, OfficeLineSpacingRule.Exact, 240, 12D)]
    public void SaveAsPdf_LineGridUsesNaturalLineBoxesAndAuthoredSpacing(int size, OfficeLineSpacingRule rule, int line, double expected) {
        double[] baselines = ExportGridBaselines(size, rule, line, "body");
        Assert.Equal(expected, baselines[0] - baselines[1], 3);
        Assert.Equal(expected, baselines[1] - baselines[2], 3);
    }

    [Theory]
    [InlineData("disabled", 16.5D)]
    [InlineData("style-disabled", 16.5D)]
    [InlineData("direct-enabled", 18D)]
    [InlineData("table", 16.5D)]
    [InlineData("table-adjust", 18D)]
    [InlineData("columns", 18D)]
    [InlineData("table-style-disabled", 16.5D)]
    [InlineData("table-direct-enabled", 18D)]
    [InlineData("table-conditional-disabled", 16.5D)]
    public void SaveAsPdf_LineGridRespectsParagraphOverridesAndTableCompatibility(string route, double expected) {
        double[] baselines = ExportGridBaselines(11, OfficeLineSpacingRule.Multiple, 240, route);
        Assert.Equal(expected, baselines[0] - baselines[1], 3);
        Assert.Equal(expected, baselines[1] - baselines[2], 3);
    }

    [Fact]
    public void SaveAsPdf_LineGridPositionsTheBaselineInsideTheExpandedLineBox() {
        double baseline = ExportGridBaselines(11, OfficeLineSpacingRule.Multiple, 240, "disabled")[0];
        Assert.Equal(.75D, baseline - ExportGridBaselines(11, OfficeLineSpacingRule.Multiple, 240, "body")[0], 3);
        Assert.Equal(12.75D, baseline - ExportGridBaselines(11, OfficeLineSpacingRule.AtLeast, 600, "body")[0], 3);
    }

    [Fact]
    public void SaveAsPdf_LineGridWithoutAPitchKeepsEachLinesOwnHeight() {
        double[] baselines = ExportGridBaselines(11, OfficeLineSpacingRule.Multiple, 360, "no-pitch");
        Assert.Equal(16.5D, baselines[0] - baselines[1], 1);
        Assert.Equal(16.5D, baselines[1] - baselines[2], 1);
    }

    // The paragraph mark is 48 points high, but a line with nothing except the picture takes the rows the picture needs.
    // Word measures the picture in dots of 0.12 points, so one that is 0.003 points higher than a row still fits it.
    // A hidden picture takes no row, so the line has the rows of the paragraph mark.
    [Theory]
    [InlineData(19D, 90D, true)]
    [InlineData(17D, 36D)]
    [InlineData(18.003D, 36D)]
    [InlineData(19D, 54D)]
    public void SaveAsPdf_LineGridGivesAPictureTheRowsItNeeds(double height, double expected, bool hidden = false) {
        using WordDocument source = WordDocument.Create();
        WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.Append(new DocGrid { Type = DocGridValues.Lines, LinePitch = 360 }));
        AddText("A");
        using (var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(4, 4)))
            source.AddParagraph().AddImage(image, OfficeLength.Points(height), OfficeLength.Points(height), new WordImageOptions { FileName = "picture.png" });
        AddText("B");
        AddText("C");
        source.Paragraphs[1].Edit(p => {
            ParagraphProperties properties = p.ParagraphProperties ??= new ParagraphProperties();
            properties.SpacingBetweenLines = new SpacingBetweenLines { Before = "0", After = "0", Line = "240", LineRule = LineSpacingRuleValues.Auto };
            properties.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new FontSize { Val = "96" });
            if (hidden) foreach (Run run in p.Elements<Run>()) run.RunProperties = new RunProperties(new Vanish());
        });
        double[] baselines = ExportGridDocumentBaselines(source);
        Assert.Equal(expected, baselines[0] - baselines[1], 1);
        Assert.Equal(18D, baselines[1] - baselines[2], 1);

        void AddText(string text) => source.AddParagraph().Edit(p => {
            p.RemoveAllChildren<Run>();
            p.ParagraphProperties = new ParagraphProperties(new SpacingBetweenLines { Before = "0", After = "0", Line = "240", LineRule = LineSpacingRuleValues.Auto });
            p.Append(new Run(new RunProperties(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new FontSize { Val = "22" }), new Text(text)));
        });
    }

    private static double[] ExportGridBaselines(int size, OfficeLineSpacingRule rule, int line, string route) {
        using WordDocument source = WordDocument.Create();
        WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.Append(new DocGrid { Type = DocGridValues.Lines, LinePitch = route == "no-pitch" ? null : 360 }));
        // Style edits go in while the package is still owned: the paragraph edits below move the document to the SDK.
        WordPartXml.EditStyles(source, styles => {
            if (route is "style-disabled" or "direct-enabled") {
                Style normal = styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal");
                (normal.StyleParagraphProperties ??= new StyleParagraphProperties()).Append(new SnapToGrid { Val = false });
            }
            if (route is "table-style-disabled" or "table-direct-enabled" or "table-conditional-disabled") {
                var gridStyle = new Style {
                    Type = StyleValues.Table, StyleId = "GridTest", StyleName = new StyleName { Val = "Grid Test" },
                    StyleParagraphProperties = new StyleParagraphProperties(new SnapToGrid { Val = false })
                };
                if (route == "table-conditional-disabled") {
                    gridStyle.StyleParagraphProperties = null;
                    gridStyle.Append(new TableStyleProperties(new StyleParagraphProperties(new SnapToGrid { Val = false })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                }
                styles.Append(gridStyle);
            }
        });
        if (route == "columns") source.Sections[0].ColumnCount = 2;
        WordTable? table = route.StartsWith("table", StringComparison.Ordinal) ? source.AddTable(1, 1) : null;
        WordParagraph paragraph = table?.Rows[0].Cells[0].Paragraphs[0] ?? source.AddParagraph();
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.Append(new Run(new RunProperties(new FontSize { Val = (size * 2).ToString() },
                new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }), new Text("A"), new Break(), new Text("B"), new Break(), new Text("C")));
        });
        paragraph.LineSpacing = (rule) switch { global::OfficeIMO.OfficeLineSpacingRule.Exact => global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(line) * 635))), global::OfficeIMO.OfficeLineSpacingRule.AtLeast => global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Emus(checked((long)(line) * 635))), _ => global::OfficeIMO.OfficeLineSpacing.Multiple((line) / 240D) };
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        if (route == "disabled") paragraph.Edit(p => p.ParagraphProperties!.Append(new SnapToGrid { Val = false }));
        if (route == "direct-enabled") paragraph.Edit(p => p.ParagraphProperties!.Append(new SnapToGrid { Val = true }));
        if (route is "table-adjust" or "table-style-disabled" or "table-direct-enabled" or "table-conditional-disabled") WordPartXml.EditSettings(source, settings => settings
            .GetFirstChild<Compatibility>()!.Append(new AdjustLineHeightInTable()));
        if (route is "table-style-disabled" or "table-direct-enabled" or "table-conditional-disabled") {
            if (route == "table-conditional-disabled") table!.ConditionalFormattingFirstRow = true;
            table!.Edit(t => (t.GetFirstChild<TableProperties>() ?? t.PrependChild(new TableProperties())).TableStyle = new TableStyle { Val = "GridTest" });
            if (route == "table-direct-enabled") paragraph.Edit(p => p.ParagraphProperties!.Append(new SnapToGrid { Val = true }));
        }
        return ExportGridDocumentBaselines(source);
    }

    private static double[] ExportGridDocumentBaselines(WordDocument source) {
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(1200, -300, 0, 300,
                Enumerable.Range(32, 95).ToArray()), "OfficeIMO-Grid-Regular");
        string original = WordPartXml.Document(source).OuterXml;
        using var pdf = PdfPigDocument.Open(source.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(original, WordPartXml.Document(source).OuterXml);
        var letters = pdf.GetPages().SelectMany(page => page.Letters).Where(letter => letter.Value is "A" or "B" or "C").ToArray();
        Assert.Equal("ABC", string.Concat(letters.Select(letter => letter.Value)));
        return letters.Select(letter => letter.StartBaseLine.Y).ToArray();
    }
}
