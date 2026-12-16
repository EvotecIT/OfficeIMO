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
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_MixedExplicitAndInheritedSizesRemainIndependent(bool nativeDoc, bool table) {
        using WordDocument source = WordDocument.Create();
        WordPartXml.EditStyles(source, styles => {
            foreach (FontSize size in styles.Descendants<FontSize>().ToArray()) size.Remove();
            foreach (FontSizeComplexScript size in styles.Descendants<FontSizeComplexScript>().ToArray()) size.Remove();
            styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.Append(new FontSize { Val = "24" });
        });
        var paragraph = table ? source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0] : source.AddParagraph();
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.Append(new Run(new RunProperties(new FontSize { Val = "16" }), new Text("A")),
                new Run(new Text("B")));
        });
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(8D, Assert.Single(letters, letter => letter.Value == "A").PointSize, 3);
        Assert.Equal(12D, Assert.Single(letters, letter => letter.Value == "B").PointSize, 3);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_EmptyParagraphUsesItsMarkFontMetrics(bool nativeDoc, bool hidden) {
        const string markFamily = "OfficeIMO Tall Paragraph Mark";
        using WordDocument source = WordDocument.Create();
        var first = source.AddParagraph("A");
        var blank = source.AddParagraph();
        var last = source.AddParagraph("B");
        foreach (var paragraph in new[] { first, blank, last }) {
            paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Points(20));
            paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.Edit(p => {
                foreach (Run run in p.Descendants<Run>())
                    (run.RunProperties ??= new RunProperties()).FontSize = new FontSize { Val = "16" };
            });
        }
        blank.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.ParagraphProperties!.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(
                new RunFonts { Ascii = markFamily, HighAnsi = markFamily }, new FontSize { Val = "64" });
        });
        if (hidden) blank.Edit(p => p.Append(new Run(new RunProperties(new Vanish(), new FontSize { Val = "144" }), new Text("Invisible"))));
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()), "OfficeIMO-Portable-Regular");
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(markFamily, CreateFontWithLineMetrics(1200, -300, ' ')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        // The visible line advances by 20pt; the 32pt mark uses its own 1.5-em font box (48pt).
        Assert.Equal(68D, Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Theory]
    [InlineData(false, false, false, 52D)]
    [InlineData(false, false, true, 40D)]
    [InlineData(false, true, false, 52D)]
    [InlineData(false, true, true, 40D)]
    [InlineData(true, false, false, 52D)]
    [InlineData(true, false, true, 40D)]
    [InlineData(true, true, false, 52D)]
    [InlineData(true, true, true, 40D)]
    public void SaveAsPdf_EmptyParagraphMarksUseExplicitSpacingUnits(bool nativeDoc, bool table, bool exact, double expected) {
        using WordDocument source = WordDocument.Create();
        WordTableCell? cell = table ? source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0] : null;
        var first = cell == null ? source.AddParagraph("A") : cell.AddParagraph("A", removeExistingParagraphs: true);
        var blank = cell == null ? source.AddParagraph() : cell.AddParagraph();
        var last = cell == null ? source.AddParagraph("B") : cell.AddParagraph("B");
        foreach (var paragraph in new[] { first, blank, last }) {
            paragraph.LineSpacing = exact ? OfficeLineSpacing.Exact(OfficeLength.Points(20)) : OfficeLineSpacing.AtLeast(OfficeLength.Points(20));
            paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.Edit(p => {
                foreach (Run run in p.Descendants<Run>())
                    (run.RunProperties ??= new RunProperties()).FontSize = new FontSize { Val = "16" };
            });
        }
        blank.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.ParagraphProperties!.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(new FontSize { Val = "64" });
        });
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()), "OfficeIMO-Portable-Regular");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(expected, Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ZeroMinimumLineSpacingUsesNaturalFontHeight(bool nativeDoc) {
        using WordDocument source = WordDocument.Create();
        var paragraph = source.AddParagraph("A\nB");
        paragraph.Edit(p => {
            foreach (Run run in p.Descendants<Run>())
                (run.RunProperties ??= new RunProperties()).FontSize = new FontSize { Val = "16" };
        });
        paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Points(0));
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        Assert.Equal(0, document.Paragraphs[0].NativeLineSpacingValue);
        Assert.Equal(WordLineSpacingRule.AtLeast, document.Paragraphs[0].NativeLineSpacingRule);
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()), "OfficeIMO-Portable-Regular");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(8D, Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Theory]
    [InlineData(false, false, false, 52D)]
    [InlineData(false, false, true, 40D)]
    [InlineData(false, true, false, 52D)]
    [InlineData(false, true, true, 40D)]
    [InlineData(true, false, false, 52D)]
    [InlineData(true, false, true, 40D)]
    [InlineData(true, true, false, 52D)]
    [InlineData(true, true, true, 40D)]
    public void SaveAsPdf_PreservesFormattedBlankLines(bool nativeDoc, bool table, bool exact, double expected) {
        using WordDocument source = WordDocument.Create();
        WordParagraph paragraph = table ? source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0] : source.AddParagraph();
        SetExplicitSpacingBlankLineRuns(paragraph, "A", "B", exact ? OfficeLineSpacingRule.Exact : OfficeLineSpacingRule.AtLeast);
        string original = WordPartXml.Document(source).OuterXml;
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()), "OfficeIMO-Portable-Regular");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(original, WordPartXml.Document(source).OuterXml);
        Assert.Equal(1, pdf.NumberOfPages);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(expected, Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Fact]
    public void SaveAsPdf_ListItemsPreserveDistinctExactAndMinimumSpacingRules() {
        using WordDocument source = WordDocument.Create();
        var list = source.AddList(WordListStyle.Bulleted);
        foreach (var (first, last, rule) in new[] { ("A", "B", OfficeLineSpacingRule.Exact), ("C", "D", OfficeLineSpacingRule.AtLeast) }) {
            var paragraph = list.AddItem(string.Empty);
            SetExplicitSpacingBlankLineRuns(paragraph, first, last, rule);
        }
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).Concat(new[] { 0x2022 }).ToArray()), "OfficeIMO-Portable-Regular");
        using var pdf = PdfPigDocument.Open(source.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        double Y(string marker) => Assert.Single(letters, letter => letter.Value == marker).StartBaseLine.Y;
        Assert.Equal(40D, Y("A") - Y("B"), 3);
        Assert.Equal(52D, Y("C") - Y("D"), 3);
    }

    [Theory]
    [InlineData(false, "body", OfficeLineSpacingRule.Multiple, 8D)]
    [InlineData(true, "body", OfficeLineSpacingRule.Multiple, 8D)]
    [InlineData(false, "table", OfficeLineSpacingRule.Multiple, 8D)]
    [InlineData(true, "table", OfficeLineSpacingRule.Multiple, 8D)]
    [InlineData(false, "columns", OfficeLineSpacingRule.Multiple, 8D)]
    [InlineData(true, "columns", OfficeLineSpacingRule.Multiple, 8D)]
    [InlineData(false, "body", OfficeLineSpacingRule.Exact, 14D)]
    [InlineData(true, "body", OfficeLineSpacingRule.Exact, 14D)]
    [InlineData(false, "table", OfficeLineSpacingRule.Exact, 14D)]
    [InlineData(true, "table", OfficeLineSpacingRule.Exact, 14D)]
    [InlineData(false, "columns", OfficeLineSpacingRule.Exact, 14D)]
    [InlineData(true, "columns", OfficeLineSpacingRule.Exact, 14D)]
    [InlineData(false, "body", OfficeLineSpacingRule.AtLeast, 20D)]
    [InlineData(true, "body", OfficeLineSpacingRule.AtLeast, 20D)]
    [InlineData(false, "table", OfficeLineSpacingRule.AtLeast, 20D)]
    [InlineData(true, "table", OfficeLineSpacingRule.AtLeast, 20D)]
    [InlineData(false, "columns", OfficeLineSpacingRule.AtLeast, 20D)]
    [InlineData(true, "columns", OfficeLineSpacingRule.AtLeast, 20D)]
    public void SaveAsPdf_SmallFontParagraphsKeepTheirLineSpacingUnits(bool nativeDoc, string route, OfficeLineSpacingRule rule, double expected) {
        using WordDocument source = WordDocument.Create();
        WordParagraph paragraph;
        if (route == "table") {
            paragraph = source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = "A\nB\nC";
        } else {
            paragraph = source.AddParagraph("A\nB\nC");
            if (route == "columns") source.Sections[0].ColumnCount = 2;
        }
        paragraph.Edit(p => {
            foreach (Run run in p.Descendants<Run>()) {
                (run.RunProperties ??= new RunProperties()).FontSize = new FontSize { Val = "16" };
                run.RunProperties.RunFonts = new RunFonts { Ascii = "Arial", HighAnsi = "Arial" };
            }
        });
        paragraph.LineSpacing = (rule) switch { global::OfficeIMO.OfficeLineSpacingRule.Exact => global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(rule == OfficeLineSpacingRule.Multiple ? 240 : (int)(expected * 20)) * 635))), global::OfficeIMO.OfficeLineSpacingRule.AtLeast => global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Emus(checked((long)(rule == OfficeLineSpacingRule.Multiple ? 240 : (int)(expected * 20)) * 635))), _ => global::OfficeIMO.OfficeLineSpacing.Multiple((rule == OfficeLineSpacingRule.Multiple ? 240 : (int)(expected * 20)) / 240D) };
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        string original = WordPartXml.Document(source).OuterXml;
        using WordDocument document = WordDocument.Load(new MemoryStream(nativeDoc ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()), "OfficeIMO-Portable-Regular");
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(original, WordPartXml.Document(source).OuterXml);
        Assert.Equal(1, pdf.NumberOfPages);
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value is "A" or "B" or "C").ToArray();
        Assert.Equal("ABC", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(expected, letters[0].StartBaseLine.Y - letters[1].StartBaseLine.Y, 3);
        Assert.Equal(expected, letters[1].StartBaseLine.Y - letters[2].StartBaseLine.Y, 3);
    }

    private static void SetExplicitSpacingBlankLineRuns(WordParagraph paragraph, string first, string last, OfficeLineSpacingRule rule) {
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.Append(
                new Run(new RunProperties(new FontSize { Val = "16" }), new Text(first), new Break()),
                new Run(new RunProperties(new FontSize { Val = "64" }), new Break()),
                new Run(new RunProperties(new FontSize { Val = "16" }), new Text(last)));
        });
        paragraph.LineSpacing = (rule) switch { global::OfficeIMO.OfficeLineSpacingRule.Exact => global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), global::OfficeIMO.OfficeLineSpacingRule.AtLeast => global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Points(20)), _ => global::OfficeIMO.OfficeLineSpacing.Multiple((20) / 12D) };
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
    }
}
