using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfKerningTests {
    [Theory]
    [InlineData(false, 100, 0)]
    [InlineData(true, 100, 0)]
    [InlineData(false, 150, 20)]
    [InlineData(true, 150, 20)]
    public void DecimalTabsAlignTheSeparatorAfterKerning(bool inTable, int characterScale, int spacingTwips) {
        using WordDocument document = WordDocument.Create();
        document.Settings.DecimalSymbol = ".";
        WordTableCell? cell = inTable ? document.AddTable(1, 1).Rows[0].Cells[0] : null;
        foreach (string text in new[] { "\t1.", "\t." }) {
            WordParagraph paragraph = cell == null ? document.AddParagraph(text) : cell.AddParagraph(text);
            paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            paragraph.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(1D);
            paragraph.CharacterScale = characterScale;
            paragraph.Edit(p => p.Descendants<Run>().Last().RunProperties!.Spacing = new Spacing { Val = spacingTwips });
            paragraph.AddTabStop(OfficeLength.Points(100), WordTabAlignment.Decimal);
        }

        byte[] bytes = document.ToPdf(ConversionOptions(
            FontOptions(ManagedTextShapingTestAssets.CreateFontWithPairPositioning('1', '.', includeSpace: true)))).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        if (Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_OUTPUT") is { Length: > 0 } output) {
            Directory.CreateDirectory(output);
            File.WriteAllBytes(Path.Combine(output, $"decimal-kerning-{inTable}-{characterScale}-{spacingTwips}.pdf"), bytes);
        }
        using var pdf = PdfPigDocument.Open(bytes);
        Letter[] separators = pdf.GetPage(1).Letters.Where(letter => letter.Value == ".").ToArray();
        Assert.Equal(2, separators.Length);
        Assert.Equal(separators[0].StartBaseLine.X, separators[1].StartBaseLine.X, 3);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("cell")]
    [InlineData("header")]
    [InlineData("footer")]
    [InlineData("link")]
    public void KerningThresholdAndExplicitDisableReachEveryTextStory(string route) {
        AssertAdvance(Render(route, "direct", 1D), 4.6D);
        AssertAdvance(Render(route, "direct", 10D), 4.6D);
        AssertAdvance(Render(route, "direct", 10.5D), 5D);
        AssertAdvance(Render(route, "direct", 0D), 5D);
        AssertAdvance(Render(route, "none", null), 5D);
    }

    [Theory]
    [InlineData("document", 4.6D)]
    [InlineData("paragraph", 5D)]
    [InlineData("character", 4.6D)]
    [InlineData("direct", 5D)]
    [InlineData("conditional", 4.6D)]
    public void KerningInheritsThroughStylesAndRespectsExplicitOverrides(string level, double advance) {
        AssertAdvance(Render(level == "conditional" ? "cell" : "body", level, 0D), advance);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("cell")]
    [InlineData("header")]
    public void AdjacentRunsRetainDifferentKerningSettings(string route) {
        Letter[] letters = Render(route, "direct", 1D, mixed: true);
        Assert.Equal("AVAV", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(4.6D, letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 3);
        Assert.Equal(5D, letters[3].StartBaseLine.X - letters[2].StartBaseLine.X, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExplicitKerningAndSourceLigaturesReachManagedShaping(bool managedProvider) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("fi");
        paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        paragraph.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(1D);
        paragraph.Edit(p => p.Descendants<Run>().Single().RunProperties!.Append(
            new DocumentFormat.OpenXml.Office2010.Word.Ligatures { Val = DocumentFormat.OpenXml.Office2010.Word.LigaturesValues.Standard }));
        WordPartXml.EditSettings(document, settings => settings
            .GetFirstChild<Compatibility>()!.Append(new CompatibilitySetting {
                Name = new DocumentFormat.OpenXml.EnumValue<CompatSettingNameValues> { InnerText = "enableOpenTypeFeatures" },
                Uri = "http://schemas.microsoft.com/office/word", Val = "1"
            }));
        PdfCreateOptions options = FontOptions(ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn"));
        if (managedProvider) options.UseManagedTextShaping();
        using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(options)).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Letter ligature = Assert.Single(pdf.GetPage(1).Letters);
        Assert.Equal("fi", ligature.Value);
        Assert.Equal(5D, ligature.Width, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CompatibleCellRunMergingRetainsExplicitOpenTypeFeatures(bool ligatures) {
        Letter[] reference = RenderCompatibleCellRuns(split: false, ligatures);
        Letter[] split = RenderCompatibleCellRuns(split: true, ligatures);
        if (ligatures) {
            Letter referenceLigature = Assert.Single(reference);
            Assert.Equal("fi", referenceLigature.Value);
            Assert.Equal(5D, referenceLigature.Width, 3);
        } else {
            AssertAdvance(reference, 4.6D);
        }

        Assert.Equal(reference.Length, split.Length);
        for (int index = 0; index < reference.Length; index++) {
            Assert.Equal(reference[index].Value, split[index].Value);
            Assert.Equal(reference[index].StartBaseLine.X, split[index].StartBaseLine.X, 3);
            Assert.Equal(reference[index].StartBaseLine.Y, split[index].StartBaseLine.Y, 3);
            Assert.Equal(reference[index].Width, split[index].Width, 3);
        }
    }

    private static Letter[] RenderCompatibleCellRuns(bool split, bool ligatures) {
        using WordDocument source = WordDocument.Create();
        WordTable table = source.AddTable(1, 1);
        table.Edit(t => t.TableProperties!.TableStyle = null);
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Edit(p => p.RemoveAllChildren<Run>());
        string text = ligatures ? "fi" : "AV";
        var properties = new RunProperties(new RunFonts {
            Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName
        }, new Kern { Val = 2U }, new FontSize { Val = "20" });
        properties.Append(new DocumentFormat.OpenXml.Office2010.Word.Ligatures {
            Val = DocumentFormat.OpenXml.Office2010.Word.LigaturesValues.Standard
        });
        foreach (string fragment in split ? text.Select(character => character.ToString()) : new[] { text })
            paragraph.Edit(p => p.Append(new Run(properties.CloneNode(true), new Text(fragment))));
        WordPartXml.EditSettings(source, settings => settings
            .GetFirstChild<Compatibility>()!.Append(new CompatibilitySetting {
                Name = new DocumentFormat.OpenXml.EnumValue<CompatSettingNameValues> { InnerText = "enableOpenTypeFeatures" },
                Uri = "http://schemas.microsoft.com/office/word", Val = "1"
            }));
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        PdfCreateOptions options = FontOptions(ligatures
            ? ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn")
            : ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V'));
        options.UseManagedTextShaping();
        using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(options)).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return Assert.Single(pdf.GetPages()).Letters.ToArray();
    }

    // Word kerns the glyph before a word space against the space ("A " in Times New Roman and Arial),
    // so the gap between two words is the space advance plus that pair. The test pair shortens the
    // first glyph's advance by 20 units and the second (the space) by 40, at 10 pt per 1000 units.
    [Theory]
    [InlineData(1D, 9.4D)]
    [InlineData(0D, 10D)]
    public void PairKerningAppliesAcrossAWordSpace(double threshold, double expected) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("A A");
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        paragraph.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(threshold);

        using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(
            FontOptions(ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', ' ')))).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

        Letter[] letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
        Assert.Equal(2, letters.Length);
        Assert.Equal(expected, letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 3);
    }

    // Word kerns a space only when its run has the words' font and size; a colour change does not
    // matter. The test pair shortens 'A' by 20 units and the space by 40 at 10 pt per 1000 units.
    [Theory]
    [InlineData("color", 0.6D)]
    [InlineData("size", 0D)]
    public void PairKerningAcrossASpaceNeedsTheSpaceInTheWordsFormatting(string separator, double kerning) {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', ' ');
        double Gap(double threshold) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            foreach (string text in new[] { "A", " ", "A" }) {
                WordParagraph run = paragraph.AddText(text);
                run.FontFamily = ManagedTextShapingTestAssets.FamilyName;
                run.FontSize = global::OfficeIMO.OfficeLength.Points(text == " " && separator == "size" ? 12 : 10);
                if (text == " " && separator == "color") run.Color = global::OfficeIMO.OfficeColor.Parse("ff0000");
                run.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(threshold);
            }
            using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(FontOptions(font)))
                .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            Letter[] letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
            return letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
        }

        Assert.Equal(kerning, Gap(0D) - Gap(1D), 3);
    }

    // A word space inside a superscript run kerns with its neighbours like any other space in one run.
    [Fact]
    public void PairKerningAppliesAcrossASpaceInsideASuperscriptRun() {
        byte[] font = ManagedTextShapingTestAssets.WithScriptMetrics(ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', ' ', withOs2: true),
            subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);
        double Gap(double threshold) {
            using WordDocument document = WordDocument.Create();
            WordParagraph run = document.AddParagraph().AddText("A A");
            run.FontFamily = ManagedTextShapingTestAssets.FamilyName;
            run.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            run.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(threshold);
            run.Superscript();
            using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(FontOptions(font)))
                .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            Letter[] letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
            return letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
        }

        // The 6pt script text takes the 20 and 40 unit pair as 0.36pt.
        Assert.Equal(0.36D, Gap(0D) - Gap(1D), 3);
    }

    // Word kerns a pair inside one script position but not between superscript and subscript text,
    // even when both take the same script size.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PairKerningStaysWithinOneScriptPosition(bool sameScript) {
        byte[] font = ManagedTextShapingTestAssets.WithScriptMetrics(ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V', withOs2: true),
            subscriptSize: 600, subscriptOffset: 50, superscriptSize: 600, superscriptOffset: 300);
        double Span(double threshold) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            foreach (string text in new[] { "A", "V", "A" }) {
                WordParagraph run = paragraph.AddText(text);
                run.FontFamily = ManagedTextShapingTestAssets.FamilyName;
                run.FontSize = global::OfficeIMO.OfficeLength.Points(10);
                run.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(threshold);
                if (text == "V" && !sameScript) run.Subscript(); else run.Superscript();
            }
            using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(FontOptions(font)))
                .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            Letter[] letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
            return letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
        }

        double kerning = Span(0D) - Span(1D);
        if (sameScript) Assert.True(kerning > 0.1D, $"Superscript pair kerning was {kerning}.");
        else Assert.Equal(0D, kerning, 3);
    }

    // The following word is shaped on its own, so a pair value on its first glyph reaches the
    // line through the gap: here the space loses 20 units and the 'A' after it 40, at 10 pt.
    [Fact]
    public void PairKerningAcrossASpaceKeepsTheFollowingGlyphsAdjustment() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithPairPositioning(' ', 'A');
        double Span(double threshold) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("A AA");
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
            paragraph.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(threshold);
            using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(FontOptions(font)))
                .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            Letter[] letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
            Assert.Equal(3, letters.Length);
            return letters[2].StartBaseLine.X - letters[0].StartBaseLine.X;
        }

        Assert.Equal(0.6D, Span(0D) - Span(1D), 3);
    }

    private static void AssertAdvance(Letter[] letters, double expected) {
        Assert.Equal("AV", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(letters[0].StartBaseLine.Y, letters[1].StartBaseLine.Y, 3);
        Assert.Equal(expected, letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 3);
    }

    private static Letter[] Render(string route, string level, double? threshold, bool mixed = false) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            styles.DocDefaults = new DocDefaults(new RunPropertiesDefault(new RunPropertiesBaseStyle(new RunFonts {
                Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName
            }, new FontSize { Val = "20" })));
            // Table styles are added before the table exists, so the table reads them when it is created.
            if (level == "conditional") {
                styles.Append(new Style(new TableStyleProperties(new RunPropertiesBaseStyle(new Kern { Val = 2U })) {
                    Type = TableStyleOverrideValues.FirstRow
                }) { Type = StyleValues.Table, StyleId = "KernedHeader" });
            }
        });
        WordTable? table = null;
        WordParagraph paragraph;
        if (route == "cell") {
            table = document.AddTable(1, 1);
            table.Edit(t => t.TableProperties!.TableStyle = null);
            paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = "AV";
        } else if (route is "header" or "footer") {
            // The pair-positioning font contains only A/V; keep filler text
            // in a complete font while the running story exercises kerning.
            document.AddParagraph("Body").FontFamily = "Arial";
            WordHeaderFooter story = route == "header" ? document.PageSetup.Header : document.PageSetup.Footer;
            paragraph = story.AddParagraph("AV");
        } else {
            paragraph = document.AddParagraph(route == "link" ? string.Empty : "AV");
            if (route == "link") paragraph = paragraph.AddHyperLink("AV", new Uri("https://example.com/")).Paragraph;
        }
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        // This hierarchy independently tests a threshold inherited from document
        // defaults, a based-on paragraph style, a character style, and a direct reset.
        if (level is "document" or "paragraph" or "character" or "direct") {
            WordPartXml.EditStyles(document, styles => styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.Kern = new Kern { Val = 2U });
        }
        if (level is "paragraph" or "character") {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleRunProperties(new Kern { Val = 24U })) {
                Type = StyleValues.Paragraph, StyleId = "LargeOnly"
            }, new Style(new BasedOn { Val = "LargeOnly" }) { Type = StyleValues.Paragraph, StyleId = "DerivedLargeOnly" }));
            paragraph.StyleId("DerivedLargeOnly");
        }
        if (level == "character") {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleRunProperties(new Kern { Val = 2U })) { Type = StyleValues.Character, StyleId = "Kerned" }));
            paragraph.Edit(p => p.Descendants<Run>().Last().RunProperties!.RunStyle = new RunStyle { Val = "Kerned" });
        }
        if (level == "conditional") {
            table!.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "KernedHeader" });
            table.ConditionalFormattingFirstRow = true;
        }
        if (level == "direct") paragraph.KerningMinimumFontSize = threshold.HasValue
            ? global::OfficeIMO.OfficeLength.Points(threshold.Value) : null;
        if (mixed) {
            WordParagraph following = paragraph.AddText("AV");
            following.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            following.FontFamily = ManagedTextShapingTestAssets.FamilyName;
            following.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(0D);
        }
        using var pdf = PdfPigDocument.Open(document.ToPdf(ConversionOptions(
            FontOptions(ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V')))).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return pdf.GetPage(1).Letters.Where(letter => letter.Value is "A" or "V").ToArray();
    }

    private static PdfCreateOptions FontOptions(byte[] font) {
        var options = new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10D) };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
        return options;
    }

    private static WordPdfExportOptions ConversionOptions(PdfCreateOptions options) => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
    };
}
