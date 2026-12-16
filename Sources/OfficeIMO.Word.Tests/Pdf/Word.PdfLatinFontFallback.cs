using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfLatinFontFallbackTests {
    [Theory]
    [InlineData("body", false)]
    [InlineData("header", false)]
    [InlineData("footer", false)]
    [InlineData("body", true)]
    [InlineData("header", true)]
    [InlineData("footer", true)]
    public void DocumentDefaultsTryHighAnsiBeforeApplicationFont(string story, bool themed) {
        using WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = "Courier New";
        WordPartXml.EditTheme(document, theme => {
            theme.ThemeElements!.FontScheme!.MajorFont!.LatinFont!.Typeface = "OfficeIMO Unavailable Font";
            theme.ThemeElements.FontScheme.MinorFont!.LatinFont!.Typeface = "Times New Roman";
        });
        WordPartXml.EditStyles(document, styles => styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts = new RunFonts {
            Ascii = "OfficeIMO Unavailable Font", HighAnsi = themed ? "Arial" : "Times New Roman",
            AsciiTheme = themed ? ThemeFontValues.MajorAscii : null,
            HighAnsiTheme = themed ? ThemeFontValues.MinorHighAnsi : null
        });
        AddStoryText(document, story);
        string original = WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml;
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Fallback");
        Assert.All(word.Letters, letter => Assert.Contains("Times", letter.FontName, StringComparison.OrdinalIgnoreCase));
        Assert.Equal(original, WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("header")]
    [InlineData("footer")]
    public void SuppliedNonstandardHighAnsiFontIsRegisteredAfterUnavailableAscii(string story) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = AddStoryText(document, story);
        paragraph.EditRun(r => r.RunProperties = new RunProperties(new RunFonts {
            Ascii = "OfficeIMO Unavailable Font", HighAnsi = ManagedTextShapingTestAssets.FamilyName
        }));
        var options = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Fallback");
        Assert.All(word.Letters, letter => Assert.Contains("OfficeIMO", letter.FontName, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("paragraph")]
    [InlineData("character")]
    [InlineData("table")]
    [InlineData("conditional")]
    public void StyleHighAnsiFallbackRetainsSuppliedFont(string layer) {
        using WordDocument document = WordDocument.Create();
        var fonts = new RunFonts { Ascii = "OfficeIMO Unavailable Font", HighAnsi = ManagedTextShapingTestAssets.FamilyName };
        var style = new Style(new StyleName { Val = "Fallback style" }) {
            StyleId = "FallbackStyle", Type = layer is "table" or "conditional" ? StyleValues.Table :
                layer == "character" ? StyleValues.Character : StyleValues.Paragraph
        };
        if (layer == "conditional") style.Append(new TableStyleProperties(new RunPropertiesBaseStyle(fonts)) { Type = TableStyleOverrideValues.FirstRow });
        else style.StyleRunProperties = new StyleRunProperties(fonts);
        WordPartXml.EditStyles(document, styles => styles.Append(style));
        WordParagraph paragraph;
        if (layer is "table" or "conditional") {
            WordTable table = document.AddTable(1, 1);
            table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "FallbackStyle" });
            table.ConditionalFormattingFirstRow = true;
            paragraph = table.Rows[0].Cells[0].Paragraphs[0]; paragraph.Text = "Fallback";
        } else {
            paragraph = document.AddParagraph("Fallback");
            if (layer == "character") paragraph.EditRun(r => r.RunProperties = new RunProperties(new RunStyle { Val = "FallbackStyle" }));
            else paragraph.StyleId("FallbackStyle");
        }
        var options = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains("OfficeIMO", letter.FontName, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false, "Times")]
    [InlineData(true, "Courier")]
    public void RegistrationRetainsFirstUsableSourceAndFinalDocumentFallback(bool unavailable, string expected) {
        using WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = "Courier New";
        WordParagraph paragraph = document.AddParagraph("Fallback");
        paragraph.EditRun(r => r.RunProperties = new RunProperties(new RunFonts {
            Ascii = unavailable ? "OfficeIMO Unavailable Font" : "Times New Roman",
            HighAnsi = unavailable ? "OfficeIMO Other Unavailable Font" : ManagedTextShapingTestAssets.FamilyName
        }));
        var options = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.FontFamily = "Courier New"; configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains(expected, letter.FontName, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void BlankParagraphHighAnsiFallbackUsesSuppliedLineMetrics() {
        using WordDocument document = WordDocument.Create();
        var first = document.AddParagraph("A");
        var blank = document.AddParagraph();
        var last = document.AddParagraph("B");
        foreach (WordParagraph paragraph in new[] { first, blank, last }) {
            paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Points(20));
            paragraph.LineSpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.Edit(p => {
                foreach (Run run in p.Descendants<Run>())
                    (run.RunProperties ??= new RunProperties()).FontSize = new FontSize { Val = "16" };
            });
        }
        blank.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.ParagraphProperties!.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(
                new RunFonts { Ascii = "OfficeIMO Unavailable Font", HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                new FontSize { Val = "64" });
        });
        var options = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(1200, -300, 0, 300, Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(68D, Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Theory]
    [InlineData("paragraph", false)]
    [InlineData("character", false)]
    [InlineData("table", false)]
    [InlineData("conditional", false)]
    [InlineData("cell", false)]
    [InlineData("paragraph", true)]
    [InlineData("character", true)]
    [InlineData("table", true)]
    [InlineData("conditional", true)]
    [InlineData("cell", true)]
    public void PartialStyleDeclarationsInheritTheOtherLatinSlot(string layer, bool baseAscii) {
        using WordDocument document = WordDocument.Create();
        var inherited = new RunFonts { Ascii = baseAscii ? "Times New Roman" : null,
            HighAnsi = baseAscii ? null : ManagedTextShapingTestAssets.FamilyName };
        var declared = new RunFonts { Ascii = baseAscii ? null : "OfficeIMO Unavailable Font",
            HighAnsi = baseAscii ? ManagedTextShapingTestAssets.FamilyName : null };
        var type = layer is "table" or "conditional" or "cell" ? StyleValues.Table :
            layer == "character" ? StyleValues.Character : StyleValues.Paragraph;
        var parent = new Style(new StyleName { Val = "Parent" }) { StyleId = "FallbackParent", Type = type };
        var child = new Style(new StyleName { Val = "Child" }, new BasedOn { Val = "FallbackParent" }) {
            StyleId = "FallbackChild", Type = type
        };
        if (layer == "conditional") {
            parent.Append(new TableStyleProperties(new RunPropertiesBaseStyle(inherited)) { Type = TableStyleOverrideValues.FirstRow });
            child.Append(new TableStyleProperties(new RunPropertiesBaseStyle(declared)) { Type = TableStyleOverrideValues.FirstRow });
        } else {
            parent.StyleRunProperties = new StyleRunProperties(inherited);
            if (layer == "cell") child.Append(new TableStyleProperties(new RunPropertiesBaseStyle(declared)) { Type = TableStyleOverrideValues.FirstRow });
            else child.StyleRunProperties = new StyleRunProperties(declared);
        }
        WordPartXml.EditStyles(document, styles => styles.Append(parent, child));
        if (type == StyleValues.Table) {
            WordTable table = document.AddTable(1, 1);
            table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "FallbackChild" });
            table.ConditionalFormattingFirstRow = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Fallback";
        } else {
            WordParagraph paragraph = document.AddParagraph("Fallback");
            if (type == StyleValues.Character) paragraph.EditRun(r => r.RunProperties = new RunProperties(new RunStyle { Val = "FallbackChild" }));
            else paragraph.StyleId("FallbackChild");
        }
        var options = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains(baseAscii ? "Times" : "OfficeIMO", letter.FontName, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false, 11D)]
    [InlineData(true, 22D)]
    public void ExplicitPdfDefaultControlsVisibleAndBlankParagraphLineMetrics(bool blank, double expectedAdvance) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.DocDefaults!
            .RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts = new RunFonts {
                Ascii = "OfficeIMO Unavailable Font", HighAnsi = "Times New Roman"
            });
        document.AddParagraph("A");
        if (blank) document.AddParagraph();
        document.AddParagraph("B");
        foreach (WordParagraph paragraph in document.Paragraphs) {
            paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple((240) / 240D);
            paragraph.LineSpacingBefore = global::OfficeIMO.OfficeLength.Zero; paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        var options = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        options.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(800, -200, 0, 200, Enumerable.Range(32, 95).ToArray()),
            ManagedTextShapingTestAssets.FamilyName);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.All(letters, letter => Assert.Contains("OfficeIMO", letter.FontName, StringComparison.Ordinal));
        Assert.Equal(expectedAdvance, Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    private static WordParagraph AddStoryText(WordDocument document, string story) {
        if (story == "body") return document.AddParagraph("Fallback");
        document.AddParagraph("Body"); _ = document.PageSetup.Header;
        return (story == "footer" ? (WordHeaderFooter)document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) : document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default)).AddParagraph("Fallback");
    }
}
