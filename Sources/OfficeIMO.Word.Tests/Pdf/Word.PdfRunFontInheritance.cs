using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfRunFontInheritanceTests {
    [Theory]
    [InlineData("body", "document", false)]
    [InlineData("table", "document", false)]
    [InlineData("header", "document", false)]
    [InlineData("footer", "document", false)]
    [InlineData("body", "document", true)]
    [InlineData("table", "document", true)]
    [InlineData("header", "document", true)]
    [InlineData("footer", "document", true)]
    [InlineData("body", "paragraph", false)]
    [InlineData("body", "character", false)]
    [InlineData("table", "table", false)]
    [InlineData("table", "conditional", false)]
    [InlineData("body", "paragraph", true)]
    [InlineData("body", "character", true)]
    [InlineData("table", "table", true)]
    [InlineData("table", "conditional", true)]
    public void UnformattedRunUsesItsOwnInheritanceInsteadOfTheFirstRun(string story, string layer, bool named) {
        using WordDocument document = WordDocument.Create();
        string family = named && layer != "document" ? ManagedTextShapingTestAssets.FamilyName : "Times New Roman";
        document.Settings.FontFamily = layer == "document" ? family : "Courier New";
        WordTable? table = story == "table" ? document.AddTable(1, 1, WordTableStyle.TableGrid) : null;
        WordParagraph paragraph = story switch {
            "header" => document.PageSetup.Header.AddParagraph("LEADING"),
            "footer" => document.PageSetup.Footer.AddParagraph("LEADING"),
            "table" => table!.Rows[0].Cells[0].Paragraphs[0],
            _ => document.AddParagraph("LEADING")
        };
        paragraph.Text = "LEADING";
        paragraph.FontFamily = "Arial";
        WordParagraph inherited = paragraph.AddText(" INHERITED");
        paragraph.AddText(" EXPLICIT").FontFamily("Courier New");
        if (layer != "document") {
            var fonts = new RunFonts { Ascii = family, HighAnsi = family };
            var style = new Style(new StyleName { Val = "Inherited run font" }) {
                StyleId = "InheritedRunFont", Type = layer is "table" or "conditional" ? StyleValues.Table :
                    layer == "character" ? StyleValues.Character : StyleValues.Paragraph
            };
            if (layer == "conditional") style.Append(new TableStyleProperties(new RunPropertiesBaseStyle(fonts)) {
                Type = TableStyleOverrideValues.FirstRow
            });
            else style.StyleRunProperties = new StyleRunProperties(fonts);
            WordPartXml.EditStyles(document, styles => styles.Append(style));
            if (layer is "table" or "conditional") {
                table!.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = style.StyleId });
                table.ConditionalFormattingFirstRow = true;
            } else if (layer == "character") inherited.CharacterStyleId(style.StyleId!);
            else paragraph.StyleId(style.StyleId!);
        }
        var options = new PdfCreateOptions();
        if (named) {
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
                ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())));
            if (layer == "document") options.RegisterFontFamilySubstitution(family, ManagedTextShapingTestAssets.FamilyName);
        }
        string original = RunFontPartsXml(document);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (named ? options : null).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToArray();
        Assert.All(Assert.Single(words, word => word.Text == "INHERITED").Letters, letter =>
            Assert.Contains(named ? "OfficeIMO" : "Times", letter.FontName, StringComparison.OrdinalIgnoreCase));
        Assert.All(Assert.Single(words, word => word.Text == "LEADING").Letters, letter =>
            Assert.Contains("Helvetica", letter.FontName, StringComparison.OrdinalIgnoreCase));
        Assert.All(Assert.Single(words, word => word.Text == "EXPLICIT").Letters, letter =>
            Assert.Contains("Courier", letter.FontName, StringComparison.OrdinalIgnoreCase));
        Assert.Equal(original, RunFontPartsXml(document));
    }

    private static string RunFontPartsXml(WordDocument document) =>
        WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml +
        string.Concat(WordPartXml.Headers(document).Select(header => header.OuterXml)) +
        string.Concat(WordPartXml.Footers(document).Select(footer => footer.OuterXml));
}
