using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using W14 = DocumentFormat.OpenXml.Office2010.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfLigatureTests {
    [Theory]
    [InlineData("none", "standard", true)]
    [InlineData("standard", "none", false)]
    public void ConditionalTableLigaturesOverrideInheritedTypography(string inherited, string conditional, bool enabled) {
        byte[] bytes = Render("cell", inherited, null, "15", "1", conditional: conditional);
        if (Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_OUTPUT") is { Length: > 0 } output) {
            Directory.CreateDirectory(output);
            File.WriteAllBytes(Path.Combine(output, "conditional-ligature-" + conditional + ".pdf"), bytes);
        }
        AssertLigature(bytes, enabled);
    }

    public static IEnumerable<object[]> StoryCases() {
        foreach (string story in new[] { "body", "cell", "header", "footer", "link" }) {
            foreach (string? setting in new[] { null, "none", "standard" })
                yield return new object[] { story, setting!, setting == "standard" };
        }
    }

    [Theory]
    [MemberData(nameof(StoryCases))]
    public void DocumentLigatureDefaultsAndExplicitSettingsReachTextStories(string story, string? setting, bool expectedLigature) =>
        AssertLigature(Render(story, null, setting, "15", "1"), expectedLigature);

    [Theory]
    [InlineData("standard", null, true)]
    [InlineData("standard", "none", false)]
    [InlineData("none", "standard", true)]
    [InlineData("none", null, false)]
    public void LigaturesInheritFromDocumentDefaultsAndRespectRunOverrides(string inherited, string? direct, bool expectedLigature) =>
        AssertLigature(Render("body", inherited, direct, "15", "1"), expectedLigature);

    [Theory]
    [InlineData("run", false)]
    [InlineData("run", true)]
    [InlineData("style", false)]
    [InlineData("style", true)]
    [InlineData("defaults", false)]
    [InlineData("defaults", true)]
    public void MissingLigatureValuePreservesInheritedTypography(string route, bool otherNamespace) =>
        AssertLigature(Render("body", "standard", null, "15", "1", malformedRoute: route,
            otherNamespace: otherNamespace), route != "defaults");

    [Theory]
    [InlineData(null, null, false)]
    [InlineData("14", null, false)]
    [InlineData("15", null, true)]
    [InlineData("15", "0", false)]
    [InlineData("14", "1", true)]
    public void CompatibilitySettingsControlSourceLigatures(string? mode, string? enabled, bool expectedLigature) =>
        AssertLigature(Render("body", null, "standard", mode, enabled), expectedLigature);

    [Theory]
    [InlineData("standard", "liga")]
    [InlineData("contextual", "clig")]
    [InlineData("discretional", "dlig")]
    [InlineData("historical", "hlig")]
    [InlineData("all", "dlig")]
    [InlineData("standardDiscretionalHistorical", "hlig")]
    public void LigatureCategoriesSelectTheirSourceOpenTypeFeatures(string setting, string feature) =>
        AssertLigature(Render("body", null, setting, "15", "1", feature), true);

    private static void AssertLigature(byte[] bytes, bool enabled) {
        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("fi", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(enabled ? 1 : 2, letters.Length);
        Assert.Equal(enabled ? 5D : 10D, letters.Sum(letter => letter.Width), 3);
    }

    private static byte[] Render(string story, string? inherited, string? direct, string? mode, string? enabled, string feature = "liga",
        string? malformedRoute = null, bool otherNamespace = false, string? conditional = null) {
        using WordDocument document = WordDocument.Create();
        var defaults = new W.RunPropertiesBaseStyle(new W.RunFonts {
            Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName
        }, new W.FontSize { Val = "20" });
        if (inherited != null) defaults.Append(Ligatures(inherited));
        void ApplyDefaults() => WordPartXml.EditStyles(document, styles =>
            styles.DocDefaults = new W.DocDefaults(new W.RunPropertiesDefault((W.RunPropertiesBaseStyle)defaults.CloneNode(true))));
        ApplyDefaults();
        var compatibility = new W.Compatibility();
        if (mode != null) compatibility.Append(new W.CompatibilitySetting {
            Name = W.CompatSettingNameValues.CompatibilityMode, Uri = "http://schemas.microsoft.com/office/word", Val = mode
        });
        if (enabled != null) compatibility.Append(new W.CompatibilitySetting {
            Name = new EnumValue<W.CompatSettingNameValues> { InnerText = "enableOpenTypeFeatures" },
            Uri = "http://schemas.microsoft.com/office/word", Val = enabled
        });
        WordPartXml.EditSettings(document, settings => {
            settings.GetFirstChild<W.Compatibility>()?.Remove();
            settings.Append(compatibility);
        });
        WordParagraph paragraph;
        if (story == "cell") {
            var table = document.AddTable(1, 1);
            table.Edit(t => t.TableProperties!.TableStyle = null);
            if (conditional != null) {
                WordPartXml.EditStyles(document, styles => styles.Append(new W.Style(new W.TableStyleProperties(
                    new W.RunPropertiesBaseStyle(Ligatures(conditional))) { Type = W.TableStyleOverrideValues.FirstRow }) {
                    Type = W.StyleValues.Table, StyleId = "ConditionalLigatures"
                }));
                table.Edit(t => t.TableProperties!.TableStyle = new W.TableStyle { Val = "ConditionalLigatures" });
                table.ConditionalFormattingFirstRow = true;
            }
            paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = "fi";
        } else if (story is "header" or "footer") {
            document.AddParagraph(" ");
            WordHeaderFooter runningStory = story == "header" ? document.PageSetup.Header : document.PageSetup.Footer;
            paragraph = runningStory.AddParagraph("fi");
        } else {
            paragraph = document.AddParagraph(story == "link" ? string.Empty : "fi");
            if (story == "link") paragraph = paragraph.AddHyperLink("fi", new Uri("https://example.com/")).Paragraph;
        }
        paragraph.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        if (direct != null) paragraph.Edit(p => p.Descendants<W.Run>().Last(run => run.InnerText == "fi").RunProperties!.Append(Ligatures(direct)));
        if (malformedRoute != null) {
            var element = new OpenXmlUnknownElement("w14", "ligatures", "http://schemas.microsoft.com/office/word/2010/wordml");
            if (otherNamespace) element.SetAttribute(new OpenXmlAttribute("x", "val", "urn:other", "none"));
            if (malformedRoute == "run") paragraph.Edit(p => p.Descendants<W.Run>().Last().RunProperties!.Append(element));
            else if (malformedRoute == "style") {
                WordPartXml.EditStyles(document, styles => styles.Append(new W.Style(new W.StyleName { Val = "Missing ligature value" },
                    new W.StyleRunProperties(element)) { Type = W.StyleValues.Paragraph, StyleId = "MissingLigatureValue" }));
                paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties()).ParagraphStyleId = new W.ParagraphStyleId { Val = "MissingLigatureValue" });
            } else {
                foreach (var existing in defaults.ChildElements.Where(x => x.LocalName == "ligatures").ToArray()) existing.Remove();
                defaults.Append(element);
                ApplyDefaults();
            }
        }
        var options = new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10D) };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', featureTag: feature, scriptTag: "latn")));
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Docx })));
        return loaded.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
    }

    private static W14.Ligatures Ligatures(string value) => new() {
        Val = new EnumValue<W14.LigaturesValues> { InnerText = value }
    };
}
