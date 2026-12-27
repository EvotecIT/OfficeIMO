using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using UglyToad.PdfPig.Content;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfCrossRunKerningTests {
    [Theory]
    [InlineData("body", false)]
    [InlineData("body", true)]
    [InlineData("cell", false)]
    [InlineData("cell", true)]
    [InlineData("header", false)]
    [InlineData("header", true)]
    [InlineData("footer", false)]
    [InlineData("footer", true)]
    public void CompatibleRunBoundariesRetainTheSingleRunGlyphPositions(string route, bool differentColors) {
        Letter[] reference = Render(route, split: false, differentColors: false);
        Letter[] split = Render(route, split: true, differentColors);
        Assert.Equal("AVA", string.Concat(split.Select(letter => letter.Value)));
        for (int index = 0; index < reference.Length; index++) {
            Assert.Equal(reference[index].StartBaseLine.X, split[index].StartBaseLine.X, 3);
            Assert.Equal(reference[index].StartBaseLine.Y, split[index].StartBaseLine.Y, 3);
            if (differentColors) Assert.Equal(index % 2 == 0 ? (0.8D, 0D, 0D) : (0D, 0D, 0.8D), split[index].Color.ToRGBValues());
        }
    }

    private static Letter[] Render(string route, bool split, bool differentColors) {
        using var document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.DocDefaults =
            new DocDefaults(new RunPropertiesDefault(new RunPropertiesBaseStyle(
                new RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                new FontSize { Val = "40" }, new Kern { Val = 2 }))));
        WordParagraph paragraph = route switch {
            "cell" => document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0],
            "header" => document.PageSetup.Header.AddParagraph(),
            "footer" => document.PageSetup.Footer.AddParagraph(),
            _ => document.AddParagraph()
        };
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            int index = 0;
            foreach (string text in split ? new[] { "A", "V", "A" } : new[] { "AVA" }) {
                var properties = new RunProperties(
                    new RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                    new FontSize { Val = "40" }, new Kern { Val = 2 });
                if (differentColors) properties.Color = new Color { Val = index % 2 == 0 ? "CC0000" : "0000CC" };
                p.Append(new Run(properties, new Text(text)));
                index++;
            }
        });
        if (route is "header" or "footer") document.AddParagraph("Body").FontFamily = "Courier";
        var options = new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(20D) };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (options).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return pdf.GetPage(1).Letters.Where(letter => letter.Value is "A" or "V").ToArray();
    }

    // Word does not kern the letters beside an optional hyphen that stays hidden, in one run or between runs.
    [Theory]
    [InlineData("A\u00ADV", null)]
    [InlineData("A\u00AD", "V")]
    [InlineData("A", "\u00ADV")]
    public void LettersBesideAHiddenOptionalHyphenAreNotKerned(string first, string? second) {
        double Advance(bool kerned, params string?[] texts) {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.Edit(p => {
                p.RemoveAllChildren<Run>();
                foreach (string text in texts.OfType<string>()) {
                    var run = new Run(new RunProperties(
                        new RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                        new Kern { Val = kerned ? 2U : 0U }, new FontSize { Val = "40" }));
                    foreach (char character in text)
                        run.Append(character == '\u00AD' ? new SoftHyphen() : new Text(character.ToString()));
                    p.Append(run);
                }
            });
            var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
                ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V')));
            byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            using var pdf = PdfPigDocument.Open(bytes);
            Letter[] letters = pdf.GetPage(1).Letters.Where(letter => letter.Value is "A" or "V").ToArray();
            Assert.Equal("AV", PdfReadDocument.Open(bytes).ExtractText().Trim());
            return letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
        }
        double nominal = Advance(false, "AV");
        Assert.NotEqual(nominal, Advance(true, "AV"), 1);
        Assert.Equal(nominal, Advance(true, first, second), 3);
    }

    // Without system fonts or a registered font the text is drawn with a standard font, whose U+00AD is a visible hyphen.
    [Theory]
    [InlineData("body", false)]
    [InlineData("body", true)]
    [InlineData("cell", false)]
    [InlineData("header", true)]
    [InlineData("footer", false)]
    public void OptionalHyphenInsideALineStaysHiddenInAStandardFont(string route, bool kerned) {
        using var document = WordDocument.Create();
        WordParagraph paragraph = route switch {
            "cell" => document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0],
            "header" => document.PageSetup.Header.AddParagraph(),
            "footer" => document.PageSetup.Footer.AddParagraph(),
            _ => document.AddParagraph()
        };
        paragraph.Edit(p => {
            p.RemoveAllChildren<Run>();
            p.Append(new Run(new RunProperties(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new Kern { Val = kerned ? 2U : 0U }),
                new Text("typo"), new SoftHyphen(), new Text("graphy")));
        });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Letter[] letters = pdf.GetPage(1).Letters.ToArray();
        Assert.Equal("typography", string.Concat(letters.Select(letter => letter.Value)));
        Assert.DoesNotContain('+', letters[0].FontName ?? string.Empty);
        Assert.InRange(letters[4].StartBaseLine.X - letters[3].EndBaseLine.X, -0.5D, 0.5D);
    }
}
