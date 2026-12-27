using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public sealed class WordPdfUncoveredSpaceTests {
    // Neither the generated document font nor its fallback has U+3000 or the thin space.
    [Theory]
    [InlineData("body")]
    [InlineData("list")]
    [InlineData("cell")]
    [InlineData("header")]
    [InlineData("footer")]
    public void ASpaceNoFontCoversKeepsItsWidthInEveryStory(string route) {
        using var document = WordDocument.Create();
        const string text = "Al\u3000Be\u2009Ga";
        WordParagraph paragraph = route switch {
            "cell" => document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0],
            "header" => document.PageSetup.Header.AddParagraph(),
            "footer" => document.PageSetup.Footer.AddParagraph(),
            "list" => document.AddList(WordListStyle.Bulleted).AddItem(string.Empty),
            _ => document.AddParagraph()
        };
        WordParagraph run = paragraph.AddText(text);
        run.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        run.FontSize = OfficeLength.Points(20);
        if (route is "header" or "footer") document.AddParagraph("Body").FontFamily = "Courier";
        var options = new PdfCreateOptions();
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true, "AlBeGa".Select(character => (int)character).ToArray())));
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Ideograph", ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x4E2D))
        }));

        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = options.With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(bytes);
        Letter[] letters = pdf.GetPage(1).Letters.ToArray();
        int start = string.Concat(letters.Select(letter => letter.Value)).IndexOf(text, StringComparison.Ordinal);
        Assert.True(start >= 0, "The spaces stay in the text.");
        Assert.Equal(20D, letters[start + 3].StartBaseLine.X - letters[start + 1].EndBaseLine.X, 1);
        Assert.Equal(4D, letters[start + 6].StartBaseLine.X - letters[start + 4].EndBaseLine.X, 1);
    }

    // Word gives East Asian fonts more line spacing, which a line of nothing but such spaces keeps. A font that is only
    // a fallback does not get that spacing, so neither do its spaces.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ALineOfSpacesNoFontCoversKeepsTheHeightOfItsFont(bool isFallback) {
        Assert.Equal(FollowingBaseline(isFallback, 0x3000), FollowingBaseline(isFallback), 2);

        static double FollowingBaseline(bool isFallback, params int[] spaces) {
            using var document = WordDocument.Create();
            foreach (string text in new[] { "\u3000\u3000", "Next" }) {
                WordParagraph run = document.AddParagraph().AddText(text);
                run.FontFamily = ManagedTextShapingTestAssets.FamilyName;
                run.FontSize = OfficeLength.Points(20);
            }
            var options = new PdfCreateOptions();
            byte[] font = ManagedTextShapingTestAssets.CreateEastAsianFontWithLineBoxMetrics(800, -200, 0, 200,
                "Next".Select(character => (int)character).Concat(spaces).ToArray());
            if (!isFallback) options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
            options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
                isFallback ? new PdfEmbeddedFontFallbackCandidate(ManagedTextShapingTestAssets.FamilyName, font)
                    : new PdfEmbeddedFontFallbackCandidate("Ideograph", ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x4E2D))
            }));
            byte[] bytes = document.ToPdf(new WordPdfExportOptions {
                IncludePageNumbers = false,
                PdfOptions = options.With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
            }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            using var pdf = PdfPigDocument.Open(bytes);
            return pdf.GetPage(1).Letters.First(letter => letter.Value == "N").StartBaseLine.Y;
        }
    }

    // Word draws a space that the font lacks at the height of that font, whatever other fonts are installed.
    [Fact]
    public void AnInstalledFontThatHasTheSpaceDoesNotChangeTheLineHeight() {
        Assert.Equal(FollowingBaseline(0x2002), FollowingBaseline(), 2);

        static double FollowingBaseline(params int[] spaces) {
            using var document = WordDocument.Create();
            foreach (string text in new[] { "Al\u2002Be", "Next" }) {
                WordParagraph run = document.AddParagraph().AddText(text);
                run.FontFamily = ManagedTextShapingTestAssets.FamilyName;
                run.FontSize = OfficeLength.Points(20);
            }
            var options = new PdfCreateOptions();
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
                ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true, "AlBeNxt".Select(character => (int)character).Concat(spaces).ToArray())));
            byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            using var pdf = PdfPigDocument.Open(bytes);
            return pdf.GetPage(1).Letters.First(letter => letter.Value == "N").StartBaseLine.Y;
        }
    }

    // Two fonts with the same name inside, in sections that share a page, with no or one place left for a named font.
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void SpacesNoFontCoversDoNotUseUpTheNamedFonts(int free) {
        var options = new PdfCreateOptions();
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies - free; index++) {
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Font " + index, ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(
                true, "AlBe".Append((char)('a' + index % 2)).Distinct().Select(character => (int)character).ToArray())));
        }
        using var document = WordDocument.Create();
        AddText("Font 0");
        WordSection section = document.AddSection(WordSectionBreakType.Continuous);
        section.ColumnCount = 2;
        AddText("Font 1");

        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = options.With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(1, pdf.NumberOfPages);
        Letter[] letters = pdf.GetPage(1).Letters.ToArray();
        int[] spaces = Enumerable.Range(0, letters.Length).Where(index => letters[index].Value == "\u3000").ToArray();
        Assert.Equal(2, spaces.Length);
        Assert.All(spaces, index => Assert.Equal(20D, letters[index + 1].StartBaseLine.X - letters[index - 1].EndBaseLine.X, 1));

        void AddText(string family) {
            WordParagraph run = document.AddParagraph().AddText("Al\u3000Be");
            run.FontFamily = family;
            run.FontSize = OfficeLength.Points(20);
        }
    }
}
