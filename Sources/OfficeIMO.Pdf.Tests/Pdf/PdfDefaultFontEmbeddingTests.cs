using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public class PdfDefaultFontEmbeddingTests {
    private static bool HasInstalledDefaultSansFont() =>
        PdfCreateOptions.EnumerateDefaultFontFamilyCandidates(PdfStandardFont.Helvetica)
            .Any(family => PdfEmbeddedFontFamily.TryFromSystem(family, out _));

    private static PdfDocument CreateStyledDocument(PdfCreateOptions? options = null) {
        return PdfDocument.Create(options).Compose(c => c.Page(page => page.Content(content => content
            .H1("Quarterly review")
            .Paragraph(p => { p.AddText("Regular, "); p.AddText("bold").Bold(); p.AddText(" and "); p.AddText("italic").Italic(); p.AddText(" text."); }))));
    }

    [Fact]
    public void DefaultNativeOutputEmbedsTheThemeFontWithBoldAndItalicFaces() {
        if (!HasInstalledDefaultSansFont()) return;
        byte[] bytes = CreateStyledDocument(new PdfCreateOptions { EmbedDefaultFonts = true }).ToBytes();
        string pdf = PdfEncoding.Latin1GetString(bytes);

        Assert.DoesNotContain("/BaseFont /Helvetica", pdf);
        Assert.Contains("/FontFile2", pdf);
        using var document = PdfPigDocument.Open(bytes);
        var fonts = document.GetPages().SelectMany(page => page.Letters).Select(letter => letter.FontName!).Distinct().ToArray();
        Assert.Contains(fonts, name => name.Contains("Bold", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(fonts, name => name.Contains("Italic", StringComparison.OrdinalIgnoreCase) || name.Contains("Oblique", StringComparison.OrdinalIgnoreCase));
        Assert.All(fonts, name => Assert.Matches("^[A-Z]{6}\\+", name));
    }

    [Fact]
    public void BoardroomHeadingsUseTheirOwnFamilyAndBodyKeepsItsFont() {
        var options = new PdfCreateOptions { Theme = OfficeTheme.Boardroom, EmbedDefaultFonts = true };
        PdfHeadingStyle heading = PdfTheme.FromOfficeTheme(OfficeTheme.Boardroom).HeadingStyles!.Level1!;
        Assert.Equal(OfficeTheme.Boardroom.Fonts.Heading.Family, heading.FontFamily);
        Assert.Equal(PdfStandardFont.TimesRoman, heading.Font);
        options.ApplyDefaultFontEmbedding();
        if (!options.HasNamedFontFamily(heading.FontFamily) || !HasInstalledDefaultSansFont()) return;

        using PdfDocument document = PdfDocument.Create(options).Compose(composition => composition.Content(content =>
            content.Title("Executive").H1("Quarterly review").Paragraph(p => p.AddText("Regular, body text."))));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var words = pdf.GetPage(1).GetWords().ToArray();
        string headingFont = Assert.Single(words, word => word.Text == "Quarterly").Letters[0].FontName!;
        string bodyFont = Assert.Single(words, word => word.Text == "Regular,").Letters[0].FontName!;
        string titleFont = Assert.Single(words, word => word.Text == "Executive").Letters[0].FontName!;

        Assert.NotEqual(headingFont.Split('+').Last(), bodyFont.Split('+').Last());
        Assert.Contains(options.NamedFontFamilies.Values, family => headingFont.Contains(
            family.FamilyName.Replace(" ", string.Empty), StringComparison.OrdinalIgnoreCase) && titleFont.Contains(
            family.FamilyName.Replace(" ", string.Empty), StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void OptingOutWritesStandardFontsWithoutDiagnostics() {
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { EmbedDefaultFonts = false }.ReportDiagnosticsTo(report);
        byte[] bytes = CreateStyledDocument(options).ToBytes();
        string pdf = PdfEncoding.Latin1GetString(bytes);

        Assert.Contains("/BaseFont /Helvetica", pdf);
        Assert.DoesNotContain("/FontFile2", pdf);
        Assert.DoesNotContain(report.Warnings, w => w.Code == OfficeIMO.OfficeDiagnosticCodes.FontNotEmbedded);
        Assert.False(options.Clone().EmbedDefaultFonts);
    }

    [Fact]
    public void StandardFontEuroPreservesTextAndReportsUnqualifiedPaintBounds() {
        var report = new PdfConversionReport();
        using PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false }
            .ReportDiagnosticsTo(report, "Euro bounds"));
        document.AddParagraph("Total €12");
        document.AddTable(new[] { new[] { "Cost" }, new[] { "€12" } });

        using var pdf = PdfPigDocument.Open(document.ToBytes(options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(2, Regex.Matches(pdf.GetPage(1).Text, "€12").Count);
        Assert.Contains(report.Warnings, warning => warning.LossKind == OfficeIMO.OfficeConversionLossKind.Unassessed &&
            warning.Code.EndsWith("paint-bounds-unmeasured", StringComparison.Ordinal));
    }

    [Fact]
    public void SectionsShareOneEmbeddedSubsetPerFace() {
        if (!HasInstalledDefaultSansFont()) return;
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = true });
        for (int index = 0; index < 4; index++) {
            int section = index;
            document.Page(page => page.Content(content => content.H2("Section " + section).Paragraph("Body text for section " + section)));
        }
        byte[] bytes = document.ToBytes();
        string pdf = PdfEncoding.Latin1GetString(bytes);
        // Subsets carry only the glyphs the sections painted, not the whole installed face.
        Assert.True(bytes.Length < 100_000, "Generated PDF is " + bytes.Length + " bytes.");

        string[] baseFonts = Regex.Matches(pdf, @"/Type /Font\s+/Subtype /Type0\s+/BaseFont /([A-Z]{6}\+[^\s/]+)")
            .Cast<Match>().Select(match => match.Groups[1].Value).ToArray();
        Assert.NotEmpty(baseFonts);
        string[] faces = baseFonts.Select(name => name.Substring(7)).ToArray();
        Assert.Equal(faces.Distinct().Count(), faces.Length);
    }

    [Fact]
    public void UnusedFontProgramsContributeNoGlyphsWhenSectionsMergeUsage() {
        string path = Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf");
        if (!File.Exists(path)) return;
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(File.ReadAllBytes(path), null);
        Assert.NotEmpty(program.GetGlyphToUnicodeMappings());
        Assert.Empty(program.GetUsedGlyphToUnicodeMappings());
        Assert.True(program.TryGetGlyphId('A', out int glyphId));
        program.RecordGlyphUsage(glyphId, "A");
        Assert.Single(program.GetUsedGlyphToUnicodeMappings());
    }

    [Fact]
    public void FallbackSetsKeepTheirSlotsWhenDefaultFontsAreEmbedded() {
        if (!HasInstalledDefaultSansFont()) return;
        var fallbacks = new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("Emoji Fallback",
                ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 0x1F600)) },
            new[] { PdfStandardFont.TimesRoman });
        var options = new PdfCreateOptions { EmbedDefaultFonts = true }.RegisterEmbeddedFontFallbacks(fallbacks);
        byte[] bytes = PdfDocument.Create(options).Compose(c => c.Page(page => page.Content(content => content
            .Paragraph(p => p.AddText("Plain text"))
            .Paragraph(p => p.AddText("A\U0001F600B"))))).ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        Assert.Contains("Plain text", extracted, StringComparison.Ordinal);
        Assert.Contains("A\U0001F600B", extracted, StringComparison.Ordinal);
        Assert.Contains("Emoji", PdfEncoding.Latin1GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void ExplicitlyRegisteredFontsAreNotReplaced() {
        string path = Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf");
        if (!File.Exists(path)) return;
        var options = new PdfCreateOptions().FontFamily("Carlito", path);
        byte[] bytes = CreateStyledDocument(options).ToBytes();
        using var document = PdfPigDocument.Open(bytes);
        Assert.All(document.GetPages().SelectMany(page => page.Letters), letter => Assert.Contains("Carlito", letter.FontName));
    }

    [Fact]
    public void OnlyCharactersTheDefaultFontLacksComeFromAnotherFont() {
        bool hasFallback = new PdfCreateOptions().UseTextFallbacks(PdfTextFallbackFeatures.Default,
            Array.Empty<PdfStandardFont>(), allowSystemFontEmbedding: true, requiredText: "山田").EmbeddedFontFallbacksSnapshot != null;
        if (!HasInstalledDefaultSansFont() || !hasFallback) return;
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = true });
        document.Paragraph(p => p.AddText("Poznań \u221212 山 text"));
        Assert.Empty(document.AnalyzeTextEncoding());
        Assert.NotEmpty(document.ToBytes());

        // Text added after an output can need another character.
        document.Paragraph(p => p.AddText("later 田"));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        string body = letters[0].FontName!;
        Assert.Equal("Poznań\u221212山textlater田", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(new[] { "山", "田" }, letters.Where(letter => letter.FontName != body).Select(letter => letter.Value));
    }

    [Fact]
    public void CharactersTheDefaultFontLacksFailWhenFallbacksAreOff() {
        var document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = true, TextFallbacks = PdfTextFallbackFeatures.None });
        document.Paragraph(p => p.AddText("A\U000F1234"));
        Assert.Throws<PdfTextEncodingPreflightException>(() => document.ToBytes());
    }

    [Fact]
    public void ASpaceTheDefaultFontLacksKeepsItsWidthWithoutAnotherVisibleFont() {
        if (!HasInstalledDefaultSansFont()) return;
        var document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = true });
        document.Paragraph(p => p.AddText("A\u3000B\u2009C"));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("A\u3000B\u2009C", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Single(letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).Select(letter => letter.FontName).Distinct());

        document.Paragraph(p => p.AddText("\u3000\U000F1234"));
        Assert.Throws<PdfTextEncodingPreflightException>(() => document.ToBytes());
    }

    [Fact]
    public void ATableCellKeepsASpaceTheDefaultFontLacks() {
        if (!HasInstalledDefaultSansFont()) return;
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = true }).Table(new[] { new[] { "A\u3000B" } });
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal("A\u3000B", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
    }

    [Fact]
    public void AFormValueReportsASpaceThatItsFontLacks() {
        if (!HasInstalledDefaultSansFont()) return;
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = true }).TextField("Name", value: "A\u3000B");
        document.Paragraph(p => p.AddText("A\u3000B"));
        Assert.Equal("Name", Assert.Single(document.AnalyzeTextEncoding()).FieldName);
    }

    [Fact]
    public void APageWithItsOwnFallbackFontsDoesNotChangeSpacesOnAnotherPage() {
        PdfEmbeddedFontFallbackSet? fallbacks = new PdfCreateOptions().UseTextFallbacks(PdfTextFallbackFeatures.Default,
            Array.Empty<PdfStandardFont>(), allowSystemFontEmbedding: true, requiredText: "\u5C71").EmbeddedFontFallbacksSnapshot;
        if (!HasInstalledDefaultSansFont() || fallbacks is null) return;
        PdfDocument document = PdfDocument.Create(pdf => pdf
            .Page(page => page.Content(content => content.Paragraph("A\u3000B")))
            .Page(page => page.RegisterEmbeddedFontFallbacks(fallbacks).Content(content => content.Paragraph("Other page"))), new PdfCreateOptions { EmbedDefaultFonts = true });
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal("A\u3000B", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
    }
}
