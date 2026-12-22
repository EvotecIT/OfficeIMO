using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string HyphenationWords =
        "internationalization characteristically extraordinarily administrative responsibilities representatives telecommunications infrastructure";

    [Fact]
    public void SaveAsPdf_HyphenatesByLanguageWithinTheDocumentLimits() {
        List<string> unlimited = HyphenatedLines(_ => { });
        Assert.Contains(unlimited, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.Equal(HyphenationWords, string.Join(" ", unlimited).Replace("- ", string.Empty));
        Assert.Contains(unlimited.Zip(unlimited.Skip(1), (first, second) => first.EndsWith("-", StringComparison.Ordinal) && second.EndsWith("-", StringComparison.Ordinal)), pair => pair);

        List<string> limited = HyphenatedLines(settings => settings.ConsecutiveHyphenLimit = 1);
        Assert.Contains(limited, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(limited.Zip(limited.Skip(1), (first, second) => first.EndsWith("-", StringComparison.Ordinal) && second.EndsWith("-", StringComparison.Ordinal)), pair => pair);

        // No line is this short of its end, so a zone as wide as the text keeps every word whole.
        Assert.DoesNotContain(HyphenatedLines(settings => settings.HyphenationZone = OfficeLength.Points(140D), mode: WordCompatibilityMode.Word2010), line => line.EndsWith("-", StringComparison.Ordinal));
        // Word 2013 and later lay a current document out with their own zone, whatever the file states.
        Assert.Equal(unlimited, HyphenatedLines(settings => settings.HyphenationZone = OfficeLength.Points(140D)));
        Assert.DoesNotContain(HyphenatedLines(settings => settings.DoNotHyphenateCaps = true, HyphenationWords.ToUpperInvariant()), line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(HyphenatedLines(_ => { }, paragraphProperties: "<w:suppressAutoHyphens/>"), line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(HyphenatedLines(settings => settings.AutoHyphenation = false), line => line.EndsWith("-", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_LeavesAndReportsTextInALanguageWithoutHyphenationPatterns() {
        List<string> lines = HyphenatedLines(_ => { }, language: "pl-PL", inspect: report =>
            Assert.Contains("pl-PL", Assert.Single(report.Diagnostics, item => item.Code == "automatic-hyphenation-unavailable").Message));
        Assert.DoesNotContain(lines, line => line.EndsWith("-", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_ContinuesAHyphenatedWordInAWiderColumnWithoutItsHyphen() {
        // The first column holds two lines, so the paragraph is wrapped again for the wider second column.
        string columns = "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"2400\" w:space=\"400\"/><w:col w:w=\"6000\"/></w:cols>";
        List<string> lines = HyphenatedLines(_ => { }, sectionProperties: columns, pageHeightTwips: 2880 + 640);
        Assert.Contains(lines, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.Equal(HyphenationWords, string.Join(" ", lines).Replace("- ", string.Empty));
    }

    private static List<string> HyphenatedLines(Action<WordSettings> configure, string text = HyphenationWords, string language = "en-US",
        string paragraphProperties = "", string sectionProperties = "", int pageHeightTwips = 15840, WordCompatibilityMode? mode = null, Action<OfficeConversionReport>? inspect = null) {
        // Text is 2400 twips (120 points) wide unless the section sets columns.
        int right = sectionProperties.Length == 0 ? 8400 : 2000;
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:pPr>" + paragraphProperties + "</w:pPr><w:r><w:rPr><w:lang w:val=\"" + language +
            "\"/></w:rPr><w:t>" + text + "</w:t></w:r></w:p>", sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"" + pageHeightTwips +
            "\"/><w:pgMar w:top=\"1440\" w:right=\"" + right + "\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" + sectionProperties);
        document.Settings.AutoHyphenation = true;
        if (mode is { } value) document.CompatibilitySettings.CompatibilityMode = value;
        configure(document.Settings);
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
        inspect?.Invoke(report);
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        return pdf.GetPages().SelectMany(page => page.GetWords().GroupBy(word => (Column: word.BoundingBox.Left > 200D && sectionProperties.Length > 0,
                Line: Math.Round(word.Letters[0].StartBaseLine.Y)))
            .OrderBy(line => line.Key.Column).ThenByDescending(line => line.Key.Line)
            .Select(line => string.Join(" ", line.OrderBy(word => word.BoundingBox.Left).Select(word => word.Text)))).ToList();
    }
}
