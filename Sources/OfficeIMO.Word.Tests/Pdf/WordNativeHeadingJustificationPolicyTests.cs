using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Letter = UglyToad.PdfPig.Content.Letter;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("WordTests")]
public sealed class WordNativeHeadingJustificationPolicyTests {
    [Theory]
    [InlineData(WordJustificationVariant.HighKashida, false)]
    [InlineData(WordJustificationVariant.MediumKashida, false)]
    [InlineData(WordJustificationVariant.LowKashida, false)]
    [InlineData(WordJustificationVariant.ThaiDistribute, false)]
    [InlineData(WordJustificationVariant.HighKashida, true)]
    [InlineData(WordJustificationVariant.MediumKashida, true)]
    [InlineData(WordJustificationVariant.LowKashida, true)]
    [InlineData(WordJustificationVariant.ThaiDistribute, true)]
    public void SaveAsPdf_HeadingOutsideWordSpacingProfileRetainsItsAlignmentFallback(
        WordJustificationVariant variant, bool inherited) {
        WordParagraphAlignment alignment = WordTextFormattingMaps.ToWord(OfficeAlignment.Justify, variant);
        List<Letter> RenderFallback(bool leftControl) {
            using WordDocument document = WordDocument.Create();
            WordParagraph target = document.AddParagraph();
            target.Style(inherited ? WordParagraphStyles.Heading3 : WordParagraphStyles.Heading1);
            target.Edit(p => p.RemoveAllChildren<W.Run>());
            WordParagraphAlignment authoredAlignment = leftControl ? WordParagraphAlignment.Left : alignment;
            if (inherited) {
                WordPartXml.EditStyles(document, styles => {
                    W.Style headingStyle = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == target.StyleId);
                    headingStyle.StyleParagraphProperties ??= new W.StyleParagraphProperties();
                    headingStyle.StyleParagraphProperties.Justification = new W.Justification { Val = authoredAlignment switch {
                        WordParagraphAlignment.Left => W.JustificationValues.Left,
                        WordParagraphAlignment.HighKashida => W.JustificationValues.HighKashida,
                        WordParagraphAlignment.MediumKashida => W.JustificationValues.MediumKashida,
                        WordParagraphAlignment.LowKashida => W.JustificationValues.LowKashida,
                        WordParagraphAlignment.ThaiDistribute => W.JustificationValues.ThaiDistribute,
                        _ => throw new ArgumentOutOfRangeException(nameof(authoredAlignment))
                    } };
                });
                target.Justification = null;
                Assert.Null(target.Justification);
            } else {
                target.Justification = authoredAlignment;
                Assert.Equal(authoredAlignment, target.Justification);
            }
            target.Edit(p => p.Append(Run("Fallback heading words")));
            Assert.Empty(document.ValidateDocument());
            string authoredDocument = WordPartXml.Document(document).OuterXml;
            string authoredStyles = WordPartXml.Styles(document).OuterXml;
            byte[] bytes = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(300D),OfficeIMO.OfficeLength.Points(300D)),
                Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
                PdfOptions = { FontFamily = "Helvetica" }
            }).ToBytes();
            Assert.Equal(authoredDocument, WordPartXml.Document(document).OuterXml);
            Assert.Equal(authoredStyles, WordPartXml.Styles(document).OuterXml);
            RetainEvidence(bytes, "heading-fallback-" + alignment + "-" + inherited + "-" + leftControl);
            using var pdf = PdfPigDocument.Open(bytes);
            List<Letter> letters = Assert.Single(pdf.GetPages()).Letters
                .Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
            Assert.Equal("Fallbackheadingwords", string.Concat(letters.Select(letter => letter.Value)));
            return letters;
        }

        List<Letter> expected = RenderFallback(leftControl: true);
        List<Letter> actual = RenderFallback(leftControl: false);
        Assert.Equal(expected.Count, actual.Count);
        for (int glyph = 0; glyph < expected.Count; glyph++) {
            Assert.Equal(expected[glyph].StartBaseLine.X, actual[glyph].StartBaseLine.X, 3);
            Assert.Equal(expected[glyph].StartBaseLine.Y, actual[glyph].StartBaseLine.Y, 3);
            Assert.Equal(expected[glyph].Width, actual[glyph].Width, 3);
        }
    }

    [Theory]
    [InlineData("both-break")]
    [InlineData("distribute-final")]
    public void SaveAsPdf_HeadingMatchesBodySourceJustificationPolicy(string scenario) {
        List<List<Letter>> natural = Render(heading: false, scenario, left: true);
        List<List<Letter>> expected = Render(heading: false, scenario, left: false);
        List<List<Letter>> actual = Render(heading: true, scenario, left: false);
        Assert.Equal(expected.Count, actual.Count);
        Assert.True(Span(expected[0]) > Span(natural[0]));
        for (int line = 0; line < expected.Count; line++) {
            Assert.Equal(string.Concat(expected[line].Select(letter => letter.Value)),
                string.Concat(actual[line].Select(letter => letter.Value)));
            for (int glyph = 0; glyph < expected[line].Count; glyph++) {
                Assert.Equal(expected[line][glyph].StartBaseLine.X - expected[line][0].StartBaseLine.X,
                    actual[line][glyph].StartBaseLine.X - actual[line][0].StartBaseLine.X, 3);
                Assert.Equal(expected[line][glyph].Width, actual[line][glyph].Width, 3);
            }
        }
    }

    private static List<List<Letter>> Render(bool heading, string scenario, bool left) {
        using WordDocument document = WordDocument.Create();
        WordParagraph target = document.AddParagraph();
        if (heading) target.Style(WordParagraphStyles.Heading1);
        target.Edit(p => {
            p.RemoveAllChildren<W.Run>();
            p.ParagraphProperties ??= new W.ParagraphProperties();
            p.ParagraphProperties.Justification = new W.Justification {
                Val = left ? W.JustificationValues.Left : scenario == "both-break"
                    ? W.JustificationValues.Both : W.JustificationValues.Distribute
            };
            p.ParagraphProperties.SpacingBetweenLines = new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "280", LineRule = W.LineSpacingRuleValues.Exact
            };
            p.Append(Run("Alpha beta gamma"));
        });
        if (scenario == "both-break") target.Edit(p => p.Append(new W.Run(new W.Break()), Run("Short final words")));
        Assert.Empty(document.ValidateDocument());
        string authored = WordPartXml.Document(document).OuterXml;
        byte[] bytes = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(300D),OfficeIMO.OfficeLength.Points(300D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes();
        Assert.Equal(authored, WordPartXml.Document(document).OuterXml);
        RetainEvidence(bytes, "heading-policy-" + scenario + "-" + (heading ? "heading" : "body") + "-" + (left ? "left" : "source"));
        using var pdf = PdfPigDocument.Open(bytes);
        return pdf.GetPages().SelectMany(page => page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2)).OrderByDescending(line => line.Key)
            .Select(line => line.OrderBy(letter => letter.StartBaseLine.X).ToList())).ToList();
    }

    private static void RetainEvidence(byte[] bytes, string label) {
        string? output = Environment.GetEnvironmentVariable("OFFICEIMO_PDF_ENGINE_PROOF_OUTPUT");
        if (string.IsNullOrWhiteSpace(output)) return;
        string directory = output!;
        Directory.CreateDirectory(directory);
        File.WriteAllBytes(Path.Combine(directory, label + "-" + Guid.NewGuid().ToString("N") + ".pdf"), bytes);
    }

    // Direct regular weight keeps heading and body glyphs identical whatever the heading style's weight.
    private static W.Run Run(string text) => new(new W.RunProperties(
        new W.RunFonts { Ascii = "Helvetica", HighAnsi = "Helvetica" }, new W.Bold { Val = false }, new W.FontSize { Val = "24" }),
        new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });
    private static double Span(IReadOnlyList<Letter> line) => line[line.Count - 1].EndBaseLine.X - line[0].StartBaseLine.X;
}
