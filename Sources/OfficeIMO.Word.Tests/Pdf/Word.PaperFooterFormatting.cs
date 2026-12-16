using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPaperFooterFormattingTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void PageFieldsUseSourceRunTypographyBeforeOrAfterInsertion(bool styleFirst, bool total) {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        document.PageSetup.DifferentFirstPage = false;
        document.PageSetup.DifferentOddAndEvenPages = false;
        WordParagraph footer = document.PageSetup.Footer.AddParagraph("Report footer ");
        if (styleFirst) Style(footer);
        footer.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = total, Separator = " / " });
        if (!styleFirst) Style(footer);
        document.AddParagraph("First page");
        document.AddPageBreak();
        document.AddParagraph("Second page");

        using var serialized = new MemoryStream();
        document.Save(serialized);
        serialized.Position = 0;
        using WordDocument reopened = WordDocument.Load(serialized);
        var runs = reopened.PageSetup.Footer.Xml().Descendants<Run>().Where(run => run.Elements<Text>().Any()).ToArray();
        Assert.Equal(total ? 4 : 2, runs.Length);
        foreach (Run run in runs) {
            Assert.Equal("17", run.RunProperties?.FontSize?.Val?.Value);
            Assert.Equal("506070", run.RunProperties?.Color?.Val?.Value);
            Assert.Equal("Arial", run.RunProperties?.RunFonts?.Ascii?.Value);
        }
        byte[] bytes = reopened.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();
        string? proof = Environment.GetEnvironmentVariable("OFFICEIMO_PAPER_PROOF_DIR");
        if (!string.IsNullOrWhiteSpace(proof)) {
            Directory.CreateDirectory(proof);
            string name = "footer-" + styleFirst + "-" + total;
            File.WriteAllBytes(Path.Combine(proof, name + ".pdf"), bytes);
            File.WriteAllBytes(Path.Combine(proof, name + ".docx"), serialized.ToArray());
        }
        PdfReadDocument pdf = PdfReadDocument.Open(bytes, new PdfLoadOptions { IncludeArtifactText = true });
        Assert.Equal(2, pdf.Pages.Count);
        for (int index = 0; index < 2; index++) {
            PdfTextSpan[] spans = pdf.Pages[index].GetTextSpans().Where(span => span.Y < 75 && !string.IsNullOrWhiteSpace(span.Text)).ToArray();
            Assert.True(spans.Length > 0, string.Join(" | ", pdf.Pages[index].GetTextSpans().Select(span => $"{span.Text} @ {span.X},{span.Y} ({span.FontSize})")));
            Assert.Equal("Report footer " + (index + 1) + (total ? " / 2" : ""), string.Concat(spans.Select(span => span.Text)).TrimEnd());
            foreach (PdfTextSpan span in spans) {
                Assert.Equal(8.5D, span.FontSize);
                Assert.Equal("506070", span.Color?.ToRgbHex());
            }
        }
    }

    [Fact]
    public void PageNumberFormattingDoesNotRestyleAnIndependentRun() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Source ");
        WordParagraph independent = paragraph.AddText("Independent ");
        independent.FontSize = global::OfficeIMO.OfficeLength.Points(16);
        independent.Color = OfficeColor.Parse("AA0000");
        paragraph.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
        Style(paragraph);
        Assert.Equal(16, independent.FontSize?.ToPoints());
        Assert.Equal(OfficeColor.Parse("AA0000"), independent.Color);
        Assert.All(paragraph.Xml().Elements<SimpleField>().SelectMany(field => field.Elements<Run>()),
            run => Assert.Equal("17", run.RunProperties?.FontSize?.Val?.Value));
        paragraph.FontSize = null;
        paragraph.Color = null;
        Assert.All(paragraph.Xml().Elements<SimpleField>().SelectMany(field => field.Elements<Run>()), run => {
            Assert.Null(run.RunProperties?.FontSize);
            Assert.Null(run.RunProperties?.Color);
        });
    }

    [Fact]
    public void PaperPageChromeUsesTheGenericFieldTypographyContract() {
        using WordDocument document = WordDocument.Create();
        new WordPaperStyle { FontFamily = "Arial", Muted = OfficeColor.FromRgb(0x50, 0x60, 0x70) }.AddPageChrome(document, "Title", "Product", "Scope");
        document.AddParagraph("Body");
        using var serialized = new MemoryStream();
        document.Save(serialized);
        serialized.Position = 0;
        using WordDocument reopened = WordDocument.Load(serialized);
        foreach (WordFooter footer in new[] { reopened.PageSetup.Footer, reopened.PageSetup.EvenPageFooter }) {
            Assert.All(footer.Xml().Descendants<Run>(), run => {
                Assert.Equal("16", run.RunProperties?.FontSize?.Val?.Value);
                Assert.Equal("506070", run.RunProperties?.Color?.Val?.Value);
            });
        }
    }

    private static void Style(WordParagraph paragraph) {
        paragraph.FontFamily = "Arial";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(8.5D);
        paragraph.Color = OfficeColor.Parse("506070");
    }
}
