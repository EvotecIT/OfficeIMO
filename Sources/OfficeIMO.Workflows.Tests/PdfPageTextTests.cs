using OfficeIMO.Pdf;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Tests.Workflows;

public sealed class PdfPageTextTests {
    [Fact]
    public void FontsAreChosenByTheTextAndNotByTheirPlaceInTheList() {
        PdfEmbeddedFontFamily latin = Font("RobotoFlex.ttf"), thai = Font("NotoSansThai-Regular.ttf");
        // Every usual family is installed, and only one far down the list has Thai letters.
        PdfEmbeddedFontFamily Find(string name) => name == "Noto Sans Thai" ? thai : latin;

        Assert.Null(PdfPageText.Fonts("Page {n} – Café", Find));
        Assert.Equal(1, PdfPageText.Fonts("หน้า {n}", Find)!.EmbeddedFontFallbacks!.Candidates.Count);
        PdfCreateOptions both = PdfPageText.Fonts("Страница หน้า {n}", Find)!;
        Assert.Equal(2, both.EmbeddedFontFallbacks!.Candidates.Count);

        PdfDocument document = PdfDocument.Load(PdfDocument.Create(d => d.Content(c => c.Paragraph("Body"))).ToBytes());
        PdfPageText.AddPageNumbers(document, new PdfPageNumberOptions { Text = "Страница หน้า {n}", RenderingOptions = both });
        Assert.Contains("Страница", document.ExtractText());
    }

    [Fact]
    public void NumbersShrinkToALowPageAndKeepCountingPastTheLargestStart() {
        PdfDocument document = PdfDocument.Load(PdfDocument.Create(d => d.Content(c => c.Paragraph("First").PageBreak().Paragraph("Second"))).ToBytes());
        double height = document.GetPageLayouts()[0].VisualHeight;
        document.Pages.ApplyAttributes([PdfPageAttributeEdit.CropMargins(0D, height - 40D, 0D, 0D)]);

        double size = PdfPageText.AddPageNumbers(document, new PdfPageNumberOptions { StartNumber = int.MaxValue, FontSize = OfficeLength.Points(36D), AtTop = true });

        Assert.Equal(20D, size, 3);
        Assert.Contains("2147483648", document.ExtractText());
    }

    [Fact]
    public void PageNumbersOnSeveralLinesAreRefused() {
        var options = new PdfPageNumberOptions { Text = "Page\n{n}" };
        Assert.Contains("one line", Assert.Throws<ArgumentException>(options.Validate).Message);
    }

    private static PdfEmbeddedFontFamily Font(string file) =>
        new(Path.GetFileNameWithoutExtension(file), File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", file)));
}
