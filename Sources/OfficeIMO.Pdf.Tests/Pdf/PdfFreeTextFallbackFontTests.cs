using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfFreeTextFallbackFontTests {
    // U+0378 is an unassigned code point, so no font shows it.
    private const string Drawable = "Ωμέγα Привет";
    private const string Undrawable = "U+0378";

    [Fact]
    public void FreeTextWithoutAnAppearanceIsDrawnWithEmbeddedFontsAndReportsWhatNoFontShows() {
        if (!HasGreekAndCyrillicFont()) return;
        byte[] source = BuildFreeTextPdf(Drawable + " \u0378");

        PdfAnnotationEditResult flattened = PdfDocument.Load(source).Annotations.Flatten();
        string text = PdfReadDocument.Open(flattened.Bytes).ExtractText();
        PdfPageRenderResult rendered = Assert.Single(PdfPageImageRenderer.RenderPages(source));
        OfficeRasterImage image = OfficeRasterImageDecoder.Decode(rendered.Bytes!);

        Assert.Contains(Drawable, text, StringComparison.Ordinal);
        Assert.Contains(Undrawable, Assert.Single(flattened.TextDiagnostics).Message, StringComparison.Ordinal);
        Assert.True(CountInk(image) > 100, "The annotation text was not drawn.");
        Assert.Contains(rendered.CapabilityDiagnostics, diagnostic =>
            diagnostic.Code == PdfRenderCapabilities.AnnotationTextId && diagnostic.Subject!.Contains(Undrawable, StringComparison.Ordinal));
    }

    [Fact]
    public void AnAddedFreeTextAnnotationCarriesTheFontsItsTextNeeds() {
        if (!HasGreekAndCyrillicFont()) return;
        PdfAnnotationEditResult added = PdfDocument.Load(BuildFreeTextPdf("plain")).Annotations.Add(new PdfAnnotationCreateOptions {
            Subtype = "FreeText", PageNumber = 1, Rectangle = new[] { 10D, 10D, 190D, 40D }, Contents = Drawable
        });

        // Flattening moves the stored appearance onto the page, so the text can only come from it.
        byte[] flattened = PdfDocument.Load(added.Bytes).Annotations.Flatten().Bytes;

        Assert.Empty(added.TextDiagnostics);
        Assert.Contains(Drawable, PdfReadDocument.Open(flattened).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void StyledRightToLeftTextIsOrderedAcrossTheWholeLine() {
        if (!HasFont("\u05D0\u05D1")) return;
        byte[] source = BuildFreeTextPdf("a\u05D0\u05D1", "<body><p>a&#x5D0;<b>&#x5D1;</b></p></body>");

        IReadOnlyList<PdfTextSpan> spans = PdfReadDocument.Open(PdfDocument.Load(source).Annotations.Flatten().Bytes).Pages[0].GetTextSpans();

        double X(string text) => Assert.Single(spans, span => span.Text.Contains(text, StringComparison.Ordinal)).X;
        Assert.True(X("a") < X("\u05D1") && X("\u05D1") < X("\u05D0"), string.Join("; ", spans.Select(span => span.Text + " " + span.X)));
    }

    [Fact]
    public void BracketsInStyledRightToLeftTextFaceTheTextTheyEnclose() {
        if (!HasFont("\u05D0\u05D1")) return;
        byte[] source = BuildFreeTextPdf("\u05D0(\u05D1)", "<body><p>&#x5D0;<b>(</b>&#x5D1;<b>)</b></p></body>");

        IReadOnlyList<PdfTextSpan> spans = PdfReadDocument.Open(PdfDocument.Load(source).Annotations.Flatten().Bytes).Pages[0].GetTextSpans();

        // Seen from left to right: ( bet ) alef.
        Assert.Equal("(\u05D1)\u05D0", string.Concat(spans.OrderBy(span => span.X).Select(span => span.Text)));
    }

    [Fact]
    public void LatinWordsBesideOtherScriptsWrapInsideTheAnnotation() {
        if (!HasGreekAndCyrillicFont()) return;
        byte[] source = BuildFreeTextPdf("Ω " + string.Join(" ", Enumerable.Repeat("MMMM", 12)));

        IReadOnlyList<PdfTextSpan> spans = PdfReadDocument.Open(PdfDocument.Load(source).Annotations.Flatten().Bytes).Pages[0].GetTextSpans();

        Assert.True(spans.Where(span => span.Text.Contains("MMMM", StringComparison.Ordinal)).Select(span => Math.Round(span.Y)).Distinct().Count() > 1);
        // A space that ends a line may pass the edge.
        Assert.All(spans, span => Assert.True(span.X + span.Advance <= 194D, span.Text + " " + span.X + " " + span.Advance));
    }

    private static bool HasGreekAndCyrillicFont() => HasFont(Drawable);

    private static bool HasFont(string text) =>
        new PdfCreateOptions().TextFallbacks().EmbeddedFontFallbacks?.PlanText(text).IsFullyCovered == true;

    private static int CountInk(OfficeRasterImage image) {
        int count = 0;
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
                if (image.GetPixel(x, y) is { A: > 0, R: < 128 }) count++;
        return count;
    }

    private static byte[] BuildFreeTextPdf(string contents, string? richContents = null) {
        string hex = string.Concat(Encoding.BigEndianUnicode.GetBytes(contents).Select(static value => value.ToString("X2")));
        return Encoding.ASCII.GetBytes("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] /Annots [4 0 R] >>\nendobj\n" +
            "4 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [10 50 190 90] /DA (/Helv 14 Tf 0 g) /BS << /W 0 >> /Contents <FEFF" +
            hex + ">" + (richContents == null ? string.Empty : " /RC (" + richContents + ")") + " >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
    }
}
