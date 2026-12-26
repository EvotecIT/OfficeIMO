using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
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
        Assert.Contains(Undrawable, Assert.Single(flattened.TextEncodingDiagnostics).Message, StringComparison.Ordinal);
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

        Assert.Empty(added.TextEncodingDiagnostics);
        Assert.Contains(Drawable, PdfReadDocument.Open(flattened).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void AFlattenedRichTextFieldKeepsLinesTheStandardFontsCannotShow() {
        if (!HasGreekAndCyrillicFont()) return;
        PdfDocument document = PdfDocument.Load(BuildRichTextFieldPdf("<body><p>plain</p><p>" + Drawable + " &#x378;</p></body>"));
        var report = new PdfConversionReport();

        document.Forms.Flatten(new PdfFormFillerOptions().ReportDiagnosticsTo(report));

        string text = PdfReadDocument.Open(document.ToBytes()).ExtractText();
        Assert.Contains("plain", text, StringComparison.Ordinal);
        Assert.Contains(Drawable, text, StringComparison.Ordinal);
        Assert.Contains(Undrawable, Assert.Single(report.Warnings).Message, StringComparison.Ordinal);
    }

    // An appearance has no page for the drawing of a gradient glyph, so it shows the filled outlines.
    [Fact]
    public void AGradientColorGlyphIsDrawnInAnAppearance() {
        PdfDocument document = PdfDocument.Load(BuildRichTextFieldPdf("<body><p>&#x1F600;</p></body>"));
        var options = new PdfFormFillerOptions().AppearanceFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Gradient emoji", ManagedTextShapingTestAssets.CreateColrV1Font(0x1F600)) }));
        var report = new PdfConversionReport();

        document.Forms.Flatten(options.ReportDiagnosticsTo(report));

        OfficeRasterImage image = OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(document.ToBytes(), 1, 1D));
        Assert.Empty(report.Warnings);
        Assert.True(CountRed(image) > 10, "The red layer was not drawn.");
        Assert.True(CountMixed(image) > 10, "The gradient layer was not drawn in the mean of red and blue.");
    }

    [Fact]
    public void FlatteningDuringOtherOperationsReportsWhatNoFontShows() {
        byte[] source = BuildFreeTextPdf("plain \u0378 \u0378");
        byte[] withCleanFirstPage = PdfPageImporter.AppendPages(BuildFreeTextPdf("clean"), source);

        PdfDocument flattened = PdfDocument.Load(source);
        flattened.FlattenVisualAnnotations();
        PdfDocument imported = PdfDocument.Load(BuildFreeTextPdf("target"));
        imported.Pages.Append(source, OfficePageSelector.From(1), new PdfPageImportOptions { FlattenVisualAnnotations = true });
        PdfDocument importedClean = PdfDocument.Load(BuildFreeTextPdf("target"));
        importedClean.Pages.Append(withCleanFirstPage, OfficePageSelector.From(1), new PdfPageImportOptions { FlattenVisualAnnotations = true });
        PdfMergeReport? merge = null;
        PdfDocument.Load(source).Append(PdfDocument.Load(source),
            new PdfMergeOptions { FlattenVisualAnnotations = true, OnReport = value => merge = value });

        Assert.Contains(Undrawable, Assert.Single(flattened.Pipeline.Steps.Last().Diagnostics), StringComparison.Ordinal);
        Assert.Contains(Undrawable, Assert.Single(imported.Pipeline.Steps.Last().Diagnostics), StringComparison.Ordinal);
        Assert.Empty(importedClean.Pipeline.Steps.Last().Diagnostics);
        PdfMergeDecision decision = Assert.Single(merge!.Decisions, item => item.Structure == "SourceAnnotations");
        Assert.Contains(Undrawable, decision.Action, StringComparison.Ordinal);
        Assert.Equal(4, decision.DroppedCount);
    }

    [Fact]
    public void OnlyCharactersMissingFromVisibleLinesAreCounted() {
        // The box holds two lines, so the third one is cut off whatever font it needs.
        byte[] source = BuildFreeTextPdf("plain \u0378\nplain\nplain \u0378");
        PdfMergeReport? merge = null;

        PdfDocument.Load(BuildFreeTextPdf("target")).Append(PdfDocument.Load(source),
            new PdfMergeOptions { FlattenVisualAnnotations = true, OnReport = value => merge = value });

        Assert.Equal(1, Assert.Single(merge!.Decisions, item => item.Structure == "SourceAnnotations").DroppedCount);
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

    private static int CountRed(OfficeRasterImage image) => Count(image, color => color is { A: 255, R: > 200, G: < 60, B: < 60 });

    private static int CountMixed(OfficeRasterImage image) => Count(image, color => color is { A: 255, R: > 90 and < 165, G: < 60, B: > 90 and < 165 });

    private static int Count(OfficeRasterImage image, Func<OfficeColor, bool> matches) {
        int count = 0;
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
                if (matches(image.GetPixel(x, y))) count++;
        return count;
    }

    private static byte[] BuildRichTextFieldPdf(string richValue) {
        string hex = string.Concat(Encoding.BigEndianUnicode.GetBytes(richValue).Select(static value => value.ToString("X2")));
        return Encoding.ASCII.GetBytes("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] /DA (/Helv 12 Tf 0 g) >> >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] /Annots [4 0 R] >>\nendobj\n" +
            "4 0 obj\n<< /Type /Annot /Subtype /Widget /FT /Tx /Ff 33558528 /T (Note) /F 4 /P 3 0 R /Rect [10 10 190 90] /V (plain) /RV <FEFF" +
            hex + "> >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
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
