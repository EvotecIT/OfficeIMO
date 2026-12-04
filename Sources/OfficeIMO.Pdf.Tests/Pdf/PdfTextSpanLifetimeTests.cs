using OfficeIMO.Pdf;
using System.Runtime.CompilerServices;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTextSpanLifetimeTests {
    [Fact]
    public void RetainedTextSpanDoesNotKeepTheDocumentObjectsAlive() {
        (PdfTextSpan Span, WeakReference Objects) retained = ReadSpanFromEmbeddedFont();
        for (int attempt = 0; attempt < 10 && retained.Objects.IsAlive; attempt++) {
            GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
            GC.WaitForPendingFinalizers();
        }

        Assert.False(retained.Objects.IsAlive);
        Assert.Equal("Embedded", retained.Span.Text.Trim());
    }

    [Fact]
    public void TextSpanReadsTheDrawingFamilyWhileItsDocumentIsOpen() {
        string? fontPath = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(fontPath);
        var options = new PdfCreateOptions();
        options.UseFontFamily(new PdfEmbeddedFontFamily("Span Family", File.ReadAllBytes(fontPath!)));
        byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Embedded")).ToBytes();

        PdfReadDocument document = PdfReadDocument.Open(bytes);
        PdfTextSpan span = Assert.Single(document.Pages[0].GetTextSpans(), candidate => candidate.Text.Trim().Length > 0);
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        GC.WaitForPendingFinalizers();

        Assert.False(string.IsNullOrEmpty(span.DrawingFontFamily));
        GC.KeepAlive(document);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (PdfTextSpan Span, WeakReference Objects) ReadSpanFromEmbeddedFont() {
        string? fontPath = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(fontPath);
        var options = new PdfCreateOptions();
        options.UseFontFamily(new PdfEmbeddedFontFamily("Span Family", File.ReadAllBytes(fontPath!)));
        byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Embedded")).ToBytes();

        PdfReadDocument document = PdfReadDocument.Open(bytes);
        PdfTextSpan span = Assert.Single(document.Pages[0].GetTextSpans(), candidate => candidate.Text.Trim().Length > 0);
        return (span, new WeakReference(document.Objects));
    }
}
