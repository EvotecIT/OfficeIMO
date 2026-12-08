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
        options.FontFamily(new PdfEmbeddedFontFamily("Span Family", File.ReadAllBytes(fontPath!)));
        byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Embedded")).ToBytes();

        PdfReadDocument document = PdfReadDocument.Open(bytes);
        PdfTextSpan span = Assert.Single(document.Pages[0].GetTextSpans(), candidate => candidate.Text.Trim().Length > 0);
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        GC.WaitForPendingFinalizers();

        Assert.False(string.IsNullOrEmpty(span.DrawingFontFamily));
        GC.KeepAlive(document);
    }

    [Fact]
    public void ReturnedSpanListIsNotChangedByLaterReads() {
        byte[] bytes = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page"))
            .ToBytes();

        PdfReadDocument document = PdfReadDocument.Open(bytes);
        IReadOnlyList<PdfTextSpan> first = document.Pages[0].GetTextSpans();
        string firstText = string.Concat(first.Select(static span => span.Text));
        IReadOnlyList<PdfTextSpan> second = document.Pages[1].GetTextSpans();
        IReadOnlyList<PdfTextSpan> firstAgain = document.Pages[0].GetTextSpans();

        Assert.Equal("First page", firstText.Trim());
        Assert.Equal(firstText, string.Concat(first.Select(static span => span.Text)));
        Assert.Equal("Second page", string.Concat(second.Select(static span => span.Text)).Trim());
        Assert.NotSame(first, firstAgain);
        Assert.Equal(firstText, string.Concat(firstAgain.Select(static span => span.Text)));
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (PdfTextSpan Span, WeakReference Objects) ReadSpanFromEmbeddedFont() {
        string? fontPath = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(fontPath);
        var options = new PdfCreateOptions();
        options.FontFamily(new PdfEmbeddedFontFamily("Span Family", File.ReadAllBytes(fontPath!)));
        byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Embedded")).ToBytes();

        PdfReadDocument document = PdfReadDocument.Open(bytes);
        PdfTextSpan span = Assert.Single(document.Pages[0].GetTextSpans(), candidate => candidate.Text.Trim().Length > 0);
        return (span, new WeakReference(document.Objects));
    }
}
