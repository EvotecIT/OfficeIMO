using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfAppendTests {
    [Fact]
    public void AppendAddsPagesInOrderToTheSameDocumentAndReportsTheResult() {
        using PdfDocument first = PdfDocument.Load(PdfDocumentSourceLifetimeTests.CreateTextPdf(1));
        using PdfDocument second = PdfDocument.Load(PdfDocumentSourceLifetimeTests.CreateTextPdf(2));
        using PdfDocument third = PdfDocument.Load(PdfDocumentSourceLifetimeTests.CreateTextPdf(1));
        PdfMergeReport? report = null;

        first.Append(new[] { second }, new PdfMergeOptions { OnReport = value => report = value });

        Assert.NotNull(report);
        Assert.Equal(3, report!.OutputPageCount);
        Assert.Equal(2, report.Sources.Count);
        Assert.Equal(3, first.Pages.Count);
        string text = first.Read().Text;
        int firstMarker = text.IndexOf("Marker page 1.", StringComparison.Ordinal);
        int secondFirstMarker = text.IndexOf("Marker page 1.", firstMarker + 1, StringComparison.Ordinal);
        Assert.True(firstMarker >= 0 && secondFirstMarker > firstMarker);
        Assert.True(text.IndexOf("Marker page 2.", StringComparison.Ordinal) > secondFirstMarker);

        first.Append(third);
        first.Append(Array.Empty<PdfDocument>());
        Assert.Equal(4, first.Pages.Count);
        Assert.Equal(2, second.Pages.Count);
        Assert.Equal(1, third.Pages.Count);
    }
}
