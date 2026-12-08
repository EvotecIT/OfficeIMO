using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfAppendTests {
    [Fact]
    public void AppendMergesInOrderIntoANewDocumentAndReportsTheResult() {
        using PdfDocument first = PdfDocument.Load(PdfDocumentSourceLifetimeTests.CreateTextPdf(1));
        using PdfDocument second = PdfDocument.Load(PdfDocumentSourceLifetimeTests.CreateTextPdf(2));
        using PdfDocument third = PdfDocument.Load(PdfDocumentSourceLifetimeTests.CreateTextPdf(1));

        PdfMergeResult pair = first.AppendResult(new[] { second });
        PdfMergeResult many = first.AppendResult(new[] { second, third });
        PdfMergeResult alone = first.AppendResult(Array.Empty<PdfDocument>());
        using PdfDocument chained = first.Append(second).Append(third);

        Assert.Equal(3, pair.Report.OutputPageCount);
        Assert.Equal(2, pair.Report.Sources.Count);
        using PdfDocument merged = pair.RequireValue();
        Assert.Equal(3, merged.Pages.Count);
        string text = merged.Read().Text;
        int firstMarker = text.IndexOf("Marker page 1.", StringComparison.Ordinal);
        int secondFirstMarker = text.IndexOf("Marker page 1.", firstMarker + 1, StringComparison.Ordinal);
        Assert.True(firstMarker >= 0 && secondFirstMarker > firstMarker);
        Assert.True(text.IndexOf("Marker page 2.", StringComparison.Ordinal) > secondFirstMarker);
        Assert.Equal(4, many.Report.OutputPageCount);
        Assert.Equal(1, alone.Report.OutputPageCount);
        Assert.Equal(4, chained.Pages.Count);
        Assert.Equal(1, first.Pages.Count);
        Assert.Equal(2, second.Pages.Count);
    }
}
