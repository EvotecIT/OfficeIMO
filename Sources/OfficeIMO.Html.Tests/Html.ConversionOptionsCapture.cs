using OfficeIMO.Html;
using OfficeIMO.Internal;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlConversionOptionsCaptureTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ResourceAwaitKeepsTheOriginalLossPolicyAndProtectsTheDestination(bool save) {
        var entered = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource<HtmlResolvedResource?>(TaskCreationOptions.RunContinuationsAsynchronously);
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var options = new HtmlPdfExportOptions {
            LossPolicy = OfficeLossPolicy.Fail,
            ResourceResolver = (_, _) => {
                entered.TrySetResult(true);
                return release.Task;
            },
            PdfOptions = { ResourcePolicy = new OfficeIMO.Pdf.PdfResourcePolicy { AllowRemoteResourceResolution = true } }
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<link rel='stylesheet' href='https://example.test/missing.css'><p>Retained body</p>");
        using var destination = new MemoryStream();
        destination.Write(new byte[] { 1, 2, 3 }, 0, 3);
        Task operation = save ? source.SaveAsPdfAsync(destination, options, cancellation.Token) : ConvertAndDispose();
        try {
            await entered.Task.WaitAsync(cancellation.Token);
            options.LossPolicy = OfficeLossPolicy.Report;
            release.SetResult(null);
            await Assert.ThrowsAnyAsync<OfficeConversionException>(() => operation);
            Assert.Equal(new byte[] { 1, 2, 3 }, destination.ToArray());
            Assert.True(destination.CanWrite);
        } finally { release.TrySetResult(null); }

        async Task ConvertAndDispose() {
            var converted = await source.ToPdfAsync(options, cancellation.Token);
            converted.Value.Dispose();
        }
    }
}
