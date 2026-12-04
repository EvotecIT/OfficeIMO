using System.Text;
using OfficeIMO.Opml;
using OfficeIMO.Reader.Opml;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderOpmlValidationTests {
    [Fact]
    public void OpmlReaderCanReportStrictFieldDiagnosticsWithoutDroppingOutlines() {
        byte[] source = Encoding.UTF8.GetBytes(
            "<opml version=\"2.0\"><head/><body><outline text=\"Feed\" type=\"rss\" xmlUrl=\"relative.xml\"/></body></opml>");
        var validationOptions = new OpmlValidationOptions { ValidateWebAddressesAndFlags = true };
        OfficeDocumentReader strict = new OfficeDocumentReaderBuilder()
            .AddOpmlHandler(new ReaderOpmlOptions { ValidationOptions = validationOptions }).Build();
        OfficeDocumentReader compatible = new OfficeDocumentReaderBuilder().AddOpmlHandler().Build();

        validationOptions.ValidateWebAddressesAndFlags = false;
        OfficeDocumentReadResult strictResult = strict.ReadDocument(source, "subscriptions.opml");

        Assert.Equal("Feed", Assert.Single(strictResult.Chunks).Text);
        Assert.Contains(strictResult.Diagnostics, diagnostic => diagnostic.Code == "OPML015" &&
            diagnostic.Severity == OfficeDocumentDiagnosticSeverity.Error);
        Assert.DoesNotContain(compatible.ReadDocument(source, "subscriptions.opml").Diagnostics,
            diagnostic => diagnostic.Code == "OPML015");
    }
}
