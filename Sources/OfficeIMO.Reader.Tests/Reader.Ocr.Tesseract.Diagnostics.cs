using OfficeIMO.Ocr;
using OfficeIMO.Ocr.Process;
using OfficeIMO.Processes.Internal;
using OfficeIMO.Ocr.Tesseract;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class TesseractDiagnosticsTests {
    [Theory]
    [InlineData("Estimating resolution as 447\n", false, OfficeDiagnosticSeverity.Information)]
    [InlineData("Estimating resolution as 447\r\nEstimating resolution as 300\r\n", false, OfficeDiagnosticSeverity.Information)]
    [InlineData("Warning: Invalid resolution 0 dpi. Using 70 instead.\n", false, OfficeDiagnosticSeverity.Warning)]
    [InlineData("Estimating resolution as 447\nunknown provider warning\n", false, OfficeDiagnosticSeverity.Warning)]
    [InlineData("Estimating resolution as 447", true, OfficeDiagnosticSeverity.Warning)]
    public void OnlyCompleteKnownInformationalStderrCanPassReviewPolicy(string message, bool truncated, OfficeDiagnosticSeverity severity) {
        OcrDiagnostic diagnostic = new TesseractOcrEngine().CreateStandardErrorDiagnostic(new OfficeProcessResult {
            StandardError = message, StandardErrorTruncated = truncated
        }, "tesseract-stderr")!;
        Assert.Equal(severity, diagnostic.Severity);
        Assert.Equal(message, diagnostic.Message);
        Assert.Equal(truncated ? "true" : "false", diagnostic.Attributes["truncated"]);
        var assessment = new OcrReviewPolicy().Assess(new OcrResult {
            Text = "Invoice", Spans = new[] { new OcrTextSpan { Level = OcrTextSpanLevel.Word, Text = "Invoice", Confidence = 0.99 } },
            Diagnostics = new[] { diagnostic }
        });
        Assert.Equal(severity == OfficeDiagnosticSeverity.Information, assessment.MeetsThresholds);
    }
}
