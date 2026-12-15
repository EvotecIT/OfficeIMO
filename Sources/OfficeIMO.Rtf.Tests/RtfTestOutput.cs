using OfficeIMO.Rtf;

namespace OfficeIMO.Tests;

/// <summary>Captures the normalization report that <see cref="RtfDocument.ToRtf"/> delivers through <c>OnReport</c>.</summary>
internal static class RtfTestOutput {
    internal static RtfConversionResult<string> ToRtfResult(this RtfDocument document, RtfSaveOptions? options = null) {
        RtfConversionReport? report = null;
        options ??= new RtfSaveOptions();
        options.OnReport = delivered => report = (RtfConversionReport)delivered;
        string value = document.ToRtf(options);
        return new RtfConversionResult<string>(value, report!);
    }
}
