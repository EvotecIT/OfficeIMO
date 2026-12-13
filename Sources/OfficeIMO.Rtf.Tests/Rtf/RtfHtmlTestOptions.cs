using OfficeIMO.Html;

namespace OfficeIMO.Tests.Rtf;

internal static class RtfHtmlTestOptions {
    internal static RtfHtmlExportOptions CreateFragment() => new() { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } };

    internal static RtfHtmlExportOptions CreateRoundTripFragment() {
        RtfHtmlExportOptions options = RtfHtmlExportOptions.CreateRoundTripProfile();
        options.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
        return options;
    }
}
