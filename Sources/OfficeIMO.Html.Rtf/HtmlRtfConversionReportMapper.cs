namespace OfficeIMO.Html;

internal static class HtmlRtfConversionReportMapper {
    public static void Add(RtfConversionReport report, HtmlRtfConversionDiagnostic diagnostic) {
        OfficeDiagnosticSeverity severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error
            ? OfficeDiagnosticSeverity.Error
            : diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                ? OfficeDiagnosticSeverity.Warning
                : OfficeDiagnosticSeverity.Information;
        report.Add(
            severity,
            diagnostic.Code,
            diagnostic.Message,
            diagnostic.Action,
            sourcePath: diagnostic.Source,
            feature: diagnostic.Source,
            detail: diagnostic.Detail);
    }

    public static void Add(HtmlDiagnosticReport report, HtmlRtfConversionDiagnostic diagnostic) {
        OfficeDiagnosticSeverity severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error
            ? OfficeDiagnosticSeverity.Error
            : diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                ? OfficeDiagnosticSeverity.Warning
                : OfficeDiagnosticSeverity.Information;
        RtfConversionAction action = diagnostic.Action;
        OfficeConversionLossKind lossKind = diagnostic.Severity == OfficeDiagnosticSeverity.Error
            ? OfficeConversionLossKind.Failure
            : action == RtfConversionAction.Substituted || action == RtfConversionAction.Flattened
                ? OfficeConversionLossKind.Approximation
                : action == RtfConversionAction.Omitted || action == RtfConversionAction.Blocked
                    ? OfficeConversionLossKind.Omission
                    : OfficeConversionLossKind.None;
        report.Add("OfficeIMO.Html.Rtf", diagnostic.Code, diagnostic.Message, severity, diagnostic.Source, diagnostic.Detail, lossKind);
    }

}
