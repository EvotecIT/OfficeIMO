using OfficeIMO.Html;

namespace OfficeIMO.PowerPoint.Html;

public static partial class HtmlPowerPointConverterExtensions {
    private const string ImportComponentName = "OfficeIMO.PowerPoint.Html";

    private static void AddImportDiagnostic(
        HtmlToPowerPointResult result,
        string code,
        string message,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.None,
        string? source = null,
        string? detail = null) {
        result.AddImportDiagnostic(new HtmlDiagnostic(ImportComponentName, code, message, severity, source, detail, lossKind));
    }
}
