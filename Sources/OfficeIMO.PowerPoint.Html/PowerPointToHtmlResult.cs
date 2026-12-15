using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.PowerPoint.Html;

/// <summary>PowerPoint HTML output and visual snapshot diagnostics from one conversion.</summary>
internal sealed class PowerPointToHtmlResult : HtmlConversionResult<string> {
    internal PowerPointToHtmlResult(
        string value,
        IEnumerable<OfficeDiagnostic> imageDiagnostics,
        IEnumerable<HtmlDiagnostic> conversionDiagnostics)
        : base(value) {
        ArgumentNullException.ThrowIfNull(imageDiagnostics);
        ArgumentNullException.ThrowIfNull(conversionDiagnostics);
        ImageDiagnostics = Array.AsReadOnly(imageDiagnostics.ToArray());
        AddDiagnostics(ImageDiagnostics.Select(ToHtmlDiagnostic));
        AddDiagnostics(conversionDiagnostics);
    }

    /// <summary>Visual snapshot diagnostics captured while rendering positioned review HTML.</summary>
    public IReadOnlyList<OfficeDiagnostic> ImageDiagnostics { get; }

    /// <summary>True when the visual snapshot reported an approximation or unsupported feature.</summary>
    public bool HasImageDiagnostics => ImageDiagnostics.Count > 0;

    private static HtmlDiagnostic ToHtmlDiagnostic(OfficeDiagnostic diagnostic) {
        OfficeDiagnosticSeverity severity = diagnostic.Severity switch {
            OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
            OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
            _ => OfficeDiagnosticSeverity.Information
        };
        OfficeConversionLossKind lossKind = diagnostic.LossKind != OfficeConversionLossKind.None
            ? diagnostic.LossKind
            : diagnostic.Severity switch {
                OfficeDiagnosticSeverity.Error => OfficeConversionLossKind.Failure,
                OfficeDiagnosticSeverity.Warning => OfficeConversionLossKind.Approximation,
                _ => OfficeConversionLossKind.None
            };
        return new HtmlDiagnostic(
            "OfficeIMO.PowerPoint.Html",
            diagnostic.Code,
            diagnostic.Message,
            severity,
            diagnostic.Location,
            lossKind: lossKind);
    }
}
