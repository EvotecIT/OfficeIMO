namespace OfficeIMO.Drawing;

/// <summary>Creates the <see cref="OfficeDiagnostic"/> findings image exporters attach to their results.</summary>
internal static class OfficeImageExportDiagnostics {
    /// <summary>
    /// Creates an image-export finding. Without an explicit <paramref name="lossKind"/>, a warning counts as an
    /// approximation and an error as a failure, so the loss controls see what the exporter reported.
    /// </summary>
    /// <param name="severity">Finding severity.</param>
    /// <param name="code">Stable code; a blank code becomes <c>ImageExportDiagnostic</c>.</param>
    /// <param name="message">Human-readable message.</param>
    /// <param name="location">Optional source location such as a cell range, page or sheet name.</param>
    /// <param name="lossKind">Fidelity impact, or null to infer it from the severity.</param>
    /// <param name="format">Optional format or stage that produced the finding.</param>
    internal static OfficeDiagnostic Create(
        OfficeDiagnosticSeverity severity,
        string code,
        string message,
        string? location = null,
        OfficeConversionLossKind? lossKind = null,
        string? format = null) =>
        new OfficeDiagnostic(
            string.IsNullOrWhiteSpace(code) ? "ImageExportDiagnostic" : code,
            severity,
            message ?? string.Empty,
            location,
            format,
            lossKind ?? InferLossKind(severity));

    /// <summary>Creates the finding for an embedded PQ or HLG picture shown in sRGB.</summary>
    internal static OfficeDiagnostic CreateHdrToneMapped(string? location) => Create(OfficeDiagnosticSeverity.Warning,
        global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, OfficeRasterDecodeInfo.HdrToneMappedMessage, location);

    /// <summary>Returns the finding with <paramref name="format"/> as its producing format when it names none.</summary>
    internal static OfficeDiagnostic WithFormat(OfficeDiagnostic diagnostic, string? format) =>
        diagnostic.Format != null || format == null
            ? diagnostic
            : new OfficeDiagnostic(diagnostic.Code, diagnostic.Severity, diagnostic.Message, diagnostic.Location, format,
                diagnostic.LossKind, diagnostic.Details.Count == 0 ? null : diagnostic.Details);

    private static OfficeConversionLossKind InferLossKind(OfficeDiagnosticSeverity severity) => severity switch {
        OfficeDiagnosticSeverity.Warning => OfficeConversionLossKind.Approximation,
        OfficeDiagnosticSeverity.Error => OfficeConversionLossKind.Failure,
        _ => OfficeConversionLossKind.None
    };
}
