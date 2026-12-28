namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private bool _suppressDiagnostics;
    private PdfConversionReport? DiagnosticsReport => _suppressDiagnostics
        ? null : _diagnosticsReport ?? PdfOutputDiagnosticScope.CurrentReport;

    /// <summary>Counts findings recorded so far for the current report; an unchanged count means an operation recorded none.</summary>
    internal long RecordedDiagnosticCount => DiagnosticsReport?.RecordedCount ?? 0;


    /// <summary>
    /// When set, clipped-cell findings of tables that name their source cells are collected here and reported once
    /// per contiguous range when the layout completes, instead of once per cell.
    /// </summary>
    internal PdfTableCellDiagnosticSummary? TableCellDiagnosticSummary { get; set; }

    internal void AddTableCellDiagnostic(PdfTableCellDiagnosticSummary summary, string code, PdfTableCellDiagnosticAddress address,
        string message, PdfLayoutDiagnosticKind kind, OfficeDiagnosticSeverity severity) {
        if (DiagnosticsReport == null) return;
        if (PdfLayoutDiagnosticBuffer.TryCapture(DiagnosticsReport, () => AddTableCellDiagnostic(summary, code, address, message, kind, severity))) return;
        summary.Record(code, address, message, kind, severity);
    }

    /// <summary>Reports the summarized ranges of an accepted layout.</summary>
    internal void CompleteTableCellDiagnosticSummary() {
        PdfTableCellDiagnosticSummary? summary = TableCellDiagnosticSummary;
        if (summary == null || DiagnosticsReport == null) return;
        foreach (PdfTableCellDiagnosticRange range in summary.Complete())
            AddLayoutDiagnostic(range.Code, summary.FormatSource(range), summary.FormatMessage(range), range.Kind, range.Severity);
    }

    // Clones share report identity, while independent conversions own separate buffers.
    internal PdfLayoutDiagnosticBuffer BeginLayoutDiagnosticBuffer() => new(DiagnosticsReport);

    /// <summary>
    /// Reports a placed picture whose samples approximate the source. Like image optimization this is information, not loss:
    /// a plain save refuses loss by default, and the picture is still there.
    /// </summary>
    internal void AddImageApproximation(string source, string message) {
        if (DiagnosticsReport == null) return;
        if (PdfLayoutDiagnosticBuffer.TryCapture(DiagnosticsReport, () => AddImageApproximation(source, message))) return;
        if (!PdfOutputDiagnosticScope.Admit("image|" + source + "|" + message, ref _reportedLayoutDiagnostics)) return;
        DiagnosticsReport.Add(new PdfConversionWarning(_diagnosticsConverter, OfficeDiagnosticCodes.ContentApproximated, source, message,
            OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None));
    }

    /// <summary>Reports a finding about content that another engine laid out, once for each output and loss kind.</summary>
    internal void AddContentDiagnostic(PdfConversionWarning warning) {
        if (DiagnosticsReport == null) return;
        if (PdfLayoutDiagnosticBuffer.TryCapture(DiagnosticsReport, () => AddContentDiagnostic(warning))) return;
        if (!PdfOutputDiagnosticScope.Admit("content|" + warning.LossKind + "|" + warning.Code + "|" + warning.Source + "|" + warning.Message, ref _reportedLayoutDiagnostics)) return;
        DiagnosticsReport.Add(warning);
    }

    internal void AddUnassessedLayoutWarning(string code, string source, string message) {
        if (DiagnosticsReport == null) return;
        if (PdfLayoutDiagnosticBuffer.TryCapture(DiagnosticsReport, () => AddUnassessedLayoutWarning(code, source, message))) return;
        string key = code + "|" + source + "|" + message;
        if (!PdfOutputDiagnosticScope.Admit("layout|" + key, ref _reportedLayoutDiagnostics)) return;
        DiagnosticsReport.Add(new PdfConversionWarning(_diagnosticsConverter, code, source, message,
            OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.Unassessed));
    }

    internal void AddLayoutDiagnostic(
        string code,
        string source,
        string message,
        PdfLayoutDiagnosticKind kind,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning,
        double? x = null,
        double? y = null,
        double? width = null,
        double? height = null,
        OfficeConversionLossKind? lossKind = null) {
        if (DiagnosticsReport == null) {
            return;
        }

        if (PdfLayoutDiagnosticBuffer.TryCapture(DiagnosticsReport, () => AddLayoutDiagnostic(code, source, message,
                kind, severity, x, y, width, height, lossKind))) return;

        string key = code + "|" + source + "|" + message;
        if (!PdfOutputDiagnosticScope.Admit("layout|" + key, ref _reportedLayoutDiagnostics)) {
            return;
        }

        var layoutDiagnostic = new PdfLayoutDiagnostic(kind, source, message, (x.HasValue ? global::OfficeIMO.OfficeLength.Points(x.Value) : (global::OfficeIMO.OfficeLength?)null), (y.HasValue ? global::OfficeIMO.OfficeLength.Points(y.Value) : (global::OfficeIMO.OfficeLength?)null), (width.HasValue ? global::OfficeIMO.OfficeLength.Points(width.Value) : (global::OfficeIMO.OfficeLength?)null), (height.HasValue ? global::OfficeIMO.OfficeLength.Points(height.Value) : (global::OfficeIMO.OfficeLength?)null));
        DiagnosticsReport.Add(lossKind is { } loss
            ? new PdfConversionWarning(_diagnosticsConverter, code, source, message, severity, loss, layoutDiagnostic)
            : new PdfConversionWarning(_diagnosticsConverter, code, source, message, severity, layoutDiagnostic));
    }
}
