using System.Globalization;

namespace OfficeIMO.Reporting;

/// <summary>A data snapshot attached to a report, with the evaluations made from it for the most recent culture.</summary>
internal sealed class ReportBoundData(ReportData data) {
    private readonly object _gate = new();
    private readonly Dictionary<ReportOutputs, PreparedReport> _prepared = new();
    private readonly Dictionary<ReportOutputs, ReportResult> _results = new();
    private CultureInfo? _culture;

    internal ReportResult Evaluate(ReportDocument report, ReportOutputs output, CultureInfo? culture, CancellationToken token) {
        // Outputs in one group share their evaluation. Validate the requested one alone first, so its own problem is reported.
        report.Compile(output, OfficeLossPolicy.Report);
        var inputs = (output & ReportDocument.PresentationOutputs) != 0 ? ReportDocument.PresentationOutputs
            : (output & TableOutputs) != 0 ? TableOutputs : StructuredOutputs;
        var evaluated = inputs;
        if (inputs == ReportDocument.PresentationOutputs) {
            if ((output & ReportDocument.FlowOutputs) == 0) evaluated = ReportDocument.PaginatedOutputs;
            else if ((output & ReportDocument.PaginatedOutputs) == 0) {
                evaluated = ReportDocument.FlowOutputs;
                // Word and RTF can still reflow a table that exceeds the printable area.
                if ((output & ReportOutputs.HtmlResponsive) == 0 && Model.ReportSection.CanPrintReadingTables(report.Sections)) {
                    evaluated &= ~ReportOutputs.HtmlResponsive;
                }
            }
        }
        lock (_gate) {
            token.ThrowIfCancellationRequested();
            if (!SameFormats(culture, _culture)) {
                _prepared.Clear();
                _results.Clear();
                _culture = culture;
            }
            if (_results.TryGetValue(evaluated, out var result)) return result;
            if (!_prepared.TryGetValue(inputs, out var prepared)) {
                prepared = report.Compile(inputs, OfficeLossPolicy.Report).Prepare(data, culture, token);
                _prepared.Add(inputs, prepared);
            }
            result = prepared.Run(evaluated, token);
            _results.Add(evaluated, result);
            return result;
        }
    }

    private const ReportOutputs TableOutputs = ReportOutputs.ExcelData | ReportOutputs.Csv;
    private const ReportOutputs StructuredOutputs = ReportOutputs.Json | ReportOutputs.Xml;

    // Only the same read-only culture is certain to format values the same way. Two cultures with one name can use different formats.
    private static bool SameFormats(CultureInfo? left, CultureInfo? right) =>
        ReferenceEquals(left, right) && left is not { IsReadOnly: false };
}
