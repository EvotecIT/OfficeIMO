using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>The data and pages produced by one evaluated report run.</summary>
internal sealed class ReportResult {
    private readonly IReadOnlyDictionary<string, DataTable> _tables;

    internal ReportResult(ReportOutputs outputs, IReadOnlyList<ReportPage> pages,
        IReadOnlyDictionary<string, DataTable> tables, IReadOnlyDictionary<string, ReportEvaluatedRecords> evaluatedRecords) {
        Outputs = outputs;
        Pages = pages;
        _tables = tables;
        EvaluatedRecords = evaluatedRecords;
    }

    /// <summary>Gets the output profiles requested by the plan.</summary>
    internal ReportOutputs Outputs { get; }

    /// <summary>Gets the number of pages, or zero when no paginated output was requested.</summary>
    internal int PageCount => Pages.Count;

    /// <summary>Gets the presentation differences accepted for this run.</summary>
    internal IReadOnlyList<OfficeDiagnostic> Diagnostics { get; init; } = Array.Empty<OfficeDiagnostic>();

    /// <summary>Gets the accepted compile-time losses with the outputs each one affects.</summary>
    internal IReadOnlyList<ReportAcceptedLoss> AcceptedLosses { get; init; } = Array.Empty<ReportAcceptedLoss>();

    /// <summary>Returns the accepted compile-time losses that apply to one output.</summary>
    internal IEnumerable<OfficeDiagnostic> LossesFor(ReportOutputs output) =>
        AcceptedLosses.Where(loss => (loss.Outputs & output) != 0 && loss.Diagnostic.LossKind != OfficeConversionLossKind.None)
            .Select(loss => loss.Diagnostic);

    internal bool HasPrintableTables { get; init; }
    internal IReadOnlyList<ReportPage> Pages { get; }
    internal IReadOnlyList<ReportFlowSection> FlowSections { get; init; } = Array.Empty<ReportFlowSection>();
    internal CultureInfo Culture { get; init; } = CultureInfo.InvariantCulture;
    internal int WorkLimit { get; init; }

    internal IEnumerable<DataTable> Tables => _tables.Values;
    internal IReadOnlyDictionary<string, ReportEvaluatedRecords> EvaluatedRecords { get; }

    /// <summary>Gets the names of the evaluated datasets.</summary>
    internal IReadOnlyList<string> DatasetNames => _tables.Keys.ToArray();

    internal DataTable GetDataset(string name) {
        ArgumentNullException.ThrowIfNull(name);
        if (!_tables.TryGetValue(name, out var table)) {
            throw new ReportException("REPORT_DATASET_MISSING", name, $"The report has no dataset named '{name}'.");
        }
        return table;
    }

    internal void Require(ReportOutputs output) {
        if ((Outputs & output) == 0) {
            throw new ReportException("REPORT_OUTPUT_NOT_PREPARED", output.ToString(),
                $"The report was not prepared for '{output}'.");
        }
    }
}
