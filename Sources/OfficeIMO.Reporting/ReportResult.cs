using System.Data;
using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>The data and pages produced by one evaluated report run.</summary>
public sealed class ReportResult {
    private readonly IReadOnlyDictionary<string, DataTable> _tables;

    internal ReportResult(ReportOutputs outputs, IReadOnlyList<ReportPage> pages,
        IReadOnlyDictionary<string, DataTable> tables, IReadOnlyDictionary<string, ReportEvaluatedRecords> evaluatedRecords) {
        Outputs = outputs;
        Pages = pages;
        _tables = tables;
        EvaluatedRecords = evaluatedRecords;
    }

    /// <summary>Gets the output profiles requested by the plan.</summary>
    public ReportOutputs Outputs { get; }

    /// <summary>Gets the number of pages, or zero when no paginated output was requested.</summary>
    public int PageCount => Pages.Count;

    /// <summary>Gets the presentation differences accepted for this run.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; internal init; } = Array.Empty<OfficeDiagnostic>();

    /// <summary>Gets the accepted compile-time losses with the outputs each one affects.</summary>
    internal IReadOnlyList<ReportAcceptedLoss> AcceptedLosses { get; init; } = Array.Empty<ReportAcceptedLoss>();

    /// <summary>Returns the accepted compile-time losses that apply to one output.</summary>
    internal IEnumerable<OfficeDiagnostic> LossesFor(ReportOutputs output) =>
        AcceptedLosses.Where(loss => (loss.Outputs & output) != 0 && loss.Diagnostic.LossKind != OfficeConversionLossKind.None)
            .Select(loss => loss.Diagnostic);

    // The adapter transfers fresh, already paginated drawings. Never expose a mutable
    // drawing or infer data, flow content or editable layout from its painted marks.
    internal static ReportResult FromFixedPages(IEnumerable<OfficeDrawing> drawings, OfficeFontFace font,
        CancellationToken token) {
        var pages = new List<ReportPage>();
        foreach (var drawing in drawings) {
            token.ThrowIfCancellationRequested();
            pages.Add(new ReportPage(drawing.Width, drawing.Height, Array.Empty<PlacedReportItem>(), false) {
                FixedDrawing = drawing
            });
        }
        token.ThrowIfCancellationRequested();
        if (pages.Count == 0) throw new ArgumentException("Supply at least one fixed page.", nameof(drawings));
        return new ReportResult(ReportOutputs.Pdf | ReportOutputs.Png | ReportOutputs.FixedHtml, pages.ToArray(),
            new Dictionary<string, DataTable>(), new Dictionary<string, ReportEvaluatedRecords>()) { FixedFont = font };
    }

    internal OfficeFontFace? FixedFont { get; init; }
    internal IReadOnlyList<ReportPage> Pages { get; }
    internal IReadOnlyList<ReportFlowSection> FlowSections { get; init; } = Array.Empty<ReportFlowSection>();
    internal CultureInfo Culture { get; init; } = CultureInfo.InvariantCulture;
    internal int WorkLimit { get; init; }

    internal IEnumerable<DataTable> Tables => _tables.Values;
    internal IReadOnlyDictionary<string, ReportEvaluatedRecords> EvaluatedRecords { get; }

    /// <summary>Gets the names available to <see cref="CopyData"/> and dataset exporters.</summary>
    public IReadOnlyList<string> DatasetNames => _tables.Keys.ToArray();

    /// <summary>Returns a caller-owned copy of the selected output rows and column schema.</summary>
    public DataTable CopyData(string datasetName) => GetDataset(datasetName).Copy();

    internal DataTable GetDataset(string name) {
        ArgumentNullException.ThrowIfNull(name);
        if (!_tables.TryGetValue(name, out var table)) {
            throw new ReportException("REPORT_DATASET_MISSING", name, $"The prepared result has no dataset named '{name}'.");
        }
        return table;
    }

    /// <summary>Publishes a prepared output only after its exporter has completed successfully.</summary>
    internal void WriteFile(string path, ReportOutputs output, Action<Stream> write, CancellationToken cancellationToken) {
        Require(output);
        OfficeFileCommit.WriteAtomically(path, write, cancellationToken);
    }

    /// <summary>Writes a completed output to a caller-owned stream with the shared overwrite and cancellation contract.</summary>
    internal static void WriteBytes(Stream destination, byte[] bytes, CancellationToken cancellationToken) =>
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, bytes, cancellationToken);

    internal void Require(ReportOutputs output) {
        if ((Outputs & output) == 0) {
            throw new ReportException("REPORT_OUTPUT_NOT_PREPARED", output.ToString(),
                $"The report was not prepared for '{output}'.");
        }
    }
}
