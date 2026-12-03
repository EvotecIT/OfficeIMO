using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>A run prepared with independent application data and an explicit culture.</summary>
public sealed class PreparedReport {
    private readonly ReportOutputs _outputs;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly IReadOnlyDictionary<string, DataTable> _tables;
    private readonly CultureInfo _culture;
    private readonly int _maxPages;
    private readonly int _maxWork;

    internal PreparedReport(ReportOutputs outputs, IReadOnlyList<ReportSection> sections,
        IReadOnlyDictionary<string, DataTable> tables, CultureInfo culture, int maxPages, int maxWork) {
        _outputs = outputs;
        _sections = sections;
        _tables = tables;
        _culture = culture;
        _maxPages = maxPages;
        _maxWork = maxWork;
    }

    /// <summary>Evaluates the report and materializes the requested output data without calling a database.</summary>
    public ReportResult Run(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var pages = new List<ReportPage>();
        if ((_outputs & ReportOutputs.Pdf) != 0) {
            var scope = ReportScope.Root(_tables, _culture, _maxWork);
            foreach (var section in _sections) {
                ReportPaginator.AddSection(section, scope, pages, _maxPages, cancellationToken);
            }
        }

        return new ReportResult(_outputs, pages, _tables);
    }
}
