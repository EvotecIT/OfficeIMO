using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportSubreportLink(string ParentParameter, string ChildParameter, string SourceLanguage, string SourceText);

internal sealed record ReportSubreportDataRequest(ReportSubreportSite Site, string ChildId, string ChildName, int PageNumber,
    IReadOnlyDictionary<string, object> Parameters, IReadOnlyDictionary<string, Type> Columns);

internal sealed record ReportSubreportData(ReportSubreportDataRequest Request, DataTable Rows) : IDisposable {
    public void Dispose() => Rows.Dispose();
}

internal sealed record ReportLinkedChildDefinition {
    internal ReportLinkedChildDefinition(string id, string name, ReportDataset dataset, IReadOnlyList<ReportParameter> parameters) {
        (Id, Name, Dataset, Parameters) = (id, name, dataset, parameters);
        var columns = new Dictionary<string, Type>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in dataset.Fields) {
            if (dataset.FieldTypes is null || !dataset.FieldTypes.TryGetValue(field.Key, out var type)
                || columns.ContainsKey(field.Value)) {
                throw new ReportException("REPORT_SUBREPORT_SCHEMA", id, "The child requires uniquely named, typed input columns.");
            }
            columns.Add(field.Value, type);
        }
        SourceColumns = new ReadOnlyDictionary<string, Type>(columns);
    }

    internal string Id { get; }
    internal string Name { get; }
    internal ReportDataset Dataset { get; }
    internal IReadOnlyList<ReportParameter> Parameters { get; }
    internal IReadOnlyDictionary<string, Type> SourceColumns { get; }
}

internal sealed record ReportLinkedChild(ReportSubreportSite Site, ReportLinkedChildDefinition Definition,
    IReadOnlyList<ReportSubreportLink> Links);

/// <summary>Resolves the application data for linked child definitions in an explicit parent page scope.</summary>
internal sealed class ReportLinkedDataPlan {
    internal ReportLinkedDataPlan(IEnumerable<ReportParameter> parentParameters, IEnumerable<ReportLinkedChild> children) {
        ParentParameters = Array.AsReadOnly(parentParameters.ToArray());
        Children = Array.AsReadOnly(children.ToArray());
        var sites = new HashSet<(int Section, string Object)>();
        foreach (var child in Children) {
            if (!sites.Add((child.Site.SectionOrdinal, child.Site.ObjectName))) {
                throw new ReportException("REPORT_SUBREPORT_SCOPE", child.Site.ObjectName, "The invocation site is repeated.");
            }
        }
    }

    internal IReadOnlyList<ReportParameter> ParentParameters { get; }
    internal IReadOnlyList<ReportLinkedChild> Children { get; }

    internal IReadOnlyList<ReportSubreportData> ResolvePageHeaders(ReportRunOptions options, int pageNumber,
        Func<ReportSubreportDataRequest, CancellationToken, DataTable> resolver, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(resolver);
        token.ThrowIfCancellationRequested();
        if (pageNumber <= 0 || pageNumber > options.MaxPages) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        int maxRows = options.MaxRows;
        int maxCells = options.MaxDataCells;
        if (maxRows <= 0 || maxCells <= 0 || options.MaxWork <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Report limits must be positive.");
        }
        var parent = ReportScope.Root(new Dictionary<string, DataTable>(), options.Culture ?? CultureInfo.InvariantCulture,
            options.MaxWork, parameters: options.Parameters.Snapshot(ParentParameters, token)).ForPage(pageNumber);

        var requests = new List<(ReportSubreportDataRequest Request, ReportDataset Dataset)>();
        foreach (var child in Children) {
            token.ThrowIfCancellationRequested();
            if (child.Site.Band != ReportBandKind.PageHeader) {
                throw new ReportException("REPORT_SUBREPORT_SCOPE", child.Site.SectionName,
                    "This linked data plan requires a page-header invocation.");
            }
            parent.SpendWork(child.Links.Count + 1);
            var bindings = new ReportParameterBindings();
            foreach (var link in child.Links) {
                bindings.Set(link.ChildParameter, parent.Parameter<object>(link.ParentParameter));
            }
            var arguments = new ReadOnlyDictionary<string, object>(bindings.Snapshot(child.Definition.Parameters, token));
            var dataset = child.Definition.Dataset;
            requests.Add((new ReportSubreportDataRequest(child.Site, child.Definition.Id, child.Definition.Name, parent.PageNumber,
                arguments, child.Definition.SourceColumns), dataset));
        }

        var results = new List<ReportSubreportData>();
        long rowCount = 0;
        long cellCount = 0;
        try {
            foreach (var (request, dataset) in requests) {
                token.ThrowIfCancellationRequested();
                var table = resolver(request, token)
                    ?? throw new ReportException("REPORT_SUBREPORT_DATA_MISSING", request.ChildId,
                        "The application did not supply the child dataset.");
                token.ThrowIfCancellationRequested();
                rowCount += table.Rows.Count;
                long childCells = (long)table.Rows.Count * dataset.Fields.Count;
                cellCount += childCells;
                if (rowCount > maxRows || cellCount > maxCells) {
                    throw new ReportException("REPORT_SUBREPORT_DATA_LIMIT", request.ChildId,
                        "The combined child datasets exceed the report data limits.");
                }
                parent.SpendWork((long)table.Columns.Count + dataset.Fields.Count + childCells);
                results.Add(new ReportSubreportData(request, dataset.Snapshot(table, token)));
            }
            return results.AsReadOnly();
        } catch {
            foreach (var result in results) result.Dispose();
            throw;
        }
    }
}
