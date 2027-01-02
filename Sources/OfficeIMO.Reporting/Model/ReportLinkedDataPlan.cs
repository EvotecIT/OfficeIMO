using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;

namespace OfficeIMO.Reporting.Model;

internal enum ReportLinkValueKind { Parameter, Field, Formula }

internal sealed record ReportSubreportLink(string SourceName, string ChildParameter, string SourceLanguage, string SourceText,
    ReportLinkValueKind SourceKind = ReportLinkValueKind.Parameter, ReportExpression? Formula = null);

internal sealed record ReportSubreportData(ReportSubreportRequest Request, DataTable Rows) : IDisposable {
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
    IReadOnlyList<ReportSubreportLink> Links, ReportExpression? SuppressCondition = null) {
    internal bool IsIndependentReportBand => Site.Band is ReportBandKind.PageHeader or ReportBandKind.ReportHeader or ReportBandKind.ReportFooter && Links.Count == 0
        && Definition.Parameters.Count == 0 && SuppressCondition is null;
}

/// <summary>Resolves application data for children within a page, a detail rowset or a one-time report band.</summary>
internal sealed class ReportLinkedDataPlan {
    internal ReportLinkedDataPlan(IEnumerable<ReportParameter> parentParameters, IEnumerable<ReportLinkedChild> children,
        ReportDataset? parentDataset = null) {
        ParentParameters = Array.AsReadOnly(parentParameters.ToArray());
        Children = Array.AsReadOnly(children.ToArray());
        ParentDataset = parentDataset;
        var sites = new HashSet<(int Section, string Object)>();
        Band = Children.Count == 0 ? (parentDataset is null ? ReportBandKind.PageHeader : ReportBandKind.Detail) : Children[0].Site.Band;
        foreach (var child in Children) {
            bool hasCondition = child.SuppressCondition is not null;
            bool matchesScope = child.Site.Band == Band && (Band switch {
                ReportBandKind.PageHeader => parentDataset is null && !hasCondition,
                ReportBandKind.ReportHeader or ReportBandKind.ReportFooter when child.IsIndependentReportBand => parentDataset is null,
                ReportBandKind.Detail or ReportBandKind.ReportFooter => parentDataset is not null && hasCondition,
                _ => false
            });
            if (!matchesScope) {
                throw ScopeMismatch(child.Site.SectionName);
            }
            if (!sites.Add((child.Site.SectionOrdinal, child.Site.ObjectName))) {
                throw new ReportException("REPORT_SUBREPORT_SCOPE", child.Site.ObjectName, "The invocation site is repeated.");
            }
        }
    }

    internal IReadOnlyList<ReportParameter> ParentParameters { get; }
    internal IReadOnlyList<ReportLinkedChild> Children { get; }
    internal ReportDataset? ParentDataset { get; }
    internal ReportBandKind Band { get; }

    internal IReadOnlyList<ReportSubreportData> ResolvePageHeaders(ReportData options, int pageNumber,
        Func<ReportSubreportRequest, CancellationToken, DataTable> resolver, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(resolver);
        token.ThrowIfCancellationRequested();
        if (pageNumber <= 0 || pageNumber > options.MaxPages) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        if (Band != ReportBandKind.PageHeader) throw ScopeMismatch(ParentDataset?.Name ?? "Report");
        return Resolve(options, resolver, token, pageNumber, null);
    }

    internal IReadOnlyList<ReportSubreportData> ResolveDetailRows(ReportData options,
        Func<ReportSubreportRequest, CancellationToken, DataTable> resolver, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(resolver);
        token.ThrowIfCancellationRequested();
        if (Band != ReportBandKind.Detail) throw ScopeMismatch("Report");
        return Resolve(options, resolver, token, null, ParentInput(options));
    }

    /// <summary>Resolves each visible report-footer child once using the last row in the supplied report order.</summary>
    internal IReadOnlyList<ReportSubreportData> ResolveReportFooters(ReportData options,
        Func<ReportSubreportRequest, CancellationToken, DataTable> resolver, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(resolver);
        token.ThrowIfCancellationRequested();
        if (Band != ReportBandKind.ReportFooter) throw ScopeMismatch("Report");
        return Resolve(options, resolver, token, null, ParentDataset is null ? null : ParentInput(options));
    }

    internal IReadOnlyList<ReportSubreportData> ResolveEvaluated(ReportData options, ReportScope scope,
        IReadOnlyDictionary<ReportSubreportSite, (ReportDataset Dataset, ReportPositionedBandItem Band)> placements,
        Action<ReportSubreportSite> validateLayout, Func<ReportSubreportRequest, CancellationToken, DataTable?> resolver,
        long rowCount, long cellCount,
        CancellationToken token) {
        // A positioned page header repeats one prepared snapshot. Its links may
        // read only report parameters, which stay constant throughout the run.
        bool staticHeader = Band == ReportBandKind.PageHeader && Children.All(child => child.IsIndependentReportBand
            || (child.Links.Count > 0 && child.Links.All(link => link.SourceKind == ReportLinkValueKind.Parameter)));
        if ((!staticHeader && Band is not (ReportBandKind.Detail or ReportBandKind.ReportHeader or ReportBandKind.ReportFooter))
            || (Band == ReportBandKind.Detail && ParentDataset is null)) throw ScopeMismatch("Report");
        var rows = ParentDataset is { } dataset ? scope.Dataset(dataset.Name) : Array.Empty<DataRow>();
        var requests = new List<(ReportSubreportRequest Request, ReportDataset Dataset)>();
        if (Band != ReportBandKind.Detail) {
            var row = rows.LastOrDefault();
            CollectRequests(scope.WithRecord(row), null, null, row, requests, token, placements);
        } else {
            for (int index = 0; index < rows.Count; index++) {
                var row = rows[index];
                CollectRequests(scope.WithRecord(row), null, index, row, requests, token, placements);
            }
        }
        var validated = new HashSet<ReportSubreportSite>();
        foreach (var request in requests) {
            token.ThrowIfCancellationRequested();
            if (validated.Add(request.Request.Site)) validateLayout(request.Request.Site);
        }
        return ResolveRequests(requests, resolver, token, scope, options.MaxRows, options.MaxCells,
            rowCount, cellCount);
    }

    private DataTable ParentInput(ReportData options) {
        if (ParentDataset is not { } dataset) throw ScopeMismatch("Report");
        if (options.Find(dataset.Name, 1) is not { } input) {
            throw new ReportException("REPORT_SUBREPORT_DATA_MISSING", dataset.Name, "Supply the parent dataset.");
        }
        return input;
    }

    private IReadOnlyList<ReportSubreportData> Resolve(ReportData options,
        Func<ReportSubreportRequest, CancellationToken, DataTable> resolver, CancellationToken token,
        int? pageNumber, DataTable? parentInput) {
        int maxRows = options.MaxRows;
        int maxCells = options.MaxCells;
        int maxWork = options.MaxWork;
        if (maxRows <= 0 || maxCells <= 0 || maxWork <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Report limits must be positive.");
        }

        int parentRows = parentInput?.Rows.Count ?? 0;
        int parentFieldCount = ParentDataset?.Fields.Count ?? 0;
        long parentCells = (long)parentRows * parentFieldCount;
        CheckDataLimits(ParentDataset?.Name ?? "Report", parentRows, parentCells, maxRows, maxCells);
        long parentCost = (long)(parentInput?.Columns.Count ?? 0) + parentFieldCount + parentRows + parentCells;
        if (parentCost > maxWork) throw ReportLimit.Work(maxWork, "Report", "The report exceeds the run work limit.");
        var parameters = options.Parameters.Snapshot(ParentParameters, token);
        using var snapshot = parentInput is null ? null : ParentDataset!.Snapshot(parentInput, token);
        var parent = ReportScope.Root(new Dictionary<string, DataTable>(), options.Culture ?? CultureInfo.InvariantCulture,
            maxWork - (int)parentCost, parameters: parameters, context: new ReportFormulaContext(options));
        var requests = new List<(ReportSubreportRequest Request, ReportDataset Dataset)>();
        if (Band == ReportBandKind.ReportFooter) {
            DataRow? row = snapshot is not null && snapshot.Rows.Count > 0 ? snapshot.Rows[snapshot.Rows.Count - 1] : null;
            CollectRequests(parent.WithRecord(row), null, null, row, requests, token);
        } else if (snapshot is null) {
            CollectRequests(parent.ForPage(pageNumber!.Value), pageNumber, null, null, requests, token);
        } else {
            for (int i = 0; i < snapshot.Rows.Count; i++) {
                var row = snapshot.Rows[i];
                CollectRequests(parent.Child(null, new[] { row }), null, i, row, requests, token);
            }
        }
        return ResolveRequests(requests, resolver, token, parent, maxRows, maxCells, parentRows, parentCells);
    }

    private void CollectRequests(ReportScope scope, int? pageNumber, int? rowIndex, DataRow? row,
        List<(ReportSubreportRequest Request, ReportDataset Dataset)> requests, CancellationToken token,
        IReadOnlyDictionary<ReportSubreportSite, (ReportDataset Dataset, ReportPositionedBandItem Band)>? placements = null) {
        foreach (var child in Children) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(child.Links.Count + 1);
            var placement = placements?[child.Site];
            if (placement?.Band.IsSuppressed(scope, token) == true) continue;
            if (child.SuppressCondition is { } condition) {
                if (condition.Evaluate(scope, token) is not bool suppress) throw ScopeMismatch(child.Site.SectionName);
                if (suppress) continue;
            }
            var bindings = new ReportParameterBindings();
            foreach (var link in child.Links) {
                object? value = link.SourceKind switch {
                    ReportLinkValueKind.Parameter => scope.Parameter<object>(link.SourceName),
                    ReportLinkValueKind.Field => ReportScope.Field(row, link.SourceName),
                    ReportLinkValueKind.Formula when link.Formula is not null => link.Formula.Evaluate(scope, token),
                    _ => throw ScopeMismatch(child.Site.SectionName),
                };
                bindings.Set(link.ChildParameter, value);
            }
            var arguments = new ReadOnlyDictionary<string, object>(bindings.Snapshot(child.Definition.Parameters, token));
            var dataset = placement?.Dataset ?? child.Definition.Dataset;
            requests.Add((new ReportSubreportRequest(child.Site, child.Definition.Id, child.Definition.Name, pageNumber,
                arguments, child.Definition.SourceColumns, rowIndex), dataset));
        }
    }

    private static IReadOnlyList<ReportSubreportData> ResolveRequests(
        List<(ReportSubreportRequest Request, ReportDataset Dataset)> requests,
        Func<ReportSubreportRequest, CancellationToken, DataTable?> resolver, CancellationToken token,
        ReportScope parent, int maxRows, int maxCells, long rowCount, long cellCount) {
        var results = new List<ReportSubreportData>();
        try {
            foreach (var (request, dataset) in requests) {
                token.ThrowIfCancellationRequested();
                var table = resolver(request, token)
                    ?? throw new ReportException("REPORT_SUBREPORT_DATA_MISSING", request.ChildId,
                        "Supply the child rows through ReportData.SubreportResolver.");
                token.ThrowIfCancellationRequested();
                rowCount += table.Rows.Count;
                long childCells = (long)table.Rows.Count * dataset.Fields.Count;
                cellCount += childCells;
                CheckDataLimits(request.ChildId, rowCount, cellCount, maxRows, maxCells);
                parent.SpendWork((long)table.Columns.Count + dataset.Fields.Count + childCells);
                results.Add(new ReportSubreportData(request, dataset.Snapshot(table, token)));
            }
            return results.AsReadOnly();
        } catch {
            foreach (var result in results) result.Dispose();
            throw;
        }
    }

    private static void CheckDataLimits(string location, long rows, long cells, int maxRows, int maxCells) {
        if (rows > maxRows || cells > maxCells) {
            throw ReportLimit.Exceeded("REPORT_SUBREPORT_DATA_LIMIT", rows > maxRows ? nameof(ReportData.MaxRows) : nameof(ReportData.MaxCells),
                rows > maxRows ? maxRows : maxCells, location, "The linked datasets exceed the report data limits.");
        }
    }

    private static ReportException ScopeMismatch(string location) =>
        new("REPORT_SUBREPORT_SCOPE", location, "The linked data plan does not match the requested parent scope.");
}
