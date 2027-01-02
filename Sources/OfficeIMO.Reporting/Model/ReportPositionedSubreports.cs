using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Runs a linked calculation once per selected row, independently of page reflow.</summary>
internal sealed record ReportLinkedNumber(
    Func<ReportScope, CancellationToken, (double State, string Display)> Initialize,
    Func<ReportScope, double, CancellationToken, (double State, double Display)> Update);

/// <summary>Prepares each visible positioned child in the corresponding evaluated parent record scope.</summary>
internal sealed class ReportPositionedSubreports {
    private readonly ReportLinkedDataPlan _links;
    private readonly IReadOnlyDictionary<ReportSubreportSite, (ReportSubreportItem Item, ReportDocument Definition)> _children;
    private readonly IReadOnlyDictionary<ReportSubreportSite, (ReportDataset Dataset, ReportPositionedBandItem Band)> _placements;
    private readonly IReadOnlyDictionary<ReportSubreportSite, DataTable>? _savedData;
    private readonly double _parentWidth;

    // A single detail placement contributes its selected rows in parent order.
    // Preparation freezes both the values printed by the child and the final total.
    internal ReportLinkedNumber? LinkedNumber { get; init; }

    internal ReportPositionedSubreports(ReportLinkedDataPlan links,
        IEnumerable<(ReportSubreportItem Item, ReportDocument Definition)> children,
        IEnumerable<ReportPositionedBandItem> parentBands, IReadOnlyDictionary<ReportSubreportSite, DataTable>? savedData = null,
        double parentWidth = double.PositiveInfinity) {
        _links = links;
        _savedData = savedData;
        _parentWidth = parentWidth;
        _children = children.ToDictionary(child => child.Item.Site);
        if (_children.Count != links.Children.Count || links.Children.Any(child => !_children.ContainsKey(child.Site))) {
            throw new ReportException("REPORT_SUBREPORT_SCOPE", "Report", "Linked child definitions and layouts do not match.");
        }
        var placements = new Dictionary<ReportSubreportSite, (ReportDataset Dataset, ReportPositionedBandItem Band)>();
        foreach (var band in parentBands) {
            foreach (var item in band.Items.OfType<ReportSubreportItem>()) {
                if (!_children.TryGetValue(item.Site, out var child) || !ReferenceEquals(child.Item, item)
                    || child.Definition.Datasets.Count != 1 || !MatchesParentBand(band, links) || band.VisibilityDependsOnPage
                    || placements.ContainsKey(item.Site)) throw Unsupported(item);
                placements.Add(item.Site, (child.Definition.Datasets[0], band));
            }
        }
        if (placements.Count != _children.Count) {
            throw new ReportException("REPORT_SUBREPORT_SCOPE", "Report", "A linked child is missing its positioned parent band.");
        }
        foreach (var link in links.Children) {
            if (link.SuppressCondition?.DependsOnPage == true || link.Links.Any(value => value.Formula?.DependsOnPage == true)) {
                throw Unsupported(_children[link.Site].Item);
            }
            var dataset = placements[link.Site].Dataset;
            var sourceColumns = link.Definition.SourceColumns.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
            if (dataset.Fields.Count != sourceColumns.Count || dataset.FieldTypes is not { } types
                || dataset.Fields.Values.Distinct(StringComparer.Ordinal).Count() != sourceColumns.Count
                || dataset.Fields.Any(field => !sourceColumns.TryGetValue(field.Value, out var type)
                    || !types.TryGetValue(field.Key, out var actual) || actual != type)) {
                throw new ReportException("REPORT_SUBREPORT_SCHEMA", link.Site.ObjectName,
                    "The child layout fields differ from the linked input schema.");
            }
        }
        _placements = placements;
    }

    private static bool MatchesParentBand(ReportPositionedBandItem band, ReportLinkedDataPlan links) =>
        links.Band switch {
            ReportBandKind.Detail => band.DetailDataset == links.ParentDataset!.Name && band.LastRecordDataset is null,
            ReportBandKind.ReportHeader or ReportBandKind.PageHeader => band.DetailDataset is null && band.LastRecordDataset is null,
            ReportBandKind.ReportFooter => band.DetailDataset is null && band.LastRecordDataset == links.ParentDataset?.Name,
            _ => false
        };

    internal IEnumerable<(ReportLinkedChild Link, ReportSubreportItem Item, ReportDocument Definition)> Invocations() {
        foreach (var link in _links.Children) {
            var (item, definition) = _children[link.Site];
            yield return (link, item, definition);
        }
    }

    internal ReportPreparedSubreports Prepare(ReportData options, ReportScope scope,
        (long Rows, long Cells) footprint, CancellationToken token) {
        var rows = _links.Band == ReportBandKind.Detail ? scope.Dataset(_links.ParentDataset!.Name) : Array.Empty<DataRow>();
        var bands = new Dictionary<(ReportSubreportSite, DataRow?), ReportBand>();
        var inputs = _links.ResolveEvaluated(options, scope, _placements, site => {
            var (item, definition) = _children[site];
            ValidateLayout(item, definition, scope);
        }, (request, requestToken) => _savedData?.TryGetValue(request.Site, out var saved) == true ? saved
            : options.SubreportResolver?.Invoke(request, requestToken), footprint.Rows, footprint.Cells, token);
        try {
            token.ThrowIfCancellationRequested();
            var initial = LinkedNumber?.Initialize(scope, token);
            double state = initial?.State ?? 0d;
            foreach (var input in inputs) {
                token.ThrowIfCancellationRequested();
                var (item, definition) = _children[input.Request.Site];
                var row = input.Request.DetailRowIndex is int index ? rows[index] : null;
                bands.Add((item.Site, row), MeasureChild(item, definition, _placements[item.Site].Dataset, input,
                    item.PrintableWidth(_parentWidth), scope, LinkedNumber, ref state, token));
            }
            return new ReportPreparedSubreports(_children.Keys, rows.FirstOrDefault()?.Table, bands, initial.HasValue ? (initial.Value.Display, state) : null);
        } finally {
            foreach (var input in inputs) input.Dispose();
        }
    }

    private static void ValidateLayout(ReportSubreportItem item, ReportDocument definition, ReportScope parent) {
        if (definition.PrintDiagnostic is { } diagnostic) {
            throw new ReportException(diagnostic.Code, item.Site.ObjectName, diagnostic.Message, diagnostic);
        }
        if (definition.Sections.Count != 1 || definition.PositionedSubreports is not null) throw Unsupported(item);
        var section = definition.Sections[0];
        var pageBands = section.PageBands;
        if (section.SpanningBoxes is { Count: > 0 } || section.HasDetailColumns
            || (section.PageVerticalLines is { Count: > 0 } && (item.Site.Band != ReportBandKind.PageHeader || item.CanContinue))
            || pageBands is { Header.Count: > 0 } or { Footer.Count: > 0 }
            or { RequiresPageScope: true } or { FirstPageHeaderRequiresPageCount: true }) throw Unsupported(item);
        foreach (var header in pageBands?.FirstPageHeader ?? Array.Empty<ReportItem>()) {
            if (header is not ReportPositionedBandItem band) throw Unsupported(item);
            ValidateBand(item, band);
        }
        foreach (var body in section.Items) {
            if (body is ReportPositionedBandItem band) {
                ValidateBand(item, band);
            } else if (body is ReportPositionedDetails details) {
                foreach (var detail in details.Bands) ValidateBand(item, detail);
            } else if (body is ReportPositionedGroupItem { BetweenGroups: ReportPageBreak.None } group &&
                (!group.KeepTogether || item.Site.Band == ReportBandKind.ReportHeader)) {
                foreach (var header in group.Headers) ValidateBand(item, header);
                foreach (var detail in group.Details) ValidateBand(item, detail);
                foreach (var footer in group.Footers) ValidateBand(item, footer);
            } else {
                throw Unsupported(item);
            }
        }
        if (pageBands?.RequiresPrintDate == true && parent.PrintDate is null) {
            throw new ReportException("REPORT_PRINT_DATE_MISSING", item.Site.ObjectName, "The report shows its print date. Set ReportData.PrintDate.");
        }
        if (pageBands?.RequiresDataRefresh == true && parent.RefreshedAt is null) {
            throw new ReportException("REPORT_DATA_REFRESH_MISSING", item.Site.ObjectName,
                "The report shows when its data was retrieved. Set ReportData.RefreshedAt.");
        }
    }

    private static void ValidateBand(ReportSubreportItem item, ReportPositionedBandItem band) {
        if (band.VisibilityDependsOnPage || band.Background?.DependsOnPage == true
            || band.PageBreakBefore != ReportPageBreak.None || band.RestartPageNumberAfter
            || band.Items.Any(child => child is not (ReportTextItem or ReportImageItem or ReportHorizontalRule or ReportFilledBox)
                || child is ReportTextItem { UsesPageScope: true } or ReportTextItem { HasOpaqueConditionalAppearance: true })) {
            throw Unsupported(item);
        }
    }

    private static ReportBand MeasureChild(ReportSubreportItem item, ReportDocument definition, ReportDataset dataset,
        ReportSubreportData input, double width, ReportScope parent, ReportLinkedNumber? number, ref double state,
        CancellationToken token) {
        var tables = new Dictionary<string, DataTable>(StringComparer.Ordinal) { [dataset.Name] = input.Rows };
        int remainingWork = parent.RemainingWork;
        var scope = ReportScope.Root(tables, parent.Culture, remainingWork, printDate: parent.PrintDate,
            parameters: input.Request.Parameters, dataRefreshedAt: parent.RefreshedAt, printTimeZone: parent.PrintTimeZone,
            context: parent.Context);
        var records = dataset.Execution?.Evaluate(input.Rows, scope, token);
        using var evaluatedTable = records?.Table;
        if (records is not null) {
            tables[dataset.Name] = records.Table;
            var evaluated = new Dictionary<string, ReportEvaluatedRecords>(StringComparer.Ordinal) { [dataset.Name] = records };
            scope = ReportScope.Root(tables, parent.Culture, scope.RemainingWork, evaluated, parent.PrintDate,
                input.Request.Parameters, dataRefreshedAt: parent.RefreshedAt, printTimeZone: parent.PrintTimeZone,
                samples: scope.Samples, context: parent.Context);
        }
        scope = scope.WithOrientation(parent.Landscape);
        if (number is not null) {
            var values = new Dictionary<DataRow, double>();
            foreach (var row in scope.Dataset(dataset.Name)) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                var result = number.Update(scope.WithRecord(row), state, token);
                state = result.State;
                values.Add(row, result.Display);
            }
            scope.BindLinkedValues(values);
        }
        ReportBand band;
        try {
            band = MeasureSection(item, definition.Sections[0], width, scope, token);
        } catch (ReportException exception) when (exception.Code == "REPORT_WIDTH_OVERFLOW") {
            throw WidthOverflow(item, exception);
        }
        parent.SpendWork(remainingWork - scope.RemainingWork);
        return band;
    }

    private static ReportBand MeasureSection(ReportSubreportItem item, ReportSection section, double width, ReportScope scope,
        CancellationToken token) {
        var items = new List<PlacedReportItem>();
        var rules = section.PageVerticalLines is { Count: > 0 } lines ? new ReportPageVerticalLinePlacement(lines) : null;
        List<PlacedReportItem>? backgrounds = rules is null ? null : new();
        List<ReportBandCut>? cuts = item.CanContinue ? new() : null;
        double height = 0;
        double designBottom = 0;
        bool hasBodyContent = false;
        var headerScope = section.PageBands?.HeaderRecordDataset is { } dataset
            ? scope.WithRecord(scope.Dataset(dataset).FirstOrDefault()) : scope;
        foreach (var header in section.PageBands?.FirstPageHeader ?? Array.Empty<ReportItem>()) {
            Measure(header, headerScope);
        }
        double bodyTop = height;
        foreach (var (body, gap) in ReportPaginator.BodyItems(section, token)) {
            height += Math.Max(0, gap);
            Measure(body, scope, isBody: true);
            designBottom = body.Rectangle.Top + body.Rectangle.Height;
        }
        height += Math.Max(0, section.BodyHeight - designBottom);
        height = Math.Max(item.Rectangle.Height, height);
        rules?.EndPage(items, section with { Width = width, Height = height, LeftMargin = 0, RightMargin = 0, TopMargin = 0, BottomMargin = 0 },
            bodyTop, pageFooterTop: null, scope, token);
        if (backgrounds is { Count: > 0 }) {
            scope.SpendWork((long)backgrounds.Count + items.Count);
            items.InsertRange(0, backgrounds);
        }
        return new ReportBand(height, items.ToArray()) {
            Continuation = cuts is { Count: > 0 } ? new ReportBandContinuation(item.Site.ObjectName, cuts.ToArray()) : null
        };

        void Measure(ReportItem child, ReportScope childScope, bool isBody = false) {
            foreach (var band in child.Measure(childScope, width, double.PositiveInfinity, token)) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                rules?.Record(band, height);
                // An inline continuation can split only between independent bands.
                // Repeated child headers and bands that share space need their own paginator.
                if (band.RepeatedGroupHeaders is not null || band.KeepHeight > band.Height || band.UnderlayBottom > 0)
                    cuts = null;
                if (isBody && band.Height > 0) {
                    // Keep the entire one-time heading with the first printable body band.
                    if (hasBodyContent) cuts?.Add(new ReportBandCut(height, items.Count));
                    hasBodyContent |= band.Items.Count != 0;
                }
                foreach (var placed in band.Items) {
                    token.ThrowIfCancellationRequested();
                    var box = placed.Rectangle;
                    if (box.Left < -0.001 || box.Left + box.Width > width + 0.001) {
                        throw WidthOverflow(item);
                    }
                    // A positioned object that crosses its own band's bounds cannot safely be split this way.
                    if (box.Top < -.001 || box.Top + box.Height > band.Height + .001) cuts = null;
                    var positioned = placed with { Rectangle = box with { Top = box.Top + height } };
                    if (positioned is PlacedReportFilledBox { IsSectionBackground: true } background) {
                        (backgrounds ?? items).Add(background with { IsInlineSectionBackground = true });
                    } else {
                        items.Add(positioned);
                    }
                }
                height += band.Height;
            }
        }
    }

    private static ReportException Unsupported(ReportSubreportItem item) => new("REPORT_SUBREPORT_LAYOUT_UNSUPPORTED",
        item.Site.ObjectName, "The linked child layout is outside the supported inline profile.");

    private static ReportException WidthOverflow(ReportSubreportItem item, Exception? inner = null) =>
        new("REPORT_SUBREPORT_OVERFLOW", item.Site.ObjectName, "Child content exceeds the available subreport width.", inner);
}
