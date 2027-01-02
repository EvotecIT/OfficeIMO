using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Evaluated report content before placement on physical pages.</summary>
internal sealed class ReportFlowSection {
    internal static OfficeDiagnostic ColumnLayoutLoss { get; } = new("REPORT_FLOW_DETAIL_COLUMNS", OfficeDiagnosticSeverity.Warning,
        "Flow output keeps the detail records in order and omits the physical columns and gutters.",
        "Details", lossKind: OfficeConversionLossKind.Omission);

    internal static OfficeDiagnostic HierarchyLoss { get; } = new("REPORT_CROSS_TAB_FLOW_HIERARCHY", OfficeDiagnosticSeverity.Information,
        "The flowing table repeats parent labels and retains both measures. Merged headings and physical continuation are omitted.",
        "Cross-tab", lossKind: OfficeConversionLossKind.Approximation);

    private readonly List<ReportBand> _body = new();

    internal ReportFlowSection(ReportSection definition, ReportBand header, ReportScope scope, CancellationToken token) {
        SetHeader(header, scope, token);
        PageSetup = new ReportFlowPageSetup(definition.Width, definition.Height, definition.LeftMargin,
            definition.TopMargin, definition.RightMargin, definition.BottomMargin);
        RepeatsPageBands = definition.PageBands is { } bands && (bands.Header.Count != 0 || bands.Footer.Count != 0);
        RepeatsGroupHeaders = definition.Items.OfType<ReportPositionedGroupItem>().Any(group =>
            group.RepeatHeadersOnNewPage && group.Headers.Count != 0 && (group.Details.Count != 0 || group.HasNestedBands)
                && scope.RecordGroups(group.Dataset).Count != 0);
        HasSpanningDrawings = definition.HasAnchoredDrawings;
        HasDetailColumns = definition.HasDetailColumns;
    }

    internal ReportBand Header { get; private set; } = ReportBand.Space(0);
    internal ReportFlowPageSetup PageSetup { get; }
    internal IReadOnlyList<ReportBand> Body => _body;
    internal ReportBand? Footer { get; private set; }
    internal bool RepeatsPageBands { get; }
    internal bool RepeatsGroupHeaders { get; }
    internal bool HasSpanningDrawings { get; }
    internal bool HasDetailColumns { get; }
    internal bool HasSectionUnderlay => Header.UnderlayBottom > 0;

    internal void Add(ReportBand band, ReportScope scope, CancellationToken token) {
        if (band.Items.Count == 0 && band.FlowRow is null) return;
        string? precedingTable = _body.Count == 0 ? null : _body[_body.Count - 1].FlowRow?.TableName;
        ChargePayload(band, precedingTable, scope, token);
        _body.Add(band.ForFlow());
    }

    internal void SetFooter(ReportBand band, ReportScope scope, CancellationToken token) {
        ChargePayload(band, null, scope, token);
        Footer = band;
    }

    internal void SetHeader(ReportBand band, ReportScope scope, CancellationToken token) {
        ChargePayload(band, null, scope, token);
        Header = band;
    }

    private static void ChargePayload(ReportBand band, string? precedingTable, ReportScope scope, CancellationToken token) {
        if (band.FlowRow is { } row) {
            if (!StringComparer.Ordinal.Equals(precedingTable, row.TableName)) scope.SpendWork(row.TableName.Length);
            foreach (var cell in row.Cells) {
                string? previous = null;
                foreach (var content in cell) {
                    ChargePayload(content, previous, scope, token);
                    previous = content.FlowRow?.TableName;
                }
            }
        } else {
            foreach (var item in band.Items) {
                token.ThrowIfCancellationRequested();
                if (item is PlacedReportImage image) scope.SpendWork(4 * ((image.Bytes.LongLength + 2) / 3));
                if (item is PlacedReportText { IsFlowVisible: true, FlowLabel: { } label }) scope.SpendWork(label.Length);
            }
        }
    }

    internal static ReportFlowSection Measure(ReportSection section, ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        const double noPageLimit = double.PositiveInfinity;
        double width = section.MeasurementWidth;
        var headerScope = section.PageBands?.HeaderRecordDataset is { } dataset
            ? scope.WithRecord(scope.Dataset(dataset).FirstOrDefault()) : scope;
        var header = ReportPaginator.MeasurePageBands(section.PageBands?.FirstPageHeader, headerScope, width, noPageLimit, token);
        var result = new ReportFlowSection(section, header, scope, token);
        string? footerDataset = section.PageBands?.FooterRecordDataset;
        var footerTable = footerDataset is null ? null : scope.Dataset(footerDataset).FirstOrDefault()?.Table;
        DataRow? footerRecord = null;
        foreach (var (item, _) in ReportPaginator.BodyItems(section, token)) {
            foreach (var band in item.Measure(scope, width, noPageLimit, token)) {
                scope.SpendWork(1);
                result.Add(band, scope, token);
                if (band.Record is { } record && ReferenceEquals(record.Table, footerTable)) footerRecord = record;
            }
        }
        var footerScope = footerDataset is null ? scope : scope.ForPageFooter(footerRecord);
        result.SetFooter(ReportPaginator.MeasurePageBands(section.PageBands?.Footer, footerScope, width, noPageLimit, token), scope, token);
        return result;
    }
}

internal readonly record struct ReportFlowPageSetup(double Width, double Height, double LeftMargin, double TopMargin,
    double RightMargin, double BottomMargin);

internal sealed record ReportFlowTableRow(string TableName, IReadOnlyList<double> ColumnWidths, IReadOnlyList<IReadOnlyList<ReportBand>> Cells) {
    internal IReadOnlyList<ReportFlowColumnGroup>? ColumnGroups { get; init; }
    /// <summary>Logical rows in this group, including the subtotal. Zero continues the previous heading.</summary>
    internal int GroupRows { get; init; }
}

internal sealed record ReportFlowColumnGroup(ReportBand Heading, int Span);
