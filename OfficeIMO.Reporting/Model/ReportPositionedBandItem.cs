using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures a fixed-height band of positioned items, optionally once per detail row.</summary>
internal sealed class ReportPositionedBandItem : ReportItem {
    private readonly IReadOnlyList<ReportItem> _items;
    private readonly string? _detailDataset;
    private readonly bool _suppressIfBlank;
    private readonly int? _anchorId;
    private readonly ReportExpression? _suppress;
    private readonly bool _suppressedByDefault;
    private readonly string? _lastRecordDataset;

    internal ReportPositionedBandItem(ReportRectangle rectangle, IReadOnlyList<ReportItem> items,
        string? detailDataset = null, bool suppressIfBlank = false, int? anchorId = null,
        ReportExpression? suppress = null, bool suppressedByDefault = false, string? lastRecordDataset = null) : base(rectangle) {
        _items = items;
        _detailDataset = detailDataset;
        _suppressIfBlank = suppressIfBlank;
        _anchorId = anchorId;
        _suppress = suppress;
        _suppressedByDefault = suppressedByDefault;
        _lastRecordDataset = lastRecordDataset;
    }

    internal ReportPositionedBandItem AtDesignTop(double top, string? lastRecordDataset = null) =>
        new(Rectangle with { Top = top }, _items, _detailDataset, _suppressIfBlank, _anchorId,
            _suppress, _suppressedByDefault, lastRecordDataset ?? _lastRecordDataset) {
            PageBreakBefore = PageBreakBefore, RestartPageNumberAfter = RestartPageNumberAfter,
            BackgroundRgb = BackgroundRgb, Background = Background
        };

    internal ReportPageBreak PageBreakBefore { get; init; }
    internal bool RestartPageNumberAfter { get; init; }
    internal int? BackgroundRgb { get; init; }
    internal ReportExpression? Background { get; init; }
    internal bool CanReserveHeight => _detailDataset is null && !_suppressIfBlank && _suppress?.DependsOnPage != true;
    internal bool HasSectionSuppression => _suppress is not null || _suppressedByDefault;
    internal bool UsesLastRecord => _lastRecordDataset is not null;
    internal IReadOnlyList<ReportItem> Items => _items;
    internal string? DetailDataset => _detailDataset;
    internal bool SuppressesIfBlank => _suppressIfBlank;
    internal ReportBandAnchor? AnchorAt(double top) => _anchorId is int id ? new ReportBandAnchor(id, top, Rectangle.Height) : null;

    internal bool IsSuppressed(ReportScope scope, CancellationToken token) =>
        _suppress?.Evaluate(scope, token) as bool? ?? _suppressedByDefault;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        if (_detailDataset is null) {
            var record = _lastRecordDataset is { } dataset ? scope.Dataset(dataset).LastOrDefault() : null;
            yield return MeasureOnce(scope.WithRecord(record), availableWidth, availableBandHeight, cancellationToken) with { Record = record };
            yield break;
        }

        foreach (DataRow row in scope.Dataset(_detailDataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return MeasureOnce(scope.WithRecord(row), availableWidth, availableBandHeight, cancellationToken) with { Record = row };
        }
    }

    internal ReportBand MeasureOnce(ReportScope scope, double width, double availableBandHeight, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (IsSuppressed(scope, token)) return ReportBand.Space(0);
        if (Rectangle.Height > availableBandHeight + 0.001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "A positioned report band is taller than the available page area.");
        }
        scope.SpendWork(_items.Count);
        var items = new List<PlacedReportItem>();
        foreach (var item in _items) {
            foreach (var band in item.Measure(scope, width, Rectangle.Height - item.Rectangle.Top, token)) {
                foreach (var placed in band.Items) {
                    items.Add(placed with { Rectangle = placed.Rectangle with { Top = placed.Rectangle.Top + item.Rectangle.Top } });
                }
            }
        }
        if (_suppressIfBlank && items.All(item => item is PlacedReportText { Value.Length: 0, Appearance.Frame: false,
                Appearance.BackgroundRgb: null, Decoration: var decoration }
            && decoration == default && (!scope.OmitPageFields || item is PlacedReportText { DependsOnPage: false }))) {
            return ReportBand.Space(0);
        }
        int? rgb = Background?.Evaluate(scope, token) as int? ?? BackgroundRgb;
        if (rgb is >= 0) {
            scope.SpendWork(1);
            items.Insert(0, new PlacedReportFilledBox(new ReportRectangle(0, 0, width, Rectangle.Height), rgb.Value, 0) {
                IsSectionBackground = true
            });
        }
        var anchors = AnchorAt(0) is { } anchor ? new[] { anchor } : null;
        return new ReportBand(Rectangle.Height, items, PageBreakBefore, anchors) {
            RestartPageNumberAfter = RestartPageNumberAfter
        };
    }
}
