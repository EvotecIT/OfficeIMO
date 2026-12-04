using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures a fixed-height band of positioned items, optionally once per detail row.</summary>
internal sealed class ReportPositionedBandItem : ReportItem {
    private readonly IReadOnlyList<ReportItem> _items;
    private readonly string? _detailDataset;
    private readonly bool _suppressIfBlank;
    private readonly int? _anchorId;

    internal ReportPositionedBandItem(ReportRectangle rectangle, IReadOnlyList<ReportItem> items,
        string? detailDataset = null, bool suppressIfBlank = false, int? anchorId = null) : base(rectangle) {
        _items = items;
        _detailDataset = detailDataset;
        _suppressIfBlank = suppressIfBlank;
        _anchorId = anchorId;
    }

    internal ReportPositionedBandItem AtDesignTop(double top) =>
        new(Rectangle with { Top = top }, _items, _detailDataset, _suppressIfBlank, _anchorId);

    internal bool HasFixedHeight => _detailDataset is null && !_suppressIfBlank;
    internal IReadOnlyList<ReportItem> Items => _items;
    internal string? DetailDataset => _detailDataset;
    internal bool SuppressesIfBlank => _suppressIfBlank;
    internal ReportBandAnchor? AnchorAt(double top) => _anchorId is int id ? new ReportBandAnchor(id, top, Rectangle.Height) : null;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        if (_detailDataset is null) {
            yield return MeasureOnce(scope, availableWidth, availableBandHeight, cancellationToken);
            yield break;
        }

        foreach (DataRow row in scope.Dataset(_detailDataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return MeasureOnce(scope.Child(null, new[] { row }), availableWidth, availableBandHeight, cancellationToken);
        }
    }

    internal ReportBand MeasureOnce(ReportScope scope, double width, double availableBandHeight, CancellationToken token) {
        token.ThrowIfCancellationRequested();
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
        var anchors = AnchorAt(0) is { } anchor ? new[] { anchor } : null;
        return new ReportBand(Rectangle.Height, items, Anchors: anchors);
    }
}
