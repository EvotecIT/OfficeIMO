using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures a fixed-height band of positioned items, optionally once per detail row.</summary>
internal sealed class ReportPositionedBandItem : ReportItem {
    private readonly IReadOnlyList<ReportTextItem> _items;
    private readonly string? _detailDataset;

    internal ReportPositionedBandItem(ReportRectangle rectangle, IReadOnlyList<ReportTextItem> items,
        string? detailDataset = null) : base(rectangle) {
        _items = items;
        _detailDataset = detailDataset;
    }

    internal ReportPositionedBandItem AtDesignTop(double top) =>
        new(Rectangle with { Top = top }, _items, _detailDataset);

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
        var text = new List<PlacedReportText>();
        foreach (var item in _items) {
            foreach (var band in item.Measure(scope, width, Rectangle.Height - item.Rectangle.Top, token)) {
                foreach (var placed in band.Text) {
                    text.Add(placed with { Rectangle = placed.Rectangle with { Top = placed.Rectangle.Top + item.Rectangle.Top } });
                }
            }
        }
        return new ReportBand(Rectangle.Height, text);
    }
}
