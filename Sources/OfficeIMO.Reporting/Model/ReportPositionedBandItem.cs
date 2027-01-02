using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures a band of positioned items, optionally once per detail row.</summary>
internal sealed class ReportPositionedBandItem : ReportItem {
    private readonly IReadOnlyList<ReportItem> _items;
    private readonly string? _detailDataset;
    private readonly bool _suppressIfBlank;
    private readonly int? _anchorId;
    private readonly ReportExpression? _suppress;
    private readonly bool _suppressedByDefault;
    private readonly string? _lastRecordDataset;
    private readonly bool _hasGrowingItems;
    private readonly bool _itemsUsePageCount;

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
        _hasGrowingItems = items.Any(Grows);
        _itemsUsePageCount = items.OfType<ReportTextItem>().Any(item => item.UsesPageCount);
    }

    internal ReportPositionedBandItem AtDesignTop(double top, string? lastRecordDataset = null) =>
        new(Rectangle with { Top = top }, _items, _detailDataset, _suppressIfBlank, _anchorId,
            _suppress, _suppressedByDefault, lastRecordDataset ?? _lastRecordDataset) {
            PageBreakBefore = PageBreakBefore, RestartPageNumberAfter = RestartPageNumberAfter,
            PrintAtPageBottom = PrintAtPageBottom, EvaluateOnPlacementPage = EvaluateOnPlacementPage,
            HidesContent = HidesContent, UnderlaysFollowing = UnderlaysFollowing, BackgroundRgb = BackgroundRgb, Background = Background
        };

    internal ReportPageBreak PageBreakBefore { get; init; }
    internal bool RestartPageNumberAfter { get; init; }
    internal bool PrintAtPageBottom { get; init; }
    internal bool UnderlaysFollowing { get; init; }
    internal bool EvaluateOnPlacementPage { get; init; }
    internal int? BackgroundRgb { get; init; }
    internal ReportExpression? Background { get; init; }
    /// <summary>Leaves the band empty on selected pages while it keeps its height.</summary>
    internal ReportExpression? HidesContent { get; init; }
    /// <summary>The band can grow, so its height is measured before the final page count is known.</summary>
    internal bool ReservesMeasuredHeight { get; init; }
    private bool HasFixedHeight => !_hasGrowingItems && _detailDataset is null && !_suppressIfBlank;
    internal bool CanReserveHeight => HasFixedHeight && !VisibilityDependsOnPage;
    internal bool CanReserveHeaderHeight => HasFixedHeight && _suppress?.DependsOnPageCount != true;
    internal bool UsesPageCount => _itemsUsePageCount || _suppress?.DependsOnPageCount == true || Background?.DependsOnPageCount == true
        || HidesContent?.DependsOnPageCount == true;
    internal bool HasSectionSuppression => _suppress is not null || _suppressedByDefault;
    internal ReportExpression? SectionSuppression => _suppress;
    internal bool SectionSuppressedByDefault => _suppressedByDefault;
    internal bool UsesLastRecord => _lastRecordDataset is not null;
    internal string? LastRecordDataset => _lastRecordDataset;
    internal bool VisibilityDependsOnPage => _suppress?.DependsOnPage == true;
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
            yield return MeasureOnce(scope.WithRecord(record), availableWidth, availableBandHeight, cancellationToken);
            yield break;
        }

        foreach (DataRow row in scope.Dataset(_detailDataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            var band = MeasureOnce(scope.WithRecord(row), availableWidth, availableBandHeight, cancellationToken);
            if (_suppressIfBlank && band.Height == 0 && band.Items.Count == 0) continue;
            yield return band with { Record = row };
        }
    }

    internal ReportBand MeasureOnce(ReportScope scope, double width, double availableBandHeight, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (IsSuppressed(scope, token)) return ReportBand.Space(0);
        bool exceedsPageHeight = !UnderlaysFollowing && Rectangle.Height > availableBandHeight + 0.001;
        if (exceedsPageHeight && !_suppressIfBlank) throw BandOverflow();
        scope.SpendWork(_items.Count);
        var items = new List<PlacedReportItem>();
        double height = Rectangle.Height;
        double growingHeightLimit = Math.Max(availableBandHeight, Rectangle.Height);
        ReportBandContinuation? continuation = null;
        foreach (var item in _items) {
            bool grows = Grows(item);
            double itemHeightLimit = (grows ? growingHeightLimit : Rectangle.Height) - item.Rectangle.Top;
            var measured = item is ReportSubreportItem { CanContinue: true } child && _items.Count == 1
                && !PrintAtPageBottom && !RestartPageNumberAfter && BackgroundRgb is null && Background is null
                ? child.Measure(scope, width, itemHeightLimit, token, allowContinuation: true)
                : item.Measure(scope, width, itemHeightLimit, token);
            foreach (var band in measured) {
                if (grows) height = Math.Max(height, item.Rectangle.Top + band.Height);
                if (band.Continuation is { } cuts) continuation = cuts with { TopOffset = item.Rectangle.Top };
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
        if (exceedsPageHeight) throw BandOverflow();
        if (HidesContent?.Evaluate(scope, token) is true) return ReportBand.Space(height);
        int? rgb = Background?.Evaluate(scope.WithCurrentFieldValue(null, defaultColorRgb: BackgroundRgb), token) as int? ?? BackgroundRgb;
        if (rgb is >= 0) {
            scope.SpendWork(1);
            items.Insert(0, new PlacedReportFilledBox(new ReportRectangle(0, 0, width, height), rgb.Value, 0) {
                IsSectionBackground = true
            });
        }
        var anchors = _anchorId is int id ? new[] { new ReportBandAnchor(id, 0, height) } : null;
        return new ReportBand(UnderlaysFollowing ? 0 : height, items, PageBreakBefore, anchors) {
            RestartPageNumberAfter = RestartPageNumberAfter,
            Continuation = continuation,
            UnderlayBottom = UnderlaysFollowing && items.Count != 0 ? items.Max(PaintedBottom) : 0
        };
    }

    private static double PaintedBottom(PlacedReportItem item) {
        double extra = item switch {
            PlacedReportText text => text.Appearance.ShadowOffset,
            PlacedReportFilledBox box => (box.Stroke?.Thickness ?? 0) / 2,
            PlacedReportRule rule => rule.Thickness / 2,
            _ => 0
        };
        return item.Rectangle.Top + item.Rectangle.Height + extra;
    }

    private static bool Grows(ReportItem item) => item is ReportTextItem { Grows: true } or ReportSubreportItem;

    private static ReportException BandOverflow() =>
        new("REPORT_BAND_OVERFLOW", "Page", "A positioned report band is taller than the available page area.");
}
