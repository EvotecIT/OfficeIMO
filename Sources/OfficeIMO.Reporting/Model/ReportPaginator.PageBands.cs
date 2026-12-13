using System.Data;

namespace OfficeIMO.Reporting.Model;

internal static partial class ReportPaginator {
    private static ReportBand ReserveFixedBands(IReadOnlyList<ReportItem> items, string location, ReportScope scope,
        double width, double availableHeight, CancellationToken token) {
        scope.SpendWork(items.Count);
        double height = 0;
        List<ReportBandAnchor>? anchors = null;
        foreach (var item in items) {
            token.ThrowIfCancellationRequested();
            if (item is ReportPositionedBandItem { ReservesMeasuredHeight: true } growing) {
                height += MeasureReservation(growing, scope, width, availableHeight - height, token);
                continue;
            }
            if (item is not ReportPositionedBandItem { CanReserveHeight: true } positioned) {
                throw new ReportException("REPORT_PAGE_TOTAL_LAYOUT", location, "Page bands with deferred values must have a fixed height.");
            }
            if (positioned.IsSuppressed(scope, token)) continue;
            if (positioned.AnchorAt(height) is { } anchor) (anchors ??= new List<ReportBandAnchor>()).Add(anchor);
            height += item.Rectangle.Height;
        }
        return ReportBand.Space(height) with { Anchors = anchors };
    }

    // The final page count is unknown here. Placement measures the band again and rejects a different height.
    private static double MeasureReservation(ReportPositionedBandItem band, ReportScope scope, double width, double height,
        CancellationToken token) => band.Measure(scope.ForPage(scope.PageNumber, 1), width, height, token).Single().Height;

    private static void PlaceDeferredPageBands(List<ReportPage> pages, DeferredPageBands deferred, ReportScope scope,
        int logicalPages, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var pageScope = scope.ForPage(deferred.PageNumber, logicalPages, deferred.HorizontalPage);
        var page = pages[deferred.PageIndex];
        var items = new List<PlacedReportItem>();
        if (deferred.Header is { } headerReservation) {
            var header = headerReservation.Measure(pageScope.WithRecord(deferred.HeaderRecord),
                deferred.AvailableWidth, deferred.AvailableHeight, token);
            if (deferred.HorizontalPage > 1) header = HorizontalFurniture(header);
            deferred.FlowHeader?.SetHeader(header, scope, token);
            items.AddRange(page.Items.Take(page.LeadingAnchoredDrawings));
            Append(items, header, deferred.Section, 0, scope, repeat: !deferred.IsFirstPage);
            items.AddRange(page.Items.Skip(page.LeadingAnchoredDrawings));
        } else {
            items.AddRange(page.Items);
        }
        if (deferred.Footer) {
            var footerScope = deferred.Section.PageBands!.FooterRecordDataset is null
                ? pageScope : pageScope.ForPageFooter(deferred.FooterRecord);
            var footer = MeasureReservedFooter(deferred.Section, footerScope,
                deferred.AvailableWidth, deferred.AvailableHeight, deferred.BodyBottom, token);
            if (deferred.HorizontalPage > 1) footer = HorizontalFurniture(footer);
            deferred.FlowFooter?.SetFooter(footer, scope, token);
            Append(items, footer, deferred.Section, deferred.BodyBottom, scope, repeat: true);
        }
        if (deferred.Section.PageBands?.HasDeferredDetailText == true) {
            scope.SpendWork(items.Count);
            for (int i = 0; i < items.Count; i++) {
                token.ThrowIfCancellationRequested();
                if (items[i] is not PlacedReportText { DeferredDetailText: { } counter } placeholder) continue;
                var band = counter.Measure(pageScope, deferred.AvailableWidth, deferred.AvailableHeight, token).Single();
                var text = (PlacedReportText)band.Items.Single();
                items[i] = text with { Rectangle = placeholder.Rectangle };
            }
        }
        pages[deferred.PageIndex] = page with { Items = items.ToArray() };
    }

    private static DeferredHeader ReserveHeader(IReadOnlyList<ReportItem> items, ReportScope scope, double width, double height,
        CancellationToken token) {
        scope.SpendWork(items.Count);
        var stack = new PageBandStack();
        var bands = new List<HeaderBand>(items.Count);
        foreach (var item in items) {
            token.ThrowIfCancellationRequested();
            if (item is not ReportPositionedBandItem { DetailDataset: null } positioned) throw UnqualifiedHeader();
            if (!positioned.UsesPageCount) {
                var measured = positioned.Measure(scope, width, height - stack.Height, token).Single();
                bands.Add(new HeaderBand(measured, null));
                stack.Add(measured, includeItems: false);
            } else {
                if (positioned.ReservesMeasuredHeight) {
                    var space = ReportBand.Space(MeasureReservation(positioned, scope, width, height - stack.Height, token));
                    bands.Add(new HeaderBand(space, positioned));
                    stack.Add(space);
                    continue;
                }
                if (!positioned.CanReserveHeaderHeight) throw UnqualifiedHeader();
                if (positioned.IsSuppressed(scope, token)) continue;
                var reserved = ReportBand.Space(positioned.Rectangle.Height) with {
                    Anchors = positioned.AnchorAt(0) is { } anchor ? [anchor] : null
                };
                bands.Add(new HeaderBand(reserved, positioned));
                stack.Add(reserved);
            }
        }
        return new DeferredHeader(stack.Build(), bands);

        static ReportException UnqualifiedHeader() => new("REPORT_PAGE_TOTAL_LAYOUT", "Header",
            "A page header band that uses the final page count must have a fixed height.");
    }

    private sealed record HeaderBand(ReportBand Measured, ReportPositionedBandItem? Pending);

    private sealed record DeferredHeader(ReportBand Placeholder, IReadOnlyList<HeaderBand> Bands) {
        // The placeholder carries no items, so a header that paints only after pagination still makes the page non-blank.
        internal bool PaintsLater => Placeholder.UnderlayBottom > 0
            || Bands.Any(band => band.Pending is not null || band.Measured.Items.Count != 0);

        internal ReportBand Measure(ReportScope scope, double width, double height, CancellationToken token) {
            var stack = new PageBandStack();
            foreach (var band in Bands) {
                token.ThrowIfCancellationRequested();
                var measured = band.Pending is { } pending
                    ? pending.Measure(scope, width, height - stack.Height, token).Single()
                    : band.Measured;
                if (Math.Abs(measured.Height - band.Measured.Height) > .001) {
                    throw new ReportException("REPORT_PAGE_TOTAL_LAYOUT", "Header", "A page header band changed height after pagination.");
                }
                stack.Add(measured);
            }
            return stack.Build();
        }
    }

    private sealed class PageBandStack {
        private readonly List<PlacedReportItem> _items = new();
        private List<ReportBandAnchor>? _anchors;

        internal double Height { get; private set; }
        private double UnderlayBottom { get; set; }

        internal void Add(ReportBand band, bool includeItems = true) {
            if (band.UnderlayBottom > 0) UnderlayBottom = Math.Max(UnderlayBottom, Height + band.UnderlayBottom);
            if (band.Anchors is not null) {
                _anchors ??= new List<ReportBandAnchor>();
                foreach (var anchor in band.Anchors) _anchors.Add(anchor with { Top = Height + anchor.Top });
            }
            if (includeItems) {
                foreach (var placed in band.Items) {
                    _items.Add(placed with { Rectangle = placed.Rectangle with { Top = Height + placed.Rectangle.Top } });
                }
            }
            Height += band.Height;
        }

        internal ReportBand Build() => new(Height, _items, Anchors: _anchors) { UnderlayBottom = UnderlayBottom };
    }

    private static ReportBand MeasureReservedFooter(ReportSection section, ReportScope scope, double width, double height,
        double bodyBottom, CancellationToken token) {
        var footer = MeasurePageBands(section.PageBands!.Footer, scope, width, height, token);
        if (Math.Abs(footer.Height - (height - bodyBottom)) > .001) {
            throw new ReportException("REPORT_PAGE_FOOTER_LAYOUT", "Footer", "The page footer height changed after pagination.");
        }
        return footer;
    }

    private readonly record struct DeferredPageBands(ReportSection Section, int PageIndex, int PageNumber, int HorizontalPage,
        double AvailableWidth, double AvailableHeight, double BodyBottom, DeferredHeader? Header,
        DataRow? HeaderRecord, bool Footer, DataRow? FooterRecord, bool IsFirstPage,
        ReportFlowSection? FlowHeader, ReportFlowSection? FlowFooter);
}
