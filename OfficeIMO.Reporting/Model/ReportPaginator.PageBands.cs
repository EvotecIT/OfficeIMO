using System.Data;

namespace OfficeIMO.Reporting.Model;

internal static partial class ReportPaginator {
    private static ReportBand ReserveFixedBands(IReadOnlyList<ReportItem> items, string location, ReportScope scope,
        CancellationToken token) {
        scope.SpendWork(items.Count);
        double height = 0;
        List<ReportBandAnchor>? anchors = null;
        foreach (var item in items) {
            token.ThrowIfCancellationRequested();
            if (item is not ReportPositionedBandItem { CanReserveHeight: true } positioned) {
                throw new ReportException("REPORT_PAGE_TOTAL_LAYOUT", location, "Page bands with deferred values must have a fixed height.");
            }
            if (positioned.IsSuppressed(scope, token)) continue;
            if (positioned.AnchorAt(height) is { } anchor) (anchors ??= new List<ReportBandAnchor>()).Add(anchor);
            height += item.Rectangle.Height;
        }
        return ReportBand.Space(height) with { Anchors = anchors };
    }

    private static void PlaceDeferredPageBands(List<ReportPage> pages, DeferredPageBands deferred, ReportScope scope,
        int logicalPages, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var pageScope = scope.ForPage(deferred.PageNumber, logicalPages, deferred.HorizontalPage);
        var page = pages[deferred.PageIndex];
        var items = new List<PlacedReportItem>();
        if (deferred.Header is { } headerItems) {
            var header = MeasurePageBands(headerItems, pageScope.WithRecord(deferred.HeaderRecord),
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
        pages[deferred.PageIndex] = page with { Items = items.ToArray() };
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
        double AvailableWidth, double AvailableHeight, double BodyBottom, IReadOnlyList<ReportItem>? Header,
        DataRow? HeaderRecord, bool Footer, DataRow? FooterRecord, bool IsFirstPage,
        ReportFlowSection? FlowHeader, ReportFlowSection? FlowFooter);
}
