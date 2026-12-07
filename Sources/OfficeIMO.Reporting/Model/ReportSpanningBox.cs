namespace OfficeIMO.Reporting.Model;

/// <summary>Defines an open-on-break frame whose corners are attached to two report bands.</summary>
internal record ReportSpanningBox(int StartBand, int EndBand, double Left, double Right,
    double StartOffset, double EndOffset, double Thickness);

/// <summary>A filled box that spans bands in the first-page report header.</summary>
internal sealed record ReportHeaderSpanningBox(int StartBand, int EndBand, double Left, double Right,
    double StartOffset, double EndOffset, double Thickness, int FillRgb, int StrokeRgb)
    : ReportSpanningBox(StartBand, EndBand, Left, Right, StartOffset, EndOffset, Thickness);

/// <summary>Resolves frames after header, body and footer bands have been placed.</summary>
internal sealed class ReportSpanningBoxPlacement {
    private readonly int _firstPage;
    private readonly ReportSection _section;
    private readonly HashSet<int> _anchorIds;
    private readonly Dictionary<int, PlacedAnchor> _anchors = new();
    private readonly List<PageBody> _bodies = new();

    internal ReportSpanningBoxPlacement(ReportSection section, int firstPage) {
        _section = section;
        _firstPage = firstPage;
        _anchorIds = new HashSet<int>(section.SpanningBoxes!.SelectMany(box => new[] { box.StartBand, box.EndBand }));
    }

    internal void Record(ReportBand band, double top, int page) {
        if (band.Anchors is null) return;
        foreach (var anchor in band.Anchors) {
            if (!_anchorIds.Contains(anchor.Id)) continue;
            if (_anchors.ContainsKey(anchor.Id)) throw Invalid("A box anchor appears more than once in the report section.");
            _anchors.Add(anchor.Id, new PlacedAnchor(page, _section.TopMargin + top + anchor.Top, anchor.Height));
        }
    }

    internal void EndPage(double headerBottom, double bodyBottom) =>
        _bodies.Add(new PageBody(_section.TopMargin + headerBottom, _section.TopMargin + bodyBottom));

    internal void Place(List<ReportPage> pages, ReportScope scope, CancellationToken token) {
        var drawings = new Dictionary<int, List<PlacedReportItem>>();
        foreach (var box in _section.SpanningBoxes!) {
            var start = Resolve(box.StartBand, box.StartOffset);
            var end = Resolve(box.EndBand, box.EndOffset);
            if (start.Page > end.Page) throw Invalid("A box ends on a page before its start.");

            double left = _section.LeftMargin + box.Left;
            double width = box.Right - box.Left;
            double halfStroke = box.Thickness / 2;
            double printableWidth = box is ReportHeaderSpanningBox ? _section.MeasurementWidth : _section.PrintableWidth;
            if (box.Left < 0 || !IsPositive(width) || box.Right > printableWidth + .001
                || !IsPositive(box.Thickness) || left - halfStroke < 0 || left + width + halfStroke > _section.Width) {
                throw Invalid("A box stroke exceeds the horizontal page bounds or has an invalid width.");
            }
            if (box is ReportHeaderSpanningBox headerBox) {
                token.ThrowIfCancellationRequested();
                double height = end.Top - start.Top;
                if (start.Page != _firstPage || end.Page != start.Page
                    || start.Top < halfStroke || end.Top + halfStroke > _section.Height
                    || height <= box.Thickness || width <= box.Thickness) {
                    throw Invalid("A filled report-header box exceeds its first-page bounds or has insufficient extent.");
                }
                scope.SpendWork(1);
                GetDrawings(start.Page).Add(new PlacedReportFilledBox(new ReportRectangle(left, start.Top, width, height), headerBox.FillRgb, 0) {
                    Stroke = new ReportBoxStroke(headerBox.StrokeRgb, box.Thickness)
                });
                continue;
            }
            scope.SpendWork(4L * (end.Page - start.Page + 1));
            for (int page = start.Page; page <= end.Page; page++) {
                token.ThrowIfCancellationRequested();
                var body = _bodies[page - _firstPage];
                double top = page == start.Page ? start.Top : body.Top;
                double bottom = page == end.Page ? end.Top : body.Bottom;
                double height = bottom - top;
                // An end band that moved to the next page can close the box at the top of that page's body. That final
                // fragment has no sides, only the bottom rule.
                bool closingFragment = page == end.Page && page != start.Page && Math.Abs(height) <= .001;
                if (!IsPositive(height) && !closingFragment) throw Invalid("A box has no vertical extent on one of its pages.");
                if (top < 0 || bottom > _section.Height || (page == start.Page && top - halfStroke < 0)
                    || (page == end.Page && bottom + halfStroke > _section.Height)) {
                    throw Invalid("A box stroke exceeds the vertical page bounds.");
                }

                var items = GetDrawings(page);
                if (!closingFragment) {
                    items.Add(new PlacedReportRule(new ReportRectangle(left, top, 0, height), box.Thickness));
                    items.Add(new PlacedReportRule(new ReportRectangle(left + width, top, 0, height), box.Thickness));
                }
                if (page == start.Page) items.Add(new PlacedReportRule(new ReportRectangle(left, top, width, 0), box.Thickness));
                if (page == end.Page) items.Add(new PlacedReportRule(new ReportRectangle(left, bottom, width, 0), box.Thickness));
            }
        }

        foreach (var entry in drawings) {
            token.ThrowIfCancellationRequested();
            var page = pages[entry.Key];
            scope.SpendWork(page.Items.Count);
            int leadingDrawings = page.LeadingAnchoredDrawings + entry.Value.Count;
            entry.Value.AddRange(page.Items);
            pages[entry.Key] = page with { Items = entry.Value.ToArray(), LeadingAnchoredDrawings = leadingDrawings };
        }

        List<PlacedReportItem> GetDrawings(int page) {
            if (!drawings.TryGetValue(page, out var items)) drawings.Add(page, items = new List<PlacedReportItem>());
            return items;
        }
    }

    private (int Page, double Top) Resolve(int id, double offset) {
        if (!_anchors.TryGetValue(id, out var anchor)) throw Invalid("A box anchor was not placed on the report.");
        if (double.IsNaN(offset) || offset < 0 || offset > anchor.Height + .001) {
            throw Invalid("A box corner lies outside its anchored band.");
        }
        return (anchor.Page, anchor.Top + offset);
    }

    private static bool IsPositive(double value) => value > 0 && !double.IsInfinity(value);

    private static ReportException Invalid(string message) => new("REPORT_DRAWING_BOUNDS", "Spanning box", message);

    private readonly record struct PlacedAnchor(int Page, double Top, double Height);
    private readonly record struct PageBody(double Top, double Bottom);
}
