namespace OfficeIMO.Reporting.Model;

/// <summary>Defines a rule from a repeated page band to the last occurrence of another band on that page.</summary>
internal sealed record ReportPageVerticalLine(int StartBand, int EndBand, int ReportFooterBand,
    double Left, double StartOffset, double EndOffset, double Thickness) {
    internal bool EndsOnBandEdge { get; init; }
    internal double EndAllowance => EndsOnBandEdge ? Thickness / 2 : 0;
}

/// <summary>Resolves each rule's endpoints from actual band placements on the current page.</summary>
/// <remarks>
/// A page without the starting band, such as a later page of a rule that starts in the first-page report header, starts the
/// rule at the top of the page body. A page without any end anchor (no ending band, report footer or page footer) has
/// nothing to close the rule against, so it omits the rule instead of failing the page.
/// </remarks>
internal sealed class ReportPageVerticalLinePlacement(IReadOnlyList<ReportPageVerticalLine> lines) {
    private readonly Dictionary<int, (PlacedBand First, PlacedBand Last)> _bands = new();

    internal void Record(ReportBand band, double top) {
        if (band.Anchors is null) return;
        foreach (var anchor in band.Anchors) {
            var placed = new PlacedBand(top + anchor.Top, anchor.Height);
            _bands[anchor.Id] = _bands.TryGetValue(anchor.Id, out var previous) ? (previous.First, placed) : (placed, placed);
        }
    }

    internal void EndPage(List<PlacedReportItem> items, ReportSection section, double bodyTop, double? pageFooterTop,
        ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        scope.SpendWork(lines.Count);
        var rules = new List<PlacedReportItem>(lines.Count);
        foreach (var line in lines) {
            token.ThrowIfCancellationRequested();
            double? end = _bands.TryGetValue(line.EndBand, out var target) ? Resolve(target.Last, line.EndOffset, line.EndAllowance)
                : _bands.TryGetValue(line.ReportFooterBand, out var reportFooter) ? reportFooter.First.Top : pageFooterTop;
            if (end is not double localBottom) continue;

            double top = section.TopMargin + (_bands.TryGetValue(line.StartBand, out var start)
                ? Resolve(start.First, line.StartOffset) : bodyTop);

            double bottom = section.TopMargin + localBottom;
            double x = section.LeftMargin + line.Left;
            double halfStroke = line.Thickness / 2;
            double availableWidth = section.Width - section.LeftMargin - section.RightMargin;
            if (!(line.Left >= 0 && line.Left <= availableWidth + .001 && line.Thickness > 0 &&
                x - halfStroke >= 0 && x + halfStroke <= section.Width)) {
                throw Invalid("The vertical rule exceeds the horizontal page bounds.");
            }
            if (!(bottom >= top && top - halfStroke >= 0 && bottom + halfStroke <= section.Height)) {
                throw Invalid("The vertical rule exceeds the vertical page bounds or has a reversed endpoint.");
            }
            if (bottom > top) {
                rules.Add(new PlacedReportRule(new ReportRectangle(x, top, 0, bottom - top), line.Thickness));
            }
        }
        _bands.Clear();

        if (rules.Count == 0) return;
        scope.SpendWork(items.Count);
        items.InsertRange(0, rules);
    }

    private static double Resolve(PlacedBand band, double offset, double allowance = 0) {
        if (!(offset >= 0 && offset <= band.Height + allowance + .001)) throw Invalid("A vertical rule endpoint lies outside its anchored band.");
        return band.Top + offset;
    }

    private static ReportException Invalid(string message) => new("REPORT_DRAWING_BOUNDS", "Vertical rule", message);

    private readonly record struct PlacedBand(double Top, double Height);
}
