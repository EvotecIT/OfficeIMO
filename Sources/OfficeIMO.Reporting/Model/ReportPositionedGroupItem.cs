using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures the header, detail and footer bands of each evaluated record group.</summary>
internal sealed class ReportPositionedGroupItem : ReportItem {
    private readonly string _dataset;
    private readonly IReadOnlyList<ReportPositionedBandItem> _headers;
    private readonly IReadOnlyList<ReportPositionedBandItem> _details;
    private readonly IReadOnlyList<ReportPositionedBandItem> _footers;
    private readonly ReportPageBreak _betweenGroups;

    internal string Dataset => _dataset;
    internal IReadOnlyList<ReportPositionedBandItem> Headers => _headers;
    internal IReadOnlyList<ReportPositionedBandItem> Details => _details;
    internal IReadOnlyList<ReportPositionedBandItem> Footers => _footers;
    internal ReportPageBreak BetweenGroups => _betweenGroups;
    internal ReportExpression? BreakCondition { get; init; }
    // A nested layout has one header and footer per level, stored outermost first.
    internal IReadOnlyList<(bool RepeatHeader, bool KeepTogether)> Pagination { get; init; } = [];
    internal bool HasNestedBands => Pagination.Count > 1;
    internal double HierarchyIndent { get; init; }
    internal double? HierarchySeparatorContentBottom { get; init; }
    internal bool HeaderUsesFirstRecord { get; init; }
    internal bool KeepTogether => Pagination.Count > 0 && Pagination[0].KeepTogether;
    internal bool RepeatHeadersOnNewPage => Pagination.Any(level => level.RepeatHeader);
    internal bool HasContinuationFormula { get; init; }

    internal ReportPositionedGroupItem(string dataset, IReadOnlyList<ReportPositionedBandItem> headers,
        ReportPositionedBandItem detail, IReadOnlyList<ReportPositionedBandItem> footers,
        ReportPageBreak betweenGroups = ReportPageBreak.None)
        : this(dataset, headers, [detail], footers, betweenGroups) { }

    internal ReportPositionedGroupItem(string dataset, IReadOnlyList<ReportPositionedBandItem> headers,
        IReadOnlyList<ReportPositionedBandItem> details, IReadOnlyList<ReportPositionedBandItem> footers,
        ReportPageBreak betweenGroups = ReportPageBreak.None)
        : base(new ReportRectangle(0, 0, 0,
            headers.Sum(band => band.Rectangle.Height) + details.Sum(band => band.Rectangle.Height) + footers.Sum(band => band.Rectangle.Height))) {
        _dataset = dataset;
        _headers = headers;
        _details = details;
        _footers = footers;
        _betweenGroups = betweenGroups;
    }

    private ReportBand IndentHierarchyHeader(ReportBand band, double availableWidth, double availableHeight, double indent,
        ReportScope scope, CancellationToken token) {
        scope.SpendWork(band.Items.Count);
        var items = new PlacedReportItem[band.Items.Count];
        int separator = -1;
        double contentBottom = 0;
        for (int i = 0; i < items.Length; i++) {
            token.ThrowIfCancellationRequested();
            var item = band.Items[i];
            var box = item.Rectangle;
            double shadow = item is PlacedReportText text ? text.Appearance.ShadowOffset : 0;
            double width = box.Width;
            if (item is PlacedReportRule) {
                // A margin-to-margin separator starts at the new indent and keeps its right edge.
                separator = i;
                width -= indent;
            } else {
                contentBottom = Math.Max(contentBottom, box.Top + box.Height + shadow);
            }
            if (width <= 0 || box.Left + indent + width + shadow > availableWidth + .001) {
                throw new ReportException("REPORT_GROUP_HIERARCHY", "Group header", "The indented group exceeds the available width.");
            }
            items[i] = item with { Rectangle = box with { Left = box.Left + indent, Width = width } };
        }
        double height = band.Height;
        if (separator >= 0 && HierarchySeparatorContentBottom is double authoredBottom && contentBottom > authoredBottom) {
            // Reserve the original gap and bottom padding when the final text field grows.
            double shift = contentBottom - authoredBottom;
            var rule = items[separator];
            items[separator] = rule with { Rectangle = rule.Rectangle with { Top = rule.Rectangle.Top + shift } };
            height = Math.Max(height, _headers[0].Rectangle.Height + shift);
            if (height > availableHeight + .001) {
                throw new ReportException("REPORT_BAND_OVERFLOW", "Group header", "The growing group header exceeds the available height.");
            }
        }
        return band with { Items = items, Height = height };
    }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) =>
        MeasureGroups(scope, availableWidth, availableBandHeight, cancellationToken).SelectMany(bands => bands);

    internal IEnumerable<IEnumerable<ReportBand>> MeasureGroups(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        var pageBreak = ReportPageBreak.None;
        int groupNumber = 0;
        bool skipEmptySections = _details.Count > 1 || _details.Any(detail => detail.SuppressesIfBlank);
        foreach (var group in scope.RecordGroups(_dataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (BreakCondition is { } condition) {
                var first = scope.WithRecord(group.Rows.FirstOrDefault());
                pageBreak = condition.Evaluate(first, cancellationToken) switch {
                    true => _betweenGroups,
                    false => ReportPageBreak.None,
                    _ => throw new ReportException("REPORT_GROUP_BREAK", _dataset, "The page break needs a Boolean result.")
                };
            }
            yield return MeasureGroup(group, pageBreak, 0, null);
            pageBreak = _betweenGroups;
        }

        IEnumerable<ReportBand> MeasureGroup(ReportGroupResult group, ReportPageBreak pageBreak, int level,
            IEnumerable<ReportBand>? ancestors) {
            cancellationToken.ThrowIfCancellationRequested();
            var groupScope = scope.ForGroup(group, ++groupNumber);
            var headerScope = HeaderUsesFirstRecord ? groupScope.WithRecord(group.Rows.FirstOrDefault()) : groupScope;
            bool repeat = level < Pagination.Count && Pagination[level].RepeatHeader && (_details.Count != 0 || HasNestedBands);
            List<ReportBand>? repeatedHeaders = repeat && !HasContinuationFormula ? new() : null;
            int endHeader = HasNestedBands ? level + 1 : _headers.Count;
            bool started = false;
            foreach (var band in MeasureHeaders(headerScope)) {
                repeatedHeaders?.Add(band);
                yield return StartGroup(band with {
                    Record = group.Rows.FirstOrDefault(), RepeatedGroupHeaders = ancestors
                });
            }
            // Only evaluate the continuation variant when the paginator actually starts
            // another page. The flow projection has no repeated headers.
            IEnumerable<ReportBand>? continuation = ancestors;
            if (repeat) {
                IEnumerable<ReportBand> current = HasContinuationFormula ? MeasureHeaders(headerScope.ForRepeatedHeader()) : repeatedHeaders!;
                continuation = ancestors is null ? current : ancestors.Concat(current);
            }

            IEnumerable<ReportBand> MeasureHeaders(ReportScope context) {
                for (int i = level; i < endHeader; i++) {
                    var band = _headers[i].MeasureOnce(context, availableWidth, availableBandHeight, cancellationToken);
                    if (band.Height == 0) continue;
                    yield return group.HierarchyDepth is int depth
                        ? IndentHierarchyHeader(band, availableWidth, availableBandHeight, depth * HierarchyIndent, scope, cancellationToken)
                        : band;
                }
            }

            bool leaf = !HasNestedBands || level == _headers.Count - 1;
            if (!leaf) {
                foreach (var child in group.Children) {
                    var measured = MeasureGroup(child, ReportPageBreak.None, level + 1, continuation);
                    if (Pagination[level + 1].KeepTogether && !double.IsInfinity(availableBandHeight))
                        measured = ReportBand.KeepGroup(measured, availableBandHeight, scope, cancellationToken, moveOversized: true);
                    foreach (var band in measured) yield return StartGroup(band);
                }
            }
            var detailRows = !leaf || _details.Count == 0 ? Array.Empty<DataRow>() : group.Rows;
            foreach (var row in detailRows) {
                var rowScope = groupScope.WithRecord(row);
                foreach (var detail in _details) {
                    var band = detail.MeasureOnce(rowScope, availableWidth, availableBandHeight, cancellationToken);
                    if (skipEmptySections && band.Height == 0 && band.Items.Count == 0) continue;
                    yield return StartGroup(band with {
                        Record = row, RepeatedGroupHeaders = band.Height > 0 ? continuation : null
                    });
                }
            }
            int endFooter = HasNestedBands ? level + 1 : _footers.Count;
            for (int i = level; i < endFooter; i++) {
                var footer = _footers[i];
                var band = footer.MeasureOnce(groupScope, availableWidth, availableBandHeight, cancellationToken);
                if (skipEmptySections && band.Height == 0 && band.Items.Count == 0) continue;
                yield return StartGroup(band with {
                    Record = group.Rows.LastOrDefault(), RepeatedGroupHeaders = HasNestedBands && band.Height > 0 ? continuation : null
                });
            }

            // A suppressed header and any hidden leading rows occupy no space. Moving the first
            // visible band to a fresh page can repeat only the ancestors that have already started.
            ReportBand StartGroup(ReportBand band) {
                if (started || band.Height == 0) return band;
                started = true;
                if (pageBreak != ReportPageBreak.None) band = band with { PageBreak = pageBreak };
                if (band.RepeatedGroupHeaders is null || ReferenceEquals(band.RepeatedGroupHeaders, ancestors)) return band;
                return band with {
                    RepeatedGroupHeaders = ancestors,
                    Continuation = band.Continuation is { GroupHeaders: null } split
                        ? split with { GroupHeaders = band.RepeatedGroupHeaders } : band.Continuation
                };
            }
        }
    }
}
