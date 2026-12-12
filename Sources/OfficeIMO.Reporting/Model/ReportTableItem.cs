using System.Data;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportTableRow(double Height, IReadOnlyList<ReportItem> Cells);

internal sealed record ReportDetailSort(ReportExpression Value, bool Descending);

internal sealed record ReportRowGroup(string? Name, ReportExpression? Key, IReadOnlyList<ReportRowGroup> Children) {
    internal ReportDetailSort? Sort { get; init; }
    internal bool KeepTogether { get; init; }
    internal bool IsGroup => Name is not null;

    internal IEnumerable<IReadOnlyList<string>> LeafScopes(IReadOnlyList<string> containingScopes) {
        IReadOnlyList<string> current = Name is null ? containingScopes : containingScopes.Concat(new[] { Name }).ToArray();
        if (Children.Count == 0) {
            yield return current;
        } else {
            foreach (var child in Children) {
                foreach (var leaf in child.LeafScopes(current)) {
                    yield return leaf;
                }
            }
        }
    }
}

internal sealed class ReportTableItem : ReportItem {
    private readonly string? _dataset;
    private readonly string _name;
    private readonly IReadOnlyList<double> _columns;
    private readonly IReadOnlyList<ReportTableRow> _rows;
    private readonly IReadOnlyList<ReportRowGroup> _members;

    internal ReportTableItem(ReportRectangle rectangle, string name, string? dataset, IReadOnlyList<double> columns,
        IReadOnlyList<ReportTableRow> rows, IReadOnlyList<ReportRowGroup> members) : base(rectangle) {
        _dataset = dataset;
        _name = name;
        _columns = columns;
        _rows = rows;
        _members = members;
    }

    internal string Name => _name;
    internal string? Dataset => _dataset;
    internal IReadOnlyList<double> Columns => _columns;
    internal IReadOnlyList<ReportTableRow> Rows => _rows;
    internal IReadOnlyList<ReportRowGroup> Members => _members;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        if (Rectangle.Left + _columns.Sum() > availableWidth + 0.001) {
            throw new ReportException("REPORT_WIDTH_OVERFLOW", _name, "A table exceeds the report or cell width.");
        }

        var tableScope = scope.Child(_name, _dataset is null ? scope.Rows : scope.Dataset(_dataset));
        int rowIndex = 0;
        foreach (var member in _members) {
            foreach (var row in MeasureMember(member, tableScope, rowIndex, availableBandHeight, cancellationToken)) {
                yield return row;
            }

            rowIndex += LeafCount(member);
        }
    }

    private IEnumerable<ReportBand> MeasureMember(ReportRowGroup member, ReportScope scope, int rowIndex, double availableBandHeight,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!member.IsGroup) {
            foreach (var row in MeasureChildren(member, scope, rowIndex, availableBandHeight, cancellationToken)) {
                yield return row;
            }
            yield break;
        }

        if (member.Key is null) {
            var details = scope.Rows;
            if (member.Sort is { } sort && details.Count > 0) {
                var field = (ReportExpressionDefinition.Field)sort.Value.Definition!;
                var key = new ReportRecordSort(field.Name, sort.Descending, StringComparer.Create(scope.Culture, ignoreCase: true));
                details = ReportRecordOrdering.Apply(details, details[0].Table.Columns, [key], scope, cancellationToken);
            }
            foreach (DataRow detail in details) {
                foreach (var row in MeasureChildren(member, scope.Child(member.Name, new[] { detail }), rowIndex, availableBandHeight,
                    cancellationToken)) {
                    yield return row;
                }
            }
            yield break;
        }

        scope.SpendWork(scope.Rows.Count);
        var groups = scope.Rows.GroupBy(row =>
            member.Key.Evaluate(scope.Child(null, new[] { row }), cancellationToken));
        foreach (var group in groups) {
            foreach (var row in MeasureChildren(member, scope.Child(member.Name, group.ToArray()), rowIndex, availableBandHeight,
                cancellationToken)) {
                yield return row;
            }
        }
    }

    private IEnumerable<ReportBand> MeasureChildren(ReportRowGroup member, ReportScope scope, int rowIndex, double availableBandHeight,
        CancellationToken cancellationToken) {
        if (member.Children.Count == 0) {
            yield return MeasureRow(_rows[rowIndex], scope, availableBandHeight, cancellationToken);
            yield break;
        }

        // Preserve the individual flow rows and measure each expression once. Once a group
        // outgrows a whole page, release its prefix and let ordinary row pagination resume.
        List<ReportBand>? pending = member.KeepTogether ? new() : null;
        double height = 0;
        foreach (var child in member.Children) {
            foreach (var row in MeasureMember(child, scope, rowIndex, availableBandHeight, cancellationToken)) {
                if (pending != null) {
                    scope.SpendWork(1);
                    height += row.Height;
                    if (height <= availableBandHeight + .001) {
                        pending.Add(row);
                        continue;
                    }
                    foreach (var previous in pending) yield return previous;
                    pending = null;
                }
                yield return row;
            }
            rowIndex += LeafCount(child);
        }
        if (pending is { Count: > 0 }) {
            yield return pending[0] with { KeepHeight = height };
            for (int i = 1; i < pending.Count; i++) yield return pending[i];
        }
    }

    private ReportBand MeasureRow(ReportTableRow row, ReportScope scope, double availableBandHeight, CancellationToken cancellationToken) {
        scope.SpendWork(_columns.Count);
        CheckBandHeight(row.Height, availableBandHeight);
        double height = row.Height;
        double left = Rectangle.Left;
        var items = new List<PlacedReportItem>();
        var cells = scope.CaptureFlow ? new List<IReadOnlyList<ReportBand>>(_columns.Count) : null;
        for (int column = 0; column < _columns.Count; column++) {
            double top = 0;
            var cell = cells is not null ? new List<ReportBand>() : null;
            foreach (var band in row.Cells[column].Measure(scope, _columns[column], availableBandHeight, cancellationToken)) {
                cell?.Add(band.ForFlow());
                CheckBandHeight(top + band.Height, availableBandHeight);
                foreach (var item in band.Items) {
                    var position = item.Rectangle;
                    items.Add(item with { Rectangle = position with { Left = left + position.Left, Top = top + position.Top } });
                }
                top += band.Height;
            }

            if (cell is not null) cells!.Add(cell);
            height = Math.Max(height, top);
            left += _columns[column];
        }

        return new ReportBand(height, items) { FlowRow = cells is null ? null : new ReportFlowTableRow(_name, _columns, cells) };
    }

    private void CheckBandHeight(double height, double limit) {
        if (height > limit + 0.001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", _name, "A table row exceeds the available page height.");
        }
    }

    internal static int LeafCount(ReportRowGroup member) =>
        member.Children.Count == 0 ? 1 : member.Children.Sum(LeafCount);
}
