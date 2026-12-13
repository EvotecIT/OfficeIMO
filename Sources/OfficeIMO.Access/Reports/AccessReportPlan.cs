using System.Collections.ObjectModel;
using System.Globalization;

namespace OfficeIMO.Access {
    /// <summary>A snapshot of a validated report. Evaluates and paginates supplied records without database access.</summary>
    public sealed partial class AccessReportPlan {
        /// <summary>The native layout, including page headers and footers for a paginator.</summary>
        public AccessDesignerNode Definition { get; }
        /// <summary>Repeating page header in twips, or null when the report has no page sections.</summary>
        public AccessDesignerNode? PageHeader => _sections.TryGetValue(AccessSection.PageHeader, out var header) ? header : null;
        /// <summary>Repeating page footer in twips, or null when the report has no page sections.</summary>
        public AccessDesignerNode? PageFooter => _sections.TryGetValue(AccessSection.PageFooter, out var footer) ? footer : null;
        /// <summary>Whether a page expression uses [Pages], requiring bounded buffering before the first page is returned.</summary>
        public bool RequiresPageCount { get; }
        /// <summary>Case-insensitive input schema for bindings, expressions, grouping and sorting.</summary>
        public IReadOnlyDictionary<string, AccessDataType> RequiredFields { get; }
        /// <summary>Whether the caller must supply saved SELECT, two-table join or UNION results.</summary>
        public bool IsQuery { get; }
        /// <summary>Local table, saved SELECT, two-table join or UNION whose records the caller must supply.</summary>
        public string RecordSource { get; }
        /// <summary>Ascending group field, or null for an ungrouped report.</summary>
        public string? GroupField { get; }
        /// <summary>Page break policy for the group heading.</summary>
        public AccessGroupKeepTogether KeepTogether { get; }
        /// <summary>Whether the entire fixed-height Detail section stays on one page, including its blank tail.</summary>
        public bool KeepDetailTogether { get; }
        /// <summary>Ascending detail key within each group, or null for unspecified detail order.</summary>
        public string? OrderField { get; }

        private const int MaximumRows = 1_000_000;

        /// <summary>Buffers validated row snapshots in ascending report order, nulls first.
        /// Equal keys retain input order. Supply a limit from one to one million rows.</summary>
        public IReadOnlyList<IReadOnlyDictionary<string, object?>> SortRows(
            IEnumerable<IReadOnlyDictionary<string, object?>> rows, int maxRows, CancellationToken cancellationToken = default) {
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            if (maxRows < 1 || maxRows > MaximumRows) throw new ArgumentOutOfRangeException(nameof(maxRows));
            cancellationToken.ThrowIfCancellationRequested();
            var inputs = new AccessExpressionContext(CultureInfo.InvariantCulture, default);
            var records = new List<(object? Group, object? Detail, int Index, IReadOnlyDictionary<string, object?> Values)>();
            foreach (var values in rows) {
                cancellationToken.ThrowIfCancellationRequested();
                if (records.Count == maxRows) throw new InvalidOperationException($"Report sorting exceeded {maxRows} rows.");
                var row = ValidateInput(inputs, values, records.Count + 1);
                records.Add((GroupField == null ? null : SortKey(row.Resolve(GroupField)),
                    OrderField == null ? null : SortKey(row.Resolve(OrderField)), records.Count, row.Fields));
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (GroupField != null || OrderField != null) {
                try {
                    records.Sort((a, b) => {
                        cancellationToken.ThrowIfCancellationRequested();
                        int order = CompareKeys(a.Group, b.Group);
                        if (order == 0) order = CompareKeys(a.Detail, b.Detail);
                        return order == 0 ? a.Index.CompareTo(b.Index) : order;
                    });
                } catch (InvalidOperationException ex) when (ex.InnerException is OperationCanceledException && cancellationToken.IsCancellationRequested) {
                    // List.Sort wraps exceptions raised by the comparison delegate.
                    throw new OperationCanceledException(cancellationToken);
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            return records.Select(r => r.Values).ToArray();
        }

        private AccessExpressionContext ValidateInput(AccessExpressionContext inputs, IReadOnlyDictionary<string, object?>? values, int count) {
            if (values == null) throw new ArgumentException($"Missing row {count}.", "rows");
            var row = new AccessExpressionContext(inputs, values);
            row.ValidateRow(RequiredFields, count, "rows");
            return row;
        }

        /// <summary>Streams report and group sections around the supplied details in caller order. Supply ascending group and detail keys with nulls first.</summary>
        public IEnumerable<AccessReportSection> Evaluate(string recordSource, IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            CultureInfo culture, DateTime asOf, CancellationToken cancellationToken = default) {
            if (!RecordSource.Equals(recordSource, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException($"Supply records for {RecordSource}.", nameof(recordSource));
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            cancellationToken.ThrowIfCancellationRequested();
            var inputs = new AccessExpressionContext(culture, asOf);
            return Read(rows, inputs, cancellationToken);
        }

        private IEnumerable<AccessReportSection> Read(IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            AccessExpressionContext inputs, CancellationToken cancellation) {
            cancellation.ThrowIfCancellationRequested();
            AccessAggregateScope.Group? Totals(AccessSection section) =>
                _sections.TryGetValue(section, out var band)
                    ? new AccessAggregateScope.Group(band.Children.Where(c => _expressions.ContainsKey(c.Name!))
                        .Select(c => _expressions[c.Name!]), cancellation)
                    : null;
            var totals = Totals(AccessSection.GroupFooter);
            var grand = Totals(AccessSection.ReportFooter);
            if (grand != null) yield return EvaluateSection(AccessSection.ReportHeader, inputs, null, null, cancellation);
            AccessExpressionContext? previous = null;
            object? key = null, lastGroup = null, lastOrder = null;
            int count = 0;
            foreach (var values in rows) {
                cancellation.ThrowIfCancellationRequested();
                if (++count > MaximumRows) throw new InvalidOperationException("A report cannot exceed one million rows.");
                var row = ValidateInput(inputs, values, count);
                grand?.Add(row);
                var current = GroupField == null ? null : row.Resolve(GroupField);
                var groupKey = SortKey(current);
                int groupOrder = CompareKeys(groupKey, lastGroup);
                lastGroup = groupKey;
                if (OrderField != null) {
                    var order = SortKey(row.Resolve(OrderField));
                    if (groupOrder == 0 && CompareKeys(order, lastOrder) < 0)
                        throw new ArgumentException($"Order records by [{OrderField}] ascending within each group, nulls first. Invalid row {count}.", nameof(rows));
                    lastOrder = order;
                }
                if (GroupField != null) {
                    if (groupOrder < 0)
                        throw new ArgumentException($"Order records by [{GroupField}] ascending, nulls first. Invalid row {count}.", nameof(rows));
                    if (previous == null || groupOrder != 0) {
                        if (previous != null && totals != null)
                            yield return EvaluateSection(AccessSection.GroupFooter, previous, key, totals.Finish(), cancellation);
                        key = current;
                        yield return EvaluateSection(AccessSection.GroupHeader, row, key, null, cancellation);
                    }
                    totals?.Add(row);
                    previous = row;
                }
                yield return EvaluateSection(AccessSection.Detail, row, key, null, cancellation);
                cancellation.ThrowIfCancellationRequested();
            }
            cancellation.ThrowIfCancellationRequested();
            if (previous != null && totals != null)
                yield return EvaluateSection(AccessSection.GroupFooter, previous, key, totals.Finish(), cancellation);
            if (grand != null)
                yield return EvaluateSection(AccessSection.ReportFooter, inputs, null, grand.Finish(), cancellation);
        }

        // Keep the original value for drawing and section metadata. Validate even
        // the first row and the first detail of every new group.
        private static object? SortKey(object? value) => value is string text ? AccessNativeWriter.ReportTextKey(text) : value;

        // ValidateRow guarantees both values have the declared field type. Keep the
        // native precision, including time-of-day and the fourth Currency digit.
        private static int CompareKeys(object? current, object? previous) =>
            current == null ? (previous == null ? 0 : -1) :
            previous == null ? 1 :
            current is byte[] key ? AccessNativeWriter.CompareBytes(key, (byte[])previous) :
            current is DateTime date ? AccessExpression.CompareDates(date, (DateTime)previous) :
            ((IComparable)current).CompareTo(previous);

        private AccessReportSection EvaluateSection(AccessSection section, AccessExpressionContext row, object? key,
            AccessAggregateScope? scope, CancellationToken cancellation) {
            cancellation.ThrowIfCancellationRequested();
            var context = scope == null ? row : new AccessExpressionContext(row, null, scope);
            var layout = _sections[section];
            var values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (var control in layout.Children) {
                cancellation.ThrowIfCancellationRequested();
                values.Add(control.Name!, control.NativeKind == 103 ? null : control.Caption ?? (_expressions.TryGetValue(control.Name!, out var expression)
                    ? expression.Evaluate(context) : row.Resolve(control.ControlSource!)));
            }
            return new AccessReportSection(section, layout, key, new ReadOnlyDictionary<string, object?>(values));
        }
    }

    /// <summary>One logical section occurrence before pagination, with evaluated values keyed by control name.</summary>
    public sealed class AccessReportSection {
        internal AccessReportSection(AccessSection section, AccessDesignerNode layout, object? key, IReadOnlyDictionary<string, object?> values) {
            Section = section;
            Layout = layout;
            GroupKey = key;
            Values = values;
        }

        /// <summary>Role of this section.</summary>
        public AccessSection Section { get; }
        /// <summary>Section height and control positions in twips.</summary>
        public AccessDesignerNode Layout { get; }
        /// <summary>Grouping value (Int32 including widened Byte and Int16, Single, Double, Decimal or DateTime), null for the null group or an ungrouped report. See <see cref="AccessReportPlan.RequiredFields"/> for the declared field type.</summary>
        public object? GroupKey { get; }
        /// <summary>Static captions, bound values and expression results before display formatting.</summary>
        public IReadOnlyDictionary<string, object?> Values { get; }
    }
}
