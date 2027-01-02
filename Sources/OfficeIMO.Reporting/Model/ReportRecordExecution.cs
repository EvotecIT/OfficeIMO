using System.Data;
using System.Globalization;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportRecordGroup(string Field, StringComparer Comparer, Func<string, string>? OrderKey = null) {
    internal string? ParentIdField { get; init; }
    internal ReportRecordGroup? Child { get; init; }
    internal bool IgnoresSortPunctuation { get; init; }
    internal ReportDistinctGroupSelection? DistinctSelection { get; init; }
    internal ReportGroupMinimum? Minimum { get; init; }
    internal ReportTopGroups? TopGroups { get; init; }
    internal ReportNamedCurrencyGroups? NamedCurrency { get; init; }
    internal bool IsCalendarMonth { get; init; }
    internal bool IsCalendarWeek { get; init; }
    internal ReportExpression? NumericKey { get; init; }
}
internal sealed record ReportDistinctGroupSelection(int Level, int SummaryIndex, int Threshold);
internal sealed record ReportGroupMinimum(string Field, decimal Amount);
internal sealed record ReportTopGroups(string SummaryField, int Count);
internal abstract record ReportRecordSelection(string Field) {
    internal sealed record NotNull(string Name) : ReportRecordSelection(Name);
    internal sealed record TextEquals(string Name, string Value) : ReportRecordSelection(Name);
    internal sealed record TextEqualsParameter(string Name, string Parameter) : ReportRecordSelection(Name);
    internal sealed record TextContainsPatternParameter(string Name, string Parameter) : ReportRecordSelection(Name);
    internal sealed record LinkedIntegerEquals(string Name, string Parameter) : ReportRecordSelection(Name);
    internal sealed record NumberAtLeastParameter(string Name, string Parameter) : ReportRecordSelection(Name);
    internal sealed record TextSet(string Name, IReadOnlyList<string> Values, string? AmountField, decimal Minimum)
        : ReportRecordSelection(Name);
    internal sealed record RowPredicate(string Name, ReportExpressionDefinition Test) : ReportRecordSelection(Name);
    internal sealed record RuntimePredicate(string Name) : ReportRecordSelection(Name);
    internal sealed record OptionalConjunction(IReadOnlyList<OptionalMembership> Clauses) : ReportRecordSelection(Clauses[0].Field);
    internal sealed record OptionalMembership(string Field, string Parameter, bool IsCalendarDate);
}
internal enum ReportSummaryOperation {
    Sum, Average, SampleStandardDeviation, Maximum, Minimum, Count, DistinctCount,
    PopulationStandardDeviation, SampleVariance, PopulationVariance, Median, Percentile, NthLargest, NthSmallest,
    MostFrequent, WeightedAverage, Correlation, Covariance
}

internal sealed record ReportRecordSummary(int Index, string Field, bool InGroup, ReportSummaryOperation Operation = ReportSummaryOperation.Sum) {
    internal int GroupLevel { get; init; } = InGroup ? 1 : 0;
    internal bool CurrencyAggregate { get; init; }
    internal bool SumCalculatedCurrency { get; init; }
    internal bool SumIntegerAsNumber { get; init; }
    internal ReportExpression? Calculation { get; init; }
    internal bool AsPercentageOfReport { get; init; }
}
internal sealed record ReportGroupResult(string Key, IReadOnlyList<DataRow> Rows, IReadOnlyDictionary<int, object> Summaries) {
    internal double? NumericKey { get; init; }
    internal int? HierarchyDepth { get; init; }
    internal int? HierarchicalChildren { get; init; }
    internal string? ChildField { get; init; }
    internal IReadOnlyList<ReportGroupResult> Children { get; init; } = Array.Empty<ReportGroupResult>();
}
internal sealed record ReportEvaluatedRecords(DataTable Table, IReadOnlyList<ReportGroupResult> Groups,
    IReadOnlyDictionary<int, object> Summaries) {
    internal string? GroupField { get; init; }
    internal IReadOnlyList<ReportRecordSummary> SummaryDefinitions { get; init; } = Array.Empty<ReportRecordSummary>();
    internal ReportReadPassValues? ReadPassValues { get; init; }
    internal IReadOnlyList<DataRow>? PreRankRows { get; init; }
    internal ReportReadPassValues? PreRankReadPassValues { get; init; }
}

/// <summary>Evaluates selection, stable group ordering and summaries over one prepared typed dataset.</summary>
internal sealed partial class ReportRecordExecution {
    private readonly record struct OrderedGroup(string Key, IEnumerable<DataRow> Rows, double? NumericKey = null, int? HierarchyDepth = null,
        int? HierarchicalChildren = null);
    private readonly Func<DataRow, ReportScope, CancellationToken, bool>? _include;
    private readonly ReportRecordGroup? _group;
    private readonly ReportRecordSummary[] _groupSummaries;
    private readonly Dictionary<int, ReportRecordSummary[]>? _nestedSummaries;
    private readonly ReportRecordSummary[] _reportSummaries;
    private readonly ReportRecordSummary[] _summaryDefinitions;
    private readonly ReportReadPassExpression[] _readPassPrograms;
    private readonly string[] _percentageFields;

    internal bool HasGroups => _group is not null;
    internal ReportRecordGroup? Group => _group;
    internal bool HasSelection => _include is not null;
    internal bool HasReadPass => _readPassPrograms.Length != 0;
    internal ReportRecordSelection? Selection { get; }
    internal IReadOnlyList<ReportRecordSort> Sorts { get; }

    internal ReportRecordExecution(Func<DataRow, ReportScope, CancellationToken, bool>? include,
        ReportRecordGroup? group, IReadOnlyList<ReportRecordSummary> summaries, ReportRecordSelection? selection = null,
        IReadOnlyList<ReportRecordSort>? sorts = null, IReadOnlyList<ReportReadPassExpression>? readPassPrograms = null) {
        _include = include;
        _group = group;
        _summaryDefinitions = summaries.ToArray();
        _groupSummaries = _summaryDefinitions.Where(summary => summary.GroupLevel == 1).ToArray();
        if (group?.Child is not null) {
            _nestedSummaries = _summaryDefinitions.Where(summary => summary.GroupLevel > 1)
                .GroupBy(summary => summary.GroupLevel).ToDictionary(level => level.Key, level => level.ToArray());
        }
        _reportSummaries = _summaryDefinitions.Where(summary => !summary.InGroup).ToArray();
        _percentageFields = _groupSummaries.Where(summary => summary.AsPercentageOfReport).Select(summary => summary.Field)
            .Distinct(StringComparer.Ordinal).ToArray();
        Selection = selection;
        Sorts = sorts?.ToArray() ?? Array.Empty<ReportRecordSort>();
        _readPassPrograms = readPassPrograms?.ToArray() ?? Array.Empty<ReportReadPassExpression>();
    }

    internal ReportEvaluatedRecords Evaluate(DataTable input, ReportScope scope, CancellationToken token,
        bool includeGroupMetadata = false) {
        var result = input.Clone();
        try {
            List<int>? sourcePositions = null;
            ReportReadPassValues? sourceValues = null;
            ReportReadPassValues? readPassValues = null;
            if (HasReadPass) {
                sourceValues = new ReportReadPassValues(_readPassPrograms.ToDictionary(program => program,
                    program => program.EvaluateSourceRows(input, scope, token)));
                sourcePositions = new List<int>();
                readPassValues = sourceValues.InDisplayOrder(sourcePositions);
                scope.RegisterReadPassValues(input, sourceValues);
                scope.RegisterReadPassValues(result, readPassValues);
            }
            var selected = new List<DataRow>();
            foreach (DataRow row in input.Rows) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                if (_include is null || _include(row, scope, token)) selected.Add(row);
            }
            var ordered = ReportRecordOrdering.Apply(selected, input.Columns, Sorts, scope, token);
            var percentageTotals = _percentageFields.Length == 0 ? null : _percentageFields.ToDictionary(field => field, field => {
                scope.SpendWork(ordered.Count + 1L);
                return (decimal)SumValues(ordered, field, floating: false, token);
            }, StringComparer.Ordinal);
            var groups = new List<ReportGroupResult>();
            IReadOnlyList<DataRow>? preRankRows = null;
            if (_group is { } group) {
                var displayGroups = group switch {
                    { ParentIdField: { } parent } => OrderHierarchy(ordered, group.Field, parent, scope, token),
                    { NamedCurrency: { } named } => named.OrderRows(ordered, group.Field, scope, token)
                        .Select(item => new OrderedGroup(item.Key, item.Rows)),
                    { IsCalendarMonth: true } => OrderCalendarMonths(ordered, group.Field, scope, token)
                        .Select(item => new OrderedGroup(item.Key, item.Rows)),
                    { NumericKey: { } key } => OrderNumericGroups(ordered, key, scope, token),
                    _ => OrderGroupsByText(ordered, group, scope, token, out preRankRows)
                        .Select(grouping => new OrderedGroup(grouping.Key, grouping))
                };
                List<DataRow>? beforeSelection = group.DistinctSelection is null ? null : new List<DataRow>(ordered.Count);
                foreach (var display in displayGroups) {
                    token.ThrowIfCancellationRequested();
                    var evaluated = EvaluateGroup(display, group, 1, _groupSummaries);
                    if (group.DistinctSelection is { } filter) {
                        // Group selection is a print pass. Keep every source row in grouped
                        // order for totals, even when its branch is hidden from the detail table.
                        scope.SpendWork(evaluated.Rows.Count);
                        beforeSelection!.AddRange(evaluated.Rows);
                        if (SelectGroup(evaluated, filter, 1) is { } visible) groups.Add(visible);
                    } else {
                        groups.Add(evaluated);
                    }
                }
                preRankRows ??= beforeSelection;
            } else {
                foreach (var row in ordered) {
                    token.ThrowIfCancellationRequested();
                    ImportSelected(row);
                }
            }
            IReadOnlyList<DataRow>? calculationRows = preRankRows;
            if (calculationRows is null && _group is not null && _reportSummaries.Length != 0
                && (Sorts.Count != 0 || _reportSummaries.Any(definition => definition.Calculation is not null))) {
                calculationRows = groups.SelectMany(group => group.Rows).ToArray();
            }
            var summaryRows = Sorts.Count != 0 && calculationRows is not null ? calculationRows : ordered;
            return new ReportEvaluatedRecords(result, groups, Summarize(_reportSummaries, summaryRows, input.Columns, scope, token, calculationRows)) {
                GroupField = _group?.Field,
                SummaryDefinitions = _summaryDefinitions,
                ReadPassValues = readPassValues,
                PreRankRows = preRankRows,
                PreRankReadPassValues = preRankRows is null ? null : sourceValues
            };

            ReportGroupResult EvaluateGroup(OrderedGroup display, ReportRecordGroup definition, int level,
                ReportRecordSummary[] summaries) {
                if (includeGroupMetadata) {
                    // JSON and XML repeat the child field and summary names for every parent.
                    // Each group also walks the complete set of summary definitions to retain source order.
                    scope.SpendWork((long)display.Key.Length + (definition.Child?.Field.Length ?? 0) + _summaryDefinitions.Length);
                    foreach (var summary in summaries) scope.SpendWork(summary.Field.Length);
                }
                var rows = new List<DataRow>();
                List<ReportGroupResult>? children = null;
                if (definition.Child is { } child) {
                    children = new List<ReportGroupResult>();
                    var childSums = _nestedSummaries!.TryGetValue(level + 1, out var found)
                        ? found : Array.Empty<ReportRecordSummary>();
                    // Only groups without ranking can be nested. Keep equal keys in different parents separate.
                    var members = display.Rows as IReadOnlyList<DataRow> ?? display.Rows.ToArray();
                    var subgroups = child switch {
                        { NumericKey: { } key } => OrderNumericGroups(members, key, scope, token),
                        { IsCalendarWeek: true } => OrderCalendarWeeks(members, child.Field, scope, token),
                        _ => OrderGroupsByText(members, child, scope, token, out _)
                            .Select(subgroup => new OrderedGroup(subgroup.Key, subgroup))
                    };
                    foreach (var subgroup in subgroups) {
                        token.ThrowIfCancellationRequested();
                        var evaluated = EvaluateGroup(subgroup, child, level + 1, childSums);
                        scope.SpendWork(evaluated.Rows.Count);
                        rows.AddRange(evaluated.Rows);
                        children.Add(evaluated);
                    }
                } else {
                    foreach (var row in display.Rows) {
                        token.ThrowIfCancellationRequested();
                        rows.Add(_group!.DistinctSelection is null ? ImportSelected(row) : row);
                    }
                }
                return new ReportGroupResult(display.Key, rows,
                    Summarize(summaries, rows, input.Columns, scope, token, percentageTotals: percentageTotals)) {
                    NumericKey = display.NumericKey, HierarchyDepth = display.HierarchyDepth, ChildField = definition.Child?.Field,
                    HierarchicalChildren = display.HierarchicalChildren,
                    Children = children is null ? Array.Empty<ReportGroupResult>() : children
                };
            }

            ReportGroupResult? SelectGroup(ReportGroupResult group, ReportDistinctGroupSelection filter, int level) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                if (level == filter.Level && (int)group.Summaries[filter.SummaryIndex] <= filter.Threshold) return null;
                var rows = new List<DataRow>();
                if (group.Children.Count == 0) {
                    scope.SpendWork(group.Rows.Count);
                    foreach (var source in group.Rows) {
                        token.ThrowIfCancellationRequested();
                        rows.Add(ImportSelected(source));
                    }
                    return group with { Rows = rows };
                }
                var children = new List<ReportGroupResult>();
                foreach (var candidate in group.Children) {
                    if (SelectGroup(candidate, filter, level + 1) is not { } child) continue;
                    scope.SpendWork(child.Rows.Count);
                    rows.AddRange(child.Rows);
                    children.Add(child);
                }
                return children.Count == 0 ? null : group with { Rows = rows, Children = children };
            }

            DataRow ImportSelected(DataRow row) {
                result.ImportRow(row);
                sourcePositions?.Add(input.Rows.IndexOf(row));
                return result.Rows[result.Rows.Count - 1];
            }
        } catch {
            result.Dispose();
            throw;
        }
    }

    private static void SpendGroupSort(int groupCount, ReportScope scope) {
        for (int count = groupCount; count > 1; count = (count + 1) / 2) {
            scope.SpendWork(groupCount);
        }
    }

    internal static IReadOnlyList<ReportChartPoint> EvaluateChartGrid(ReportChartGrid grid, ReportScope scope, CancellationToken token) {
        var rows = scope.SelectedDatasetRows(grid.Dataset);
        if (rows.Count == 0) return Array.Empty<ReportChartPoint>();
        if (grid.Group.NumericKey is not { } key || grid.Summaries.Count is not (2 or 3)) {
            throw new ReportException("REPORT_CHART_GRID", grid.Dataset, "The chart requires a numeric group and two or three measures.");
        }

        var points = new List<ReportChartPoint>();
        bool bubble = grid.Summaries.Count == 3;
        foreach (var group in OrderNumericGroups(rows, key, scope, token)) {
            token.ThrowIfCancellationRequested();
            var groupRows = group.Rows as IReadOnlyList<DataRow> ?? group.Rows.ToArray();
            if (Sum(grid.Summaries[0], groupRows) is not double x || Sum(grid.Summaries[1], groupRows) is not double y) continue;
            double? size = bubble ? Sum(grid.Summaries[2], groupRows) : null;
            if (bubble && size is not > 0) continue;
            points.Add(new ReportChartPoint(group.Key, x, y, size));
        }
        return points;

        double? Sum(ReportRecordSummary summary, IReadOnlyList<DataRow> groupRows) => summary.Calculation is { } formula
            ? ReportNumericSum.CalculatedNumber(groupRows, formula, scope, summary.Field, token)
            : ReportNumericSum.FieldNumber(groupRows, summary.Field, scope, token);
    }

    private static IEnumerable<OrderedGroup> OrderCalendarWeeks(IReadOnlyList<DataRow> rows, string field,
        ReportScope scope, CancellationToken token) {
        var weeks = rows.GroupBy(row => {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            object? value = ReportScope.Field(row, field);
            if (value is null) return (DateTime?)null;
            if (value is not DateTime date || date.Date.Ticks < (int)date.DayOfWeek * TimeSpan.TicksPerDay)
                throw new ReportException("REPORT_GROUP_KEY", field, "The week must have a representable Sunday start date.");
            return date.Date.AddDays(-(int)date.DayOfWeek);
        }).ToArray();
        SpendGroupSort(weeks.Length, scope);
        return weeks.OrderBy(week => {
            token.ThrowIfCancellationRequested();
            return week.Key;
        }).Select(week => new OrderedGroup(week.Key?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty, week));
    }

    private static IEnumerable<(string Key, IEnumerable<DataRow> Rows)> OrderCalendarMonths(IReadOnlyList<DataRow> rows,
        string field, ReportScope scope, CancellationToken token) {
        var months = rows.GroupBy(row => {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            return ReportScope.Field(row, field) switch {
                DateTime date => new DateTime(date.Year, date.Month, 1),
                null => (DateTime?)null,
                _ => throw new ReportException("REPORT_GROUP_KEY", field, "The report requires a date group key.")
            };
        }).ToArray();
        SpendGroupSort(months.Length, scope);
        return months.OrderBy(month => {
            token.ThrowIfCancellationRequested();
            return month.Key;
        }).Select(month => (month.Key?.ToString("yyyy-MM", CultureInfo.InvariantCulture) ?? string.Empty,
            (IEnumerable<DataRow>)month));
    }

    private static IEnumerable<IGrouping<string, DataRow>> OrderGroupsByText(IReadOnlyList<DataRow> ordered,
        ReportRecordGroup group, ReportScope scope, CancellationToken token, out IReadOnlyList<DataRow>? preRankRows) {
        var grouped = ordered.GroupBy(row => {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            return ReportScope.Field(row, group.Field) as string
                ?? throw new ReportException("REPORT_GROUP_KEY", group.Field, "The report requires a non-null text group key.");
        }, StringComparer.Ordinal).ToArray();
        SpendGroupSort(grouped.Length, scope);
        var displayGroups = grouped.OrderBy(TextOrderKey, group.Comparer).ThenBy(g => g.Key, StringComparer.Ordinal);
        preRankRows = null;
        if (group.Minimum is null && group.TopGroups is null) return displayGroups;
        var textOrderedGroups = displayGroups.ToArray();
        scope.SpendWork(ordered.Count);
        preRankRows = textOrderedGroups.SelectMany(grouping => grouping).ToArray();
        if (group.Minimum is { } minimum) {
            // Group selection controls visible rows. Report summaries and the denominator
            // of percentage columns still use the full set after record selection.
            return textOrderedGroups.Where(item => {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(item.Count() + 1L);
                return ReportNumericSum.FieldCurrency(item, minimum.Field, token) >= minimum.Amount;
            });
        }
        var top = group.TopGroups!;
        SpendGroupSort(grouped.Length, scope);
        return textOrderedGroups.OrderByDescending(g => {
            scope.SpendWork(g.Count() + 1L);
            return (decimal)SumValues(g, top.SummaryField, floating: false, token);
        }).Take(top.Count);

        string TextOrderKey(IGrouping<string, DataRow> grouping) {
            token.ThrowIfCancellationRequested();
            if (group.OrderKey is null) return grouping.Key;
            scope.SpendWork(grouping.Key.Length);
            return group.OrderKey(grouping.Key);
        }
    }

    private static IEnumerable<OrderedGroup> OrderNumericGroups(IReadOnlyList<DataRow> rows,
        ReportExpression key, ReportScope scope, CancellationToken token) {
        var grouped = rows.GroupBy(row => {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            return key.Evaluate(scope.WithRecord(row), token) switch {
                double value when !double.IsNaN(value) && !double.IsInfinity(value) => (double?)value,
                null => null,
                _ => throw new ReportException("REPORT_GROUP_KEY", key.Source, "The report requires a finite Number group key.")
            };
        }).ToArray();
        SpendGroupSort(grouped.Length, scope);
        return grouped.OrderBy(item => {
            token.ThrowIfCancellationRequested();
            return item.Key;
        }).Select(item => new OrderedGroup(item.Key is 0d ? "0" : item.Key?.ToString("G17", CultureInfo.InvariantCulture) ?? string.Empty,
            item, item.Key));
    }

    private static IReadOnlyDictionary<int, object> Summarize(IReadOnlyList<ReportRecordSummary> definitions, IReadOnlyList<DataRow> rows,
        DataColumnCollection columns, ReportScope scope, CancellationToken token, IReadOnlyList<DataRow>? calculationRows = null,
        IReadOnlyDictionary<string, decimal>? percentageTotals = null) {
        var summaries = new Dictionary<int, object>(definitions.Count);
        foreach (var summary in definitions) {
            token.ThrowIfCancellationRequested();
            object value;
            if (summary.Operation != ReportSummaryOperation.Sum) {
                var inputRows = summary.Calculation is null ? rows : calculationRows ?? rows;
                value = ReportRecordAggregates.Evaluate(summary, inputRows, scope, token);
            } else if (summary.Calculation is { } calculation) {
                value = summary.SumCalculatedCurrency
                    ? ReportNumericSum.CalculatedCurrency(calculationRows ?? rows, calculation, scope, summary.Field, token)
                    : (object?)ReportNumericSum.CalculatedNumber(calculationRows ?? rows, calculation, scope, summary.Field, token)
                        ?? DBNull.Value;
            } else {
                scope.SpendWork(rows.Count + 1L);
                value = SumValues(rows, summary.Field, columns[summary.Field]?.DataType == typeof(double), token);
                if (summary.SumIntegerAsNumber) {
                    value = (double)(decimal)value;
                } else if (summary.AsPercentageOfReport) {
                    decimal total = percentageTotals![summary.Field];
                    value = total == 0 ? DBNull.Value : 100 * (double)(decimal)value / (double)total;
                }
            }
            summaries.Add(summary.Index, value);
        }
        return summaries;
    }

    private static object SumValues(IEnumerable<DataRow> rows, string field, bool floating, CancellationToken token) {
        var sum = new ReportNumericSum();
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            sum.Add(ReportScope.Field(row, field), field);
        }
        return sum.Value(floating, field);
    }
}
