using System.Data;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportRecordGroup(string Field, StringComparer Comparer, Func<string, string>? OrderKey = null) {
    internal bool IgnoresSortPunctuation { get; init; }
    internal ReportTopGroups? TopGroups { get; init; }
    internal ReportNamedCurrencyGroups? NamedCurrency { get; init; }
}
internal sealed record ReportTopGroups(string SummaryField, int Count);
internal abstract record ReportRecordSelection(string Field) {
    internal sealed record TextEquals(string Name, string Value) : ReportRecordSelection(Name);
    internal sealed record TextEqualsParameter(string Name, string Parameter) : ReportRecordSelection(Name);
    internal sealed record TextContainsPatternParameter(string Name, string Parameter) : ReportRecordSelection(Name);
    internal sealed record NumberAtLeastParameter(string Name, string Parameter) : ReportRecordSelection(Name);
}
internal sealed record ReportRecordSum(int Index, string Field, bool InGroup) {
    internal ReportExpression? Calculation { get; init; }
    internal bool AsPercentageOfReport { get; init; }
}
internal sealed record ReportGroupResult(string Key, IReadOnlyList<DataRow> Rows, IReadOnlyDictionary<int, object> Summaries);
internal sealed record ReportEvaluatedRecords(DataTable Table, IReadOnlyList<ReportGroupResult> Groups,
    IReadOnlyDictionary<int, object> Summaries) {
    internal string? GroupField { get; init; }
    internal IReadOnlyList<ReportRecordSum> SummaryDefinitions { get; init; } = Array.Empty<ReportRecordSum>();
    internal ReportReadPassValues? ReadPassValues { get; init; }
    internal IReadOnlyList<DataRow>? PreRankRows { get; init; }
    internal ReportReadPassValues? PreRankReadPassValues { get; init; }
}

/// <summary>Evaluates selection, stable group ordering and sums over one prepared typed dataset.</summary>
internal sealed class ReportRecordExecution {
    private readonly Func<DataRow, ReportScope, CancellationToken, bool>? _include;
    private readonly ReportRecordGroup? _group;
    private readonly ReportRecordSum[] _groupSums;
    private readonly ReportRecordSum[] _reportSums;
    private readonly ReportRecordSum[] _summaryDefinitions;
    private readonly ReportReadPassNumber[] _readPassNumbers;
    private readonly string[] _percentageFields;

    internal bool HasGroups => _group is not null;
    internal ReportRecordGroup? Group => _group;
    internal bool HasSelection => _include is not null;
    internal int ReadPassNumberCount => _readPassNumbers.Length;
    internal ReportRecordSelection? Selection { get; }
    internal IReadOnlyList<ReportRecordSort> Sorts { get; }

    internal ReportRecordExecution(Func<DataRow, ReportScope, CancellationToken, bool>? include,
        ReportRecordGroup? group, IReadOnlyList<ReportRecordSum> sums, ReportRecordSelection? selection = null,
        IReadOnlyList<ReportRecordSort>? sorts = null, IReadOnlyList<ReportReadPassNumber>? readPassNumbers = null) {
        _include = include;
        _group = group;
        _summaryDefinitions = sums.ToArray();
        _groupSums = _summaryDefinitions.Where(summary => summary.InGroup).ToArray();
        _reportSums = _summaryDefinitions.Where(summary => !summary.InGroup).ToArray();
        _percentageFields = _groupSums.Where(summary => summary.AsPercentageOfReport).Select(summary => summary.Field)
            .Distinct(StringComparer.Ordinal).ToArray();
        Selection = selection;
        Sorts = sorts?.ToArray() ?? Array.Empty<ReportRecordSort>();
        _readPassNumbers = readPassNumbers?.ToArray() ?? Array.Empty<ReportReadPassNumber>();
    }

    internal ReportEvaluatedRecords Evaluate(DataTable input, ReportScope scope, CancellationToken token) {
        var result = input.Clone();
        try {
            List<int>? sourcePositions = null;
            ReportReadPassValues? sourceValues = null;
            ReportReadPassValues? readPassValues = null;
            if (ReadPassNumberCount != 0) {
                sourceValues = new ReportReadPassValues(_readPassNumbers.ToDictionary(number => number,
                    number => number.EvaluateSourceRows(input, scope, token)));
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
                var displayGroups = group.NamedCurrency is { } named ? named.OrderRows(ordered, group.Field, scope, token)
                    : OrderGroupsByText(ordered, group, scope, token, out preRankRows)
                        .Select(grouping => (grouping.Key, Rows: (IEnumerable<DataRow>)grouping));
                foreach (var (key, sourceRows) in displayGroups) {
                    token.ThrowIfCancellationRequested();
                    var rows = new List<DataRow>();
                    foreach (var row in sourceRows) {
                        token.ThrowIfCancellationRequested();
                        rows.Add(ImportSelected(row));
                    }
                    groups.Add(new ReportGroupResult(key, rows,
                        Sum(_groupSums, rows, input.Columns, scope, token, percentageTotals: percentageTotals)));
                }
            } else {
                foreach (var row in ordered) {
                    token.ThrowIfCancellationRequested();
                    ImportSelected(row);
                }
            }
            IReadOnlyList<DataRow>? calculationRows = preRankRows;
            if (calculationRows is null && _group is not null && _reportSums.Length != 0
                && (Sorts.Count != 0 || _reportSums.Any(definition => definition.Calculation is not null))) {
                calculationRows = groups.SelectMany(group => group.Rows).ToArray();
            }
            var summaryRows = Sorts.Count != 0 && calculationRows is not null ? calculationRows : ordered;
            return new ReportEvaluatedRecords(result, groups, Sum(_reportSums, summaryRows, input.Columns, scope, token, calculationRows)) {
                GroupField = _group?.Field,
                SummaryDefinitions = _summaryDefinitions,
                ReadPassValues = readPassValues,
                PreRankRows = preRankRows,
                PreRankReadPassValues = preRankRows is null ? null : sourceValues
            };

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
        if (group.TopGroups is not { } top) return displayGroups;

        var textOrderedGroups = displayGroups.ToArray();
        scope.SpendWork(ordered.Count);
        preRankRows = textOrderedGroups.SelectMany(grouping => grouping).ToArray();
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

    private static IReadOnlyDictionary<int, object> Sum(IReadOnlyList<ReportRecordSum> definitions, IReadOnlyList<DataRow> rows,
        DataColumnCollection columns, ReportScope scope, CancellationToken token, IReadOnlyList<DataRow>? calculationRows = null,
        IReadOnlyDictionary<string, decimal>? percentageTotals = null) {
        var sums = new Dictionary<int, object>();
        foreach (var summary in definitions) {
            token.ThrowIfCancellationRequested();
            object value;
            if (summary.Calculation is { } calculation) {
                value = (object?)ReportNumericSum.CalculatedNumber(calculationRows ?? rows, calculation, scope, summary.Field, token)
                    ?? DBNull.Value;
            } else {
                scope.SpendWork(rows.Count + 1);
                value = SumValues(rows, summary.Field, columns[summary.Field]?.DataType == typeof(double), token);
                if (summary.AsPercentageOfReport) {
                    decimal total = percentageTotals![summary.Field];
                    value = total == 0 ? DBNull.Value : 100 * (double)(decimal)value / (double)total;
                }
            }
            sums.Add(summary.Index, value);
        }
        return sums;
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
