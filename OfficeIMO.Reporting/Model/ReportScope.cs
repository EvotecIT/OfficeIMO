using System.Data;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Reporting.Model;

internal sealed class ReportScope {
    private readonly ExecutionState _state;
    private readonly ReportScope? _parent;
    private readonly string? _name;

    private ReportScope(ExecutionState state, IReadOnlyList<DataRow> rows, string? name, ReportScope? parent) {
        _state = state;
        Rows = rows;
        _name = name;
        _parent = parent;
    }

    internal static ReportScope Root(IReadOnlyDictionary<string, DataTable> datasets, CultureInfo culture,
        int maximumWork) =>
        new(new ExecutionState(datasets, culture, maximumWork), Array.Empty<DataRow>(), null, null);

    internal CultureInfo Culture => _state.Culture;

    internal IReadOnlyList<DataRow> Rows { get; }

    internal ReportScope Child(string? name, IReadOnlyList<DataRow> rows) =>
        new(_state, rows, name, this);

    internal void SpendWork(int work) {
        if (work > _state.RemainingWork) {
            throw new ReportException("REPORT_WORK_LIMIT", _name ?? "Report", "The report exceeds the run work limit.");
        }
        _state.RemainingWork -= work;
    }

    internal object? CachedAggregate(ReportExpression expression, IReadOnlyList<DataRow> rows, Func<object?> evaluate) {
        if (rows.Count <= 1) {
            return evaluate();
        }

        var values = _state.Aggregates.GetOrCreateValue(rows);
        if (!values.TryGetValue(expression, out object? value)) {
            value = evaluate();
            values.Add(expression, value);
        }
        return value;
    }

    internal IReadOnlyList<DataRow> Dataset(string name) {
        if (!_state.Datasets.TryGetValue(name, out IReadOnlyList<DataRow>? rows)) {
            throw new ReportException("REPORT_SCOPE_MISSING", name, $"Dataset '{name}' is not defined.");
        }

        return rows;
    }

    internal IReadOnlyList<DataRow> AggregateRows(string? name) {
        if (name is null && _parent is not null) {
            return Rows;
        }

        for (ReportScope? scope = this; scope is not null; scope = scope._parent) {
            if (name is not null && StringComparer.Ordinal.Equals(scope._name, name)) {
                return scope.Rows;
            }
        }

        if (name is not null) {
            return Dataset(name);
        }

        if (_state.Datasets.Count == 1) {
            return Dataset(_state.Datasets.Keys.Single());
        }

        throw new ReportException("REPORT_SCOPE_AMBIGUOUS", "Report",
            "The aggregate requires an explicit dataset scope.");
    }

    internal static object? Field(DataRow? row, string name) {
        if (row is null || !row.Table.Columns.Contains(name)) {
            throw new ReportException("REPORT_FIELD_MISSING", name,
                $"Field '{name}' is not available in the current report scope.");
        }

        object value = row[name];
        return value is DBNull ? null : value;
    }

    private sealed class ExecutionState {
        internal ExecutionState(IReadOnlyDictionary<string, DataTable> tables, CultureInfo culture, int maximumWork) {
            Datasets = tables.ToDictionary(pair => pair.Key,
                pair => (IReadOnlyList<DataRow>)pair.Value.Rows.Cast<DataRow>().ToArray(), StringComparer.Ordinal);
            Culture = culture;
            RemainingWork = maximumWork;
        }

        internal IReadOnlyDictionary<string, IReadOnlyList<DataRow>> Datasets { get; }
        internal CultureInfo Culture { get; }
        internal int RemainingWork { get; set; }
        internal ConditionalWeakTable<IReadOnlyList<DataRow>, Dictionary<ReportExpression, object?>> Aggregates { get; } = new();
    }
}
