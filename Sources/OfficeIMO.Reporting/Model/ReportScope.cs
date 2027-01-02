using System.Data;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Reporting.Model;

internal sealed class ReportScope {
    private readonly ExecutionState _state;
    private readonly ReportScope? _parent;
    private readonly string? _name;
    private readonly ReportGroupResult? _recordGroup;

    private ReportScope(ExecutionState state, IReadOnlyList<DataRow> rows, string? name, ReportScope? parent,
        ReportGroupResult? recordGroup = null, int? pageNumber = null, int? pageCount = null, int? horizontalPageNumber = null,
        bool isPageFooter = false) {
        _state = state;
        Position = parent?.Position ?? default;
        Rows = rows;
        _name = name;
        _parent = parent;
        _recordGroup = recordGroup ?? parent?._recordGroup;
        PageNumber = pageNumber ?? parent?.PageNumber ?? 1;
        PageCount = pageCount ?? parent?.PageCount;
        HorizontalPageNumber = horizontalPageNumber ?? parent?.HorizontalPageNumber ?? 1;
        IsPageFooter = isPageFooter || parent?.IsPageFooter == true;
    }

    internal static ReportScope Root(IReadOnlyDictionary<string, DataTable> datasets, CultureInfo culture,
        int maximumWork, IReadOnlyDictionary<string, ReportEvaluatedRecords>? evaluated = null, DateTime? printDate = null,
        IReadOnlyDictionary<string, object>? parameters = null, bool captureFlow = false, bool omitPageFields = false,
        DateTimeOffset? dataRefreshedAt = null, ReportPreparedSubreports? childBands = null, TimeZoneInfo? printTimeZone = null,
        SamplePosition samples = default, ReportFormulaContext context = default) =>
        new(new ExecutionState(datasets, culture, maximumWork, evaluated, printDate, parameters, captureFlow, omitPageFields,
            dataRefreshedAt, childBands, printTimeZone) { Samples = samples, Context = context },
            Array.Empty<DataRow>(), null, null);

    internal ReportFormulaContext Context => _state.Context;
    internal CultureInfo Culture => _state.Culture;
    internal CultureInfo GregorianCulture => _state.GregorianCulture ??= CreateGregorianCulture();
    internal bool CaptureFlow => _state.CaptureFlow;
    internal bool OmitPageFields => _state.OmitPageFields;
    internal DateTime? PrintDate => _state.PrintDate;
    internal DateTimeOffset? RefreshedAt => _state.RefreshedAt;
    internal int PageNumber { get; }
    internal int? PageCount { get; }
    internal int HorizontalPageNumber { get; }
    internal bool IsPageFooter { get; }
    internal TimeZoneInfo? PrintTimeZone => _state.PrintTimeZone;
    private readonly record struct PrintPosition(bool? Landscape, int GroupNumber, bool RepeatedHeader);
    private PrintPosition Position { get; init; }
    internal bool? Landscape => Position.Landscape;
    internal bool RepeatedHeader => Position.RepeatedHeader;
    internal int GroupNumber => Position.GroupNumber > 0 ? Position.GroupNumber
        : throw new ReportException("REPORT_SCOPE_MISSING", "Group", "The current group number requires a group.");
    internal int? HierarchyDepth => _recordGroup?.HierarchyDepth;
    internal int HierarchicalChildren => _recordGroup?.HierarchicalChildren ?? -1;
    internal string? GroupKey => _recordGroup?.Key;
    internal double? NumericGroupKey => _recordGroup?.NumericKey;

    internal static string FormatDate(DateTime value, string? format, CultureInfo culture, string location) {
        try {
            return value.ToString(format, culture);
        } catch (ArgumentOutOfRangeException error) {
            throw new ReportException("REPORT_DATE_CALENDAR", location,
                $"The date cannot be displayed with the calendar for '{culture.Name}'.", error);
        }
    }

    private CultureInfo CreateGregorianCulture() {
        if (Culture.DateTimeFormat.Calendar is GregorianCalendar) return Culture;
        var calendar = Culture.OptionalCalendars.OfType<GregorianCalendar>().FirstOrDefault();
        if (calendar is null) {
            throw new ReportException("REPORT_DATE_CALENDAR", Culture.Name, "The report culture does not provide a Gregorian calendar.");
        }
        var culture = (CultureInfo)Culture.Clone();
        culture.DateTimeFormat.Calendar = calendar;
        return culture;
    }

    internal IReadOnlyList<DataRow> Rows { get; }
    internal object? CurrentFieldValue { get; private init; }
    internal int? DefaultColorRgb { get; private init; }
    internal ReportCrossTabCell? GridCell { get; private init; }
    internal int RemainingWork => _state.RemainingWork;

    internal string LinkedHeader => _state.ChildBands?.LinkedNumber?.Header ??
        throw new ReportException("REPORT_SUBREPORT_SCOPE", "Report", "The linked header was not prepared.");

    internal double LinkedTotal => _state.ChildBands?.LinkedNumber?.Total ??
        throw new ReportException("REPORT_SUBREPORT_SCOPE", "Report", "The linked total was not prepared.");

    internal double LinkedRunningValue => Rows.Count == 1 && _state.LinkedValues?.TryGetValue(Rows[0], out double value) == true
        ? value : throw new ReportException("REPORT_SUBREPORT_SCOPE", "Detail", "The linked running value requires a selected child row.");

    internal void BindLinkedValues(IReadOnlyDictionary<DataRow, double> values) => _state.LinkedValues = values;

    internal ReportBand? ChildBand(ReportSubreportSite site) {
        var row = site.Band == ReportBandKind.Detail && Rows.Count == 1 ? Rows[0] : null;
        if (_state.ChildBands is { } bands && bands.TryGetBand(site, row, out var band)) return band;
        throw new ReportException("REPORT_SUBREPORT_SCOPE", site.ObjectName, "The positioned child has no prepared parent scope.");
    }

    internal ReportScope Child(string? name, IReadOnlyList<DataRow> rows) =>
        new(_state, rows, name, this);

    internal ReportScope WithRecord(DataRow? row) => row is null ? this : Child(null, [row]);

    internal IReadOnlyList<object?>? FormulaLocals { get; private init; }

    internal ReportScope WithFormulaLocals(IReadOnlyList<object?> values) =>
        new(_state, Rows, _name, _parent, _recordGroup, PageNumber, PageCount, HorizontalPageNumber, IsPageFooter) {
            Position = Position, FormulaLocals = values, CurrentFieldValue = CurrentFieldValue, GridCell = GridCell,
            DefaultColorRgb = DefaultColorRgb
        };

    internal ReportScope WithCurrentFieldValue(object? value, ReportCrossTabCell? grid = null, int? defaultColorRgb = null) =>
        new(_state, Rows, _name, _parent, _recordGroup, PageNumber, PageCount, HorizontalPageNumber, IsPageFooter) {
            Position = Position, CurrentFieldValue = value, GridCell = grid, DefaultColorRgb = defaultColorRgb
        };

    internal ReportScope ForPageFooter(DataRow? row) =>
        new(_state, row is null ? Array.Empty<DataRow>() : [row], null, this, isPageFooter: true);

    internal object? CurrentRecordField(string name) => Rows.SingleOrDefault() is { } row ? Field(row, name) : null;

    internal int? CurrentRecordNumber() {
        if (Rows.Count != 1) return null;
        var row = Rows[0];
        int index = row.Table.Rows.IndexOf(row);
        return index < 0 ? null : index + 1;
    }

    internal DataRow? AdjacentRecord(string dataset, int offset) {
        var records = Dataset(dataset);
        int index = CurrentRecordNumber().GetValueOrDefault() - 1;
        if ((uint)index >= (uint)records.Count || !ReferenceEquals(Rows[0], records[index])) {
            throw new ReportException("REPORT_ADJACENT_RECORD_SCOPE", dataset, "An adjacent record requires a detail row from the prepared dataset.");
        }
        SpendWork(1);
        int adjacent = index + offset;
        return (uint)adjacent < (uint)records.Count ? records[adjacent] : null;
    }

    internal void RegisterReadPassValues(DataTable table, ReportReadPassValues values) =>
        (_state.ReadPassValues ??= new Dictionary<DataTable, ReportReadPassValues>()).Add(table, values);

    internal object? ReadPassValue(ReportReadPassExpression expression) {
        if (Rows.Count == 0) return null;
        if (Rows.Count == 1 && _state.ReadPassValues?.TryGetValue(Rows[0].Table, out var values) == true &&
            CurrentRecordNumber() is int row && values.TryGetValue(expression, row - 1, out var value)) {
            return value;
        }
        throw new ReportException("REPORT_READ_PASS_SCOPE", expression.Source, "The detail record has no prepared value for the read-pass accumulator.");
    }

    internal ReportScope ForGroup(ReportGroupResult group, int number) =>
        new(_state, group.Rows, null, this, group) { Position = Position with { GroupNumber = number, RepeatedHeader = false } };

    internal ReportScope ForRepeatedHeader() =>
        new(_state, Rows, _name, _parent, _recordGroup, PageNumber, PageCount, HorizontalPageNumber, IsPageFooter) {
            Position = Position with { RepeatedHeader = true }
        };

    internal ReportScope ForSection(ReportSection section) => WithOrientation(section.Width > section.Height);

    internal ReportScope WithOrientation(bool? landscape) =>
        new(_state, Rows, _name, _parent, _recordGroup, PageNumber, PageCount, HorizontalPageNumber, IsPageFooter) {
            Position = Position with { Landscape = landscape }
        };

    internal ReportScope ForPage(int number, int? count = null, int horizontal = 1) =>
        new(_state, Rows, _name, _parent, _recordGroup, number, count, horizontal) { Position = Position };

    // A prepared evaluation can be replayed concurrently. Retain the position
    // between phases without sharing a mutable generator between executions.
    internal readonly record struct SamplePosition(int Seed, int Count, double Last);
    internal SamplePosition Samples => _state.Samples;

    internal double RandomSample(double seed, CancellationToken token) {
        var position = _state.Samples;
        if (seed == 0 && position.Count > 0) return position.Last;
        if (seed < 0 || position.Count == 0) {
            long bits = seed < 0 ? BitConverter.DoubleToInt64Bits(seed)
                : PrintDate?.Ticks ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(ReportData.PrintDate),
                    "Supply a print instant for a formula that starts a random sequence without a negative seed.");
            position = new SamplePosition(unchecked((int)(bits ^ (bits >> 32))), 0, 0);
            _state.Sequence = new Random(position.Seed);
        }
        if (_state.Sequence is null) {
            // Only replay if the next phase actually advances the sequence.
            SpendWork(position.Count);
            var sequence = new Random(position.Seed);
            for (int i = 0; i < position.Count; ++i) {
                token.ThrowIfCancellationRequested();
                sequence.NextDouble();
            }
            _state.Sequence = sequence;
        }
        SpendWork(1);
        double value = _state.Sequence.NextDouble();
        _state.Samples = new SamplePosition(position.Seed, position.Count + 1, value);
        return value;
    }

    internal T Parameter<T>(string name) {
        if (ParameterValue(name) is T typed) return typed;
        throw new ReportException("REPORT_PARAMETER_TYPE", name, "The prepared parameter is absent or has an incompatible type.");
    }

    internal object? ParameterValue(string name) =>
        _state.Parameters is not null && _state.Parameters.TryGetValue(name, out var value) ? value : null;

    // Prepared reports can be reused. Picture charges belong to a single execution,
    // shared by all group and record scopes created during that run.
    internal bool TrySpendPicture(long bytes, long pixels, long maximumBytes, long maximumPixels) {
        if (bytes < 0 || pixels < 0 || bytes > maximumBytes - _state.PictureBytes
            || pixels > maximumPixels - _state.PicturePixels) return false;
        _state.PictureBytes += bytes;
        _state.PicturePixels += pixels;
        return true;
    }

    internal void SpendWork(long work) {
        if (work > _state.RemainingWork) {
            throw ReportLimit.Work(null, _name ?? "Report", "The report exceeds the run work limit.");
        }
        _state.RemainingWork -= (int)work;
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

    /// <summary>Shares the detail values of an ordered expression across all placements in a run.</summary>
    internal IReadOnlyDictionary<DataRow, T> RunningValues<T>(ReportExpression expression,
        Func<IReadOnlyDictionary<DataRow, T>> evaluate) {
        if (!_state.RunningSums.TryGetValue(expression, out var values)) {
            values = evaluate();
            _state.RunningSums.Add(expression, values);
        }
        return (IReadOnlyDictionary<DataRow, T>)values;
    }

    internal IReadOnlyList<DataRow> Dataset(string name) {
        if (!_state.Datasets.TryGetValue(name, out IReadOnlyList<DataRow>? rows)) {
            throw new ReportException("REPORT_SCOPE_MISSING", name, $"Dataset '{name}' is not defined.");
        }

        return rows;
    }

    internal ReportCrossTabValues CrossTab(ReportCrossTab definition, CancellationToken token) {
        if (!_state.CrossTabs.TryGetValue(definition, out var result)) {
            result = definition.Evaluate(this, token);
            _state.CrossTabs.Add(definition, result);
        }
        return result;
    }

    internal IReadOnlyList<DataRow> SelectedDatasetRows(string dataset) =>
        _state.Evaluated is not null && _state.Evaluated.TryGetValue(dataset, out var records)
            && records.PreRankRows is { } rows ? rows : Dataset(dataset);

    internal IReadOnlyList<ReportChartPoint> ChartPoints(ReportChartGrid definition, CancellationToken token) {
        if (!_state.ChartGrids.TryGetValue(definition, out var points)) {
            points = ReportRecordExecution.EvaluateChartGrid(definition, this, token);
            _state.ChartGrids.Add(definition, points);
        }
        return points;
    }

    internal IReadOnlyList<ReportGroupResult> RecordGroups(string dataset) {
        if (_state.Evaluated is not null && _state.Evaluated.TryGetValue(dataset, out var records)) return records.Groups;
        throw new ReportException("REPORT_SCOPE_MISSING", dataset, "The grouped dataset was not evaluated.");
    }

    internal object? RecordSummary(string dataset, int index) {
        if (_state.Evaluated is not null && _state.Evaluated.TryGetValue(dataset, out var records)
            && records.Summaries.TryGetValue(index, out var result)) return result is DBNull ? null : result;
        throw new ReportException("REPORT_SUMMARY_MISSING", dataset, "The requested dataset summary was not evaluated.");
    }

    internal object? GroupSummary(int index) {
        if (_recordGroup is not null && _recordGroup.Summaries.TryGetValue(index, out var value)) return value is DBNull ? null : value;
        throw new ReportException("REPORT_SUMMARY_MISSING", "Group", "The requested group summary was not evaluated.");
    }

    internal double GroupPercentageOfReport(string field, int index) => GroupSummary(index) is double percentage
        ? percentage : throw new ReportException("REPORT_PERCENTAGE_ZERO_TOTAL", field,
            "A group percentage requires a nonzero report total.");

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
        internal ExecutionState(IReadOnlyDictionary<string, DataTable> tables, CultureInfo culture, int maximumWork,
            IReadOnlyDictionary<string, ReportEvaluatedRecords>? evaluated, DateTime? printDate, IReadOnlyDictionary<string, object>? parameters,
            bool captureFlow, bool omitPageFields, DateTimeOffset? dataRefreshedAt,
            ReportPreparedSubreports? childBands, TimeZoneInfo? printTimeZone) {
            Datasets = tables.ToDictionary(pair => pair.Key,
                pair => (IReadOnlyList<DataRow>)pair.Value.Rows.Cast<DataRow>().ToArray(), StringComparer.Ordinal);
            Culture = culture;
            RemainingWork = maximumWork;
            Evaluated = evaluated;
            if (evaluated is not null) {
                foreach (var records in evaluated.Values) {
                    if (records.ReadPassValues is { } values) {
                        (ReadPassValues ??= new Dictionary<DataTable, ReportReadPassValues>()).Add(records.Table, values);
                    }
                    if (records.PreRankReadPassValues is { } sourceValues && records.PreRankRows is { Count: > 0 } sourceRows) {
                        (ReadPassValues ??= new Dictionary<DataTable, ReportReadPassValues>()).Add(sourceRows[0].Table, sourceValues);
                    }
                }
            }
            PrintDate = printDate;
            RefreshedAt = dataRefreshedAt;
            PrintTimeZone = printTimeZone;
            Parameters = parameters;
            CaptureFlow = captureFlow;
            OmitPageFields = omitPageFields;
            ChildBands = childBands;
        }

        internal IReadOnlyDictionary<string, IReadOnlyList<DataRow>> Datasets { get; }
        internal ReportFormulaContext Context { get; init; }
        internal CultureInfo Culture { get; }
        internal CultureInfo? GregorianCulture { get; set; }
        internal DateTime? PrintDate { get; }
        internal DateTimeOffset? RefreshedAt { get; }
        internal TimeZoneInfo? PrintTimeZone { get; }
        internal IReadOnlyDictionary<string, object>? Parameters { get; }
        internal bool CaptureFlow { get; }
        internal bool OmitPageFields { get; }
        internal ReportPreparedSubreports? ChildBands { get; }
        internal IReadOnlyDictionary<DataRow, double>? LinkedValues { get; set; }
        internal long PictureBytes { get; set; }
        internal long PicturePixels { get; set; }
        internal int RemainingWork { get; set; }
        internal Random? Sequence { get; set; }
        internal SamplePosition Samples { get; set; }
        internal IReadOnlyDictionary<string, ReportEvaluatedRecords>? Evaluated { get; }
        internal Dictionary<DataTable, ReportReadPassValues>? ReadPassValues { get; set; }
        internal ConditionalWeakTable<IReadOnlyList<DataRow>, Dictionary<ReportExpression, object?>> Aggregates { get; } = new();
        internal Dictionary<ReportExpression, object> RunningSums { get; } = new();
        internal Dictionary<ReportCrossTab, ReportCrossTabValues> CrossTabs { get; } = new();
        internal Dictionary<ReportChartGrid, IReadOnlyList<ReportChartPoint>> ChartGrids { get; } = new();
    }
}
