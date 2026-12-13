namespace OfficeIMO.Reporting;

/// <summary>The parameter values supplied for a report.</summary>
public sealed class ReportParameterBindings {
    private readonly Dictionary<string, object?> _values = new(StringComparer.Ordinal);

    internal ReportParameterBindings() { }

    internal ReportParameterBindings Clone() {
        var copy = new ReportParameterBindings();
        foreach (var pair in _values) copy._values.Add(pair.Key, pair.Value is Array values ? values.Clone() : pair.Value);
        return copy;
    }

    /// <summary>Sets a scalar value or a one-dimensional array for a parameter that accepts multiple values.</summary>
    /// <remarks>A null value or an empty array clears an optional parameter.</remarks>
    public void Set(string name, object? value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        _values[name] = value;
    }

    /// <summary>Sets one range with the same bound type as the report parameter.</summary>
    /// <remarks>
    /// Supply at least one endpoint. Use null for an unbounded endpoint, and an earlier lower value when
    /// supplying both. Calendar-date endpoints require a zero time component. To omit an optional parameter,
    /// call <see cref="Set"/> with null.
    /// </remarks>
    public void SetRange(string name, object? lowerBound, object? upperBound, bool includeLowerBound = true, bool includeUpperBound = true) =>
        Set(name, new ReportParameterRange(lowerBound, upperBound, includeLowerBound, includeUpperBound));

    internal Dictionary<string, object> Snapshot(IReadOnlyList<ReportParameter> parameters, CancellationToken token, int maxValues = int.MaxValue) {
        var result = new Dictionary<string, object>(StringComparer.Ordinal);
        int matched = 0;
        foreach (var parameter in parameters) {
            token.ThrowIfCancellationRequested();
            if (_values.TryGetValue(parameter.Name, out var value)) {
                matched++;
            } else if (parameter.SavedValue is { } saved) {
                value = saved.Value;
            } else if (!parameter.AllowsNull) {
                throw Missing(parameter);
            }

            if (parameter.AllowsNull && (value is null || parameter.AllowsMultipleValues && value is Array { Rank: 1, Length: 0 })) {
                continue;
            }
            object normalized;
            if (parameter.AllowsMultipleValues && value is Array { Rank: 1 } values) {
                if (values.Length == 0) throw Missing(parameter);
                if (values.Length > maxValues) throw new ReportException("REPORT_WORK_LIMIT", parameter.Name,
                    "The supplied parameter values exceed the run work limit.");
                maxValues -= values.Length;
                var snapshot = new object[values.Length];
                int index = 0;
                foreach (object? item in values) {
                    token.ThrowIfCancellationRequested();
                    snapshot[index++] = Normalize(parameter, item);
                }
                normalized = snapshot;
            } else if (parameter.AllowsRange && value is ReportParameterRange range) {
                normalized = NormalizeRange(parameter, range);
            } else {
                normalized = Normalize(parameter, value, checkLimits: false);
            }
            if (parameter.SavedValue is { IsFixed: true } fixedValue && !Equals(normalized, fixedValue.Value)) {
                throw new ReportException("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED", parameter.Name,
                    "Load the report for application data and supply fresh rows to change a parameter used to fetch the saved records.");
            }
            if (normalized is not (object[] or ReportParameterRange) && !parameter.AcceptsValue(normalized)) throw OutsideLimits(parameter);
            result.Add(parameter.Name, normalized);
        }

        if (matched != _values.Count) {
            var declared = new HashSet<string>(parameters.Select(parameter => parameter.Name), StringComparer.Ordinal);
            foreach (string name in _values.Keys) {
                token.ThrowIfCancellationRequested();
                if (!declared.Contains(name)) {
                    throw new ReportException("REPORT_PARAMETER_UNKNOWN", name, "The report does not declare this parameter.");
                }
            }
        }
        return result;
    }

    private static object Normalize(ReportParameter parameter, object? value, bool checkLimits = true) {
        if (parameter.ValueType == typeof(double) && value is int or uint or short or ushort or byte or sbyte or float) {
            value = Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture);
        }
        if (parameter.ValueType == typeof(int) && value is long or short or ushort or byte or sbyte or uint) {
            long number = Convert.ToInt64(value, System.Globalization.CultureInfo.InvariantCulture);
            if (number is < int.MinValue or > int.MaxValue) throw OutsideLimits(parameter);
            value = (int)number;
        }
        if (value is null || !parameter.ValueType.IsInstanceOfType(value)) {
            throw new ReportException("REPORT_PARAMETER_TYPE", parameter.Name,
                $"Supply a non-null value compatible with {parameter.ValueType.Name}.");
        }
        if (parameter.IsDateOnly && value is DateTime date && date.TimeOfDay != TimeSpan.Zero) {
            throw new ReportException("REPORT_PARAMETER_TYPE", parameter.Name, "Supply a calendar date with no time component.");
        }
        if (checkLimits && !parameter.AcceptsValue(value)) throw OutsideLimits(parameter);
        return value;
    }

    private static ReportParameterRange NormalizeRange(ReportParameter parameter, ReportParameterRange range) {
        var lower = range.Lower is null ? null : Normalize(parameter, range.Lower);
        var upper = range.Upper is null ? null : Normalize(parameter, range.Upper);
        if ((lower is null && upper is null) || (lower is not null && upper is not null && ReportParameterRange.Compare(lower, upper) >= 0)) {
            throw new ReportException("REPORT_PARAMETER_RANGE", parameter.Name,
                "Supply at least one endpoint and place the lower endpoint before the upper endpoint.");
        }
        return range with { Lower = lower, Upper = upper };
    }

    private static ReportException Missing(ReportParameter parameter) =>
        new("REPORT_PARAMETER_MISSING", parameter.Name, "Supply a value for this report parameter.");

    private static ReportException OutsideLimits(ReportParameter parameter) =>
        new("REPORT_PARAMETER_RANGE", parameter.Name, "The supplied value exceeds the report parameter limits.");
}
