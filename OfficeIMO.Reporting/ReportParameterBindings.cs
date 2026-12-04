namespace OfficeIMO.Reporting;

/// <summary>Caller-supplied parameter values for one report preparation.</summary>
public sealed class ReportParameterBindings {
    private readonly Dictionary<string, object?> _values = new(StringComparer.Ordinal);

    internal ReportParameterBindings() { }

    /// <summary>Sets or replaces a scalar parameter value.</summary>
    public void Set(string name, object? value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        _values[name] = value;
    }

    internal Dictionary<string, object> Snapshot(IReadOnlyList<ReportParameter> parameters, CancellationToken token) {
        var result = new Dictionary<string, object>(StringComparer.Ordinal);
        foreach (var parameter in parameters) {
            token.ThrowIfCancellationRequested();
            if (!_values.TryGetValue(parameter.Name, out var value)) {
                if (parameter.SavedValue is not { } saved) {
                    throw new ReportException("REPORT_PARAMETER_MISSING", parameter.Name, "Supply a value for this report parameter.");
                }
                value = saved.Value;
            }
            if (parameter.ValueType == typeof(double) && value is int or uint or short or ushort or byte or sbyte or float) {
                value = Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture);
            }
            if (value is null || !parameter.ValueType.IsInstanceOfType(value)) {
                throw new ReportException("REPORT_PARAMETER_TYPE", parameter.Name,
                    $"Supply a non-null value compatible with {parameter.ValueType.Name}.");
            }
            if (parameter.SavedValue is { IsFixed: true } fixedValue && !Equals(value, fixedValue.Value)) {
                throw new ReportException("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED", parameter.Name,
                    "Load the report for application data and supply fresh rows to change a parameter used to fetch the saved records.");
            }
            if (!parameter.AcceptsValue(value)) {
                throw new ReportException("REPORT_PARAMETER_RANGE", parameter.Name,
                    "The supplied value exceeds the report parameter limits.");
            }
            result.Add(parameter.Name, value);
        }

        foreach (string name in _values.Keys) {
            token.ThrowIfCancellationRequested();
            if (!result.ContainsKey(name)) {
                throw new ReportException("REPORT_PARAMETER_UNKNOWN", name, "The report does not declare this parameter.");
            }
        }
        return result;
    }
}
