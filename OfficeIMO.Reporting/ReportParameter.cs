namespace OfficeIMO.Reporting;

/// <summary>A parameter declared by a report definition.</summary>
public sealed class ReportParameter {
    private readonly HashSet<double>? _choiceValues;

    internal ReportParameter(string name, Type valueType, double? minimum = null, double? maximum = null,
        int? maxLength = null, IEnumerable<ReportParameterChoice>? choices = null) {
        Name = name;
        ValueType = valueType;
        Minimum = minimum;
        Maximum = maximum;
        MaxLength = maxLength;
        var ordered = choices?.ToArray() ?? Array.Empty<ReportParameterChoice>();
        Choices = Array.AsReadOnly(ordered);
        if (ordered.Length != 0) _choiceValues = new HashSet<double>(ordered.Select(choice => choice.Value));
    }

    /// <summary>Gets the name used when binding the parameter.</summary>
    public string Name { get; }

    /// <summary>Gets the normalized CLR type of the parameter value.</summary>
    public Type ValueType { get; }
    internal double? Minimum { get; }
    internal double? Maximum { get; }
    internal int? MaxLength { get; }
    internal IReadOnlyList<ReportParameterChoice> Choices { get; }
    internal (object Value, bool IsFixed)? SavedValue { get; private init; }

    internal ReportParameter WithSavedValue(object value, bool isFixed) =>
        new(Name, ValueType, Minimum, Maximum, MaxLength, Choices) { SavedValue = (value, isFixed) };

    internal bool AcceptsValue(object value) {
        if (value is double number && (double.IsNaN(number) || double.IsInfinity(number)
            || number < Minimum || number > Maximum)) return false;
        if (value is string text && text.Length > MaxLength) return false;
        return _choiceValues is null || (value is double selected && _choiceValues.Contains(selected));
    }
}

internal sealed record ReportParameterChoice(double Value, string Label);
