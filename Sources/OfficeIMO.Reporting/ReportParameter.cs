namespace OfficeIMO.Reporting;

/// <summary>A parameter declared by a report definition.</summary>
public sealed class ReportParameter {
    private readonly HashSet<object>? _choiceValues;

    internal ReportParameter(string name, Type valueType, double? minimum = null, double? maximum = null,
        int? maxLength = null, IEnumerable<ReportParameterChoice>? choices = null, bool isOptional = false,
        bool allowsMultipleValues = false, bool allowsRange = false, bool allowsCustomValues = false) {
        Name = name;
        ValueType = valueType;
        Minimum = minimum;
        Maximum = maximum;
        MaxLength = maxLength;
        IsOptional = isOptional;
        AllowsMultipleValues = allowsMultipleValues;
        AllowsRange = allowsRange;
        AllowsCustomValues = allowsCustomValues;
        var ordered = choices?.ToArray() ?? Array.Empty<ReportParameterChoice>();
        Choices = Array.AsReadOnly(ordered);
        if (ordered.Length != 0 && !allowsCustomValues) _choiceValues = new HashSet<object>(ordered.Select(choice => choice.Value));
    }

    /// <summary>Gets the name used when binding the parameter.</summary>
    public string Name { get; }

    /// <summary>Gets the normalized CLR type of an individual value or range endpoint.</summary>
    public Type ValueType { get; }
    /// <summary>Gets whether the caller can omit this parameter.</summary>
    public bool IsOptional { get; }
    /// <summary>Gets whether this parameter accepts an array of individual values.</summary>
    public bool AllowsMultipleValues { get; }
    /// <summary>Gets whether this parameter accepts a range.</summary>
    public bool AllowsRange { get; }
    /// <summary>Gets whether supplied date values and endpoints must have no time component.</summary>
    public bool IsDateOnly { get; internal init; }
    internal bool AllowsCustomValues { get; }
    internal double? Minimum { get; }
    internal double? Maximum { get; }
    internal int? MaxLength { get; }
    internal IReadOnlyList<ReportParameterChoice> Choices { get; }
    internal (object Value, bool IsFixed)? SavedValue { get; private init; }

    internal ReportParameter WithSavedValue(object value, bool isFixed) =>
        new(Name, ValueType, Minimum, Maximum, MaxLength, Choices, IsOptional, AllowsMultipleValues, AllowsRange, AllowsCustomValues) {
            SavedValue = (value, isFixed), IsDateOnly = IsDateOnly
        };

    internal bool AcceptsValue(object value) {
        if (value is double number && (double.IsNaN(number) || double.IsInfinity(number)
            || number < Minimum || number > Maximum)) return false;
        if (value is string text && text.Length > MaxLength) return false;
        return _choiceValues is null || _choiceValues.Contains(value);
    }
}

internal sealed record ReportParameterChoice(object Value, string Label);
