namespace OfficeIMO.Reporting;

/// <summary>A parameter declared by a report definition.</summary>
public sealed class ReportParameter {
    private readonly HashSet<object>? _choiceValues;
    private readonly IReadOnlyList<ReportParameterChoice> _choices;

    internal ReportParameter(string name, Type valueType, double? minimum = null, double? maximum = null,
        int? maxLength = null, IEnumerable<ReportParameterChoice>? choices = null, bool isOptional = false,
        bool allowsMultipleValues = false, bool allowsRange = false, bool allowsCustomValues = false,
        Source source = default) {
        Name = name;
        ValueType = valueType;
        Declaration = source;
        Minimum = minimum;
        Maximum = maximum;
        MaxLength = maxLength;
        AllowsNull = isOptional;
        AllowsMultipleValues = allowsMultipleValues;
        AllowsRange = allowsRange;
        AllowsCustomValues = allowsCustomValues;
        _choices = choices is null ? Array.Empty<ReportParameterChoice>() : new ReportReadOnlyList<ReportParameterChoice>(choices);
        if (_choices.Count != 0 && !allowsCustomValues) _choiceValues = new HashSet<object>(_choices.Select(choice => choice.Value));
    }

    /// <summary>Gets the name used when binding the parameter.</summary>
    public string Name { get; }

    /// <summary>Gets the stored prompt text, or null when no constant prompt is available. It may contain sensitive text.</summary>
    public string? Prompt => Declaration.Prompt;

    /// <summary>Gets the qualified field that supplies the prompt choices when the declaration identifies one.</summary>
    public string? LookupField => Declaration.Lookup?.Field;

    /// <summary>Gets whether the declaration binds to a command or procedure. Null means the binding is unknown.</summary>
    public bool? IsCommandParameter => Declaration.IsCommandParameter;

    internal readonly record struct Source(string? Prompt, (string Field, int Ordinal)? Lookup = null, bool? IsCommandParameter = null);

    internal Source Declaration { get; }

    /// <summary>Gets the normalized CLR type of an individual value or range endpoint.</summary>
    public Type ValueType { get; }
    /// <summary>Gets whether the caller can omit this parameter, because it accepts no value or the report supplies one.</summary>
    public bool IsOptional => AllowsNull || SavedValue is not null;
    /// <summary>Whether a null value is valid. A parameter with only a default is optional but still rejects null.</summary>
    internal bool AllowsNull { get; }
    internal bool RejectsEmptyText { get; init; }
    /// <summary>Gets whether this parameter accepts an array of individual values.</summary>
    public bool AllowsMultipleValues { get; }
    /// <summary>Gets whether this parameter accepts a range.</summary>
    public bool AllowsRange { get; }
    /// <summary>Gets whether supplied date values and endpoints must have no time component.</summary>
    public bool IsDateOnly { get; internal init; }
    internal bool AllowsCustomValues { get; }
    /// <summary>Gets the inclusive lower bound for each numeric value, or null when none applies.</summary>
    public double? Minimum { get; }
    /// <summary>Gets the inclusive upper bound for each numeric value, or null when none applies.</summary>
    public double? Maximum { get; }
    /// <summary>Gets the maximum number of UTF-16 code units per text value, or null when none applies.</summary>
    public int? MaxLength { get; }
    /// <summary>Gets whether each supplied value must be one of the declared choices.</summary>
    public bool RestrictsToChoices => _choiceValues is not null;

    /// <summary>Returns the declared choices in order. Values and labels may contain sensitive report data.</summary>
    public IReadOnlyList<ReportParameterChoice> Choices => _choices;

    internal (object Value, bool IsFixed)? SavedValue { get; private init; }

    internal ReportParameter WithSavedValue(object value, bool isFixed) =>
        new(Name, ValueType, Minimum, Maximum, MaxLength, _choices, AllowsNull, AllowsMultipleValues, AllowsRange, AllowsCustomValues, Declaration) {
            SavedValue = (value, isFixed), IsDateOnly = IsDateOnly, RejectsEmptyText = RejectsEmptyText
        };

    internal ReportParameter WithNullAllowed() =>
        new(Name, ValueType, Minimum, Maximum, MaxLength, _choices, isOptional: true, AllowsMultipleValues, AllowsRange, AllowsCustomValues, Declaration) {
            SavedValue = SavedValue, IsDateOnly = IsDateOnly, RejectsEmptyText = RejectsEmptyText
        };

    internal bool AcceptsValue(object value) {
        if (value is double number && (double.IsNaN(number) || double.IsInfinity(number)
            || number < Minimum || number > Maximum)) return false;
        if (value is string text && (text.Length > MaxLength || RejectsEmptyText && text.Length == 0)) return false;
        return _choiceValues is null || _choiceValues.Contains(value);
    }
}

/// <summary>One input option declared by a report, independent of any saved selection.</summary>
public sealed class ReportParameterChoice {
    internal ReportParameterChoice(object value, string label) => (Value, Label) = (value, label);

    /// <summary>Gets the typed value to supply when binding the parameter.</summary>
    public object Value { get; }

    /// <summary>Gets the display label, or an empty string when the report provides no label.</summary>
    public string Label { get; }
}
