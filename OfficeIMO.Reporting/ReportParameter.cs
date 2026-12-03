namespace OfficeIMO.Reporting;

/// <summary>A parameter declared by a report definition.</summary>
public sealed class ReportParameter {
    internal ReportParameter(string name, Type valueType, Func<object, bool> acceptsValue) =>
        (Name, ValueType, AcceptsValue) = (name, valueType, acceptsValue);

    /// <summary>Gets the name used when binding the parameter.</summary>
    public string Name { get; }

    /// <summary>Gets the normalized CLR type of the parameter value.</summary>
    public Type ValueType { get; }
    internal Func<object, bool> AcceptsValue { get; }
}
