namespace PSWriteOffice.Models;

/// <summary>Families of document properties stored in an Office package.</summary>
public enum OfficeDocumentPropertyKind {
    /// <summary>Core properties such as Title, Author and Keywords.</summary>
    BuiltIn,
    /// <summary>Extended application properties such as Company and Manager.</summary>
    Application,
    /// <summary>Named custom properties.</summary>
    Custom,
}

/// <summary>One Word or Excel document property.</summary>
public sealed class OfficeDocumentPropertyInfo {
    /// <summary>Creates a property descriptor.</summary>
    public OfficeDocumentPropertyInfo(string name, OfficeDocumentPropertyKind kind, object? value, string? customPropertyType = null) {
        Name = name;
        Kind = kind;
        Value = value;
        ValueType = value?.GetType().FullName;
        CustomPropertyType = customPropertyType;
    }

    /// <summary>Property name, as the matching Set- parameter names it for built-in and application properties.</summary>
    public string Name { get; }

    /// <summary>Property family.</summary>
    public OfficeDocumentPropertyKind Kind { get; }

    /// <summary>Property value.</summary>
    public object? Value { get; }

    /// <summary>.NET type name of <see cref="Value"/> when it has one.</summary>
    public string? ValueType { get; }

    /// <summary>Stored custom-property type, for custom properties.</summary>
    public string? CustomPropertyType { get; }
}
