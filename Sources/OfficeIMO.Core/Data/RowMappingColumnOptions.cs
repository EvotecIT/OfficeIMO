using System.Globalization;

namespace OfficeIMO.Data;

/// <summary>Controls one explicit column binding in <see cref="RowMapper{T}"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class RowMappingColumnOptions {
    /// <summary>
    /// Gets or sets whether a missing source column leaves the model's initialized value
    /// unchanged. Present columns still convert and assign normally. Default is false.
    /// </summary>
    public bool Optional { get; set; }

    /// <summary>Gets or sets a culture overriding the reader's conversion culture for this binding.</summary>
    [PowerForge.Fluent.NoFluent]
    public CultureInfo? Culture { get; set; }

    /// <summary>
    /// Gets or sets the exact date/time formats of this column, overriding the reader's format list.
    /// Text that matches none of them is a conversion error unless <see cref="AllowOtherDateTimeFormats"/> is set.
    /// </summary>
    public IReadOnlyList<string>? DateTimeFormats { get; set; }

    /// <summary>
    /// Gets or sets whether text that matches none of <see cref="DateTimeFormats"/> is still parsed as ISO 8601 or by the
    /// culture's own rules. Default is false.
    /// </summary>
    public bool AllowOtherDateTimeFormats { get; set; }

    internal IReadOnlyList<string>? EffectiveDateTimeFormats { get; private set; }

    /// <summary>
    /// Gets or sets a converter overriding the reader's converter for this binding.
    /// Returning false selects built-in conversion; handled results, including null, take
    /// precedence. Parallel mapping may invoke the delegate concurrently.
    /// </summary>
    public Func<object, Type, CultureInfo, (bool ok, object? value)>? TypeConverter { get; set; }

    internal RowMappingColumnOptions Snapshot() {
        if (DateTimeFormats is not null && DateTimeFormats.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("Date/time formats cannot contain empty values.", nameof(DateTimeFormats));
        string[]? formats = DateTimeFormats?.ToArray();
        return new RowMappingColumnOptions {
            Optional = Optional,
            Culture = Culture is null ? null : CultureInfo.ReadOnly((CultureInfo)Culture.Clone()),
            DateTimeFormats = formats,
            AllowOtherDateTimeFormats = AllowOtherDateTimeFormats,
            EffectiveDateTimeFormats = DateTimeFormatList.Create(formats, AllowOtherDateTimeFormats),
            TypeConverter = TypeConverter
        };
    }
}

/// <summary>Culture selection for <see cref="RowMappingColumnOptions"/>.</summary>
public static class RowMappingColumnOptionsExtensions {
    /// <summary>Sets the culture or restores the inherited default when null.</summary>
    public static RowMappingColumnOptions Culture(this RowMappingColumnOptions options, CultureInfo? value) {
        ArgumentNullException.ThrowIfNull(options);
        options.Culture = value;
        return options;
    }
}
