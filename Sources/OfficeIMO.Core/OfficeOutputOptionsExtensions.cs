using System.Globalization;

namespace OfficeIMO;

/// <summary>Fluent settings common to every output format.</summary>
public static class OfficeOutputOptionsExtensions {
    /// <summary>Sets the formatting culture, or restores the format default when null.</summary>
    public static T Culture<T>(this T options, CultureInfo? value) where T : OfficeOutputOptions {
        ArgumentNullException.ThrowIfNull(options);
        options.Culture = value;
        return options;
    }
}
