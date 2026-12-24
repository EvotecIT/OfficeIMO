using System.Globalization;

namespace OfficeIMO.Tool.Commands.Convert;

/// <summary>Reads the culture name of the convert command, the batch command and the convert tool.</summary>
internal static class ConvertCulture {
    // Without predefinedOnly, ICU accepts any well-formed name, so a typo would quietly convert with default formats.
    internal static bool TryParse(string name, out CultureInfo? culture, out string error) {
        culture = null;
        error = "Unknown culture '" + name + "'. Use a name such as pl-PL or de-DE.";
        try {
            if (!string.IsNullOrWhiteSpace(name)) culture = CultureInfo.GetCultureInfo(name, predefinedOnly: true);
        } catch (CultureNotFoundException) { }
        return culture != null;
    }
}
