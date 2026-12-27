namespace OfficeIMO.Email;

/// <summary>Escapes and reads the text values of iCalendar and vCard properties.</summary>
internal static class ContentLineText {
    internal static string Escape(string? value) => (value ?? string.Empty).Replace("\\", "\\\\").Replace(";", "\\;")
        .Replace(",", "\\,").Replace("\r\n", "\\n").Replace("\r", "\\n").Replace("\n", "\\n");

    /// <param name="value">The stored value.</param>
    /// <param name="escapedColon">Whether a colon can be escaped too, as Google and older Apple cards do, mostly in web addresses.</param>
    internal static string Unescape(string? value, bool escapedColon = false) {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        var result = new StringBuilder(value!.Length);
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character != '\\' || index + 1 >= value.Length) {
                result.Append(character);
                continue;
            }
            char escaped = value[++index];
            if (escaped is 'n' or 'N') result.Append('\n');
            else if (escaped is ',' or ';' or '\\' || escapedColon && escaped == ':') result.Append(escaped);
            else result.Append('\\').Append(escaped);
        }
        return result.ToString();
    }

    /// <summary>Splits a value at the separators that are not escaped, and reads each part.</summary>
    internal static List<string> Split(string value, char separator, bool escapedColon = false) {
        var parts = new List<string>();
        int start = 0;
        for (int index = 0; index < value.Length; index++) {
            if (value[index] == '\\') {
                index++;
            } else if (value[index] == separator) {
                parts.Add(Unescape(value.Substring(start, index - start), escapedColon));
                start = index + 1;
            }
        }
        parts.Add(Unescape(value.Substring(start), escapedColon));
        return parts;
    }

    /// <summary>Reads a parameter that may be missing. False when it is repeated or does not have exactly one value.</summary>
    internal static bool TryGetSingleParameter(ContentLineProperty property, string name,
        out string? value) {
        value = null;
        ContentLineParameter? found = null;
        foreach (ContentLineParameter parameter in property.Parameters) {
            if (!string.Equals(parameter.Name, name, StringComparison.OrdinalIgnoreCase)) continue;
            if (found != null) return false;
            found = parameter;
        }
        if (found == null) return true;
        if (found.Values.Count != 1 || string.IsNullOrWhiteSpace(found.Values[0])) return false;
        value = found.Values[0];
        return true;
    }
}
