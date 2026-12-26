namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    // This is only a fast path for deciding whether to obtain font metrics;
    // the length parser, not this substring test, validates dimension tokens.
    private static bool ContainsCharacterUnit(string value) => value.IndexOf("ch", StringComparison.OrdinalIgnoreCase) >= 0;

    /// <summary>Tells whether a declared length, such as <c>10ch</c>, is measured with the element's own font.</summary>
    internal static bool UsesCharacterUnit(HtmlComputedStyle computed) {
        foreach (KeyValuePair<string, string> property in computed.Properties) {
            if (property.Key.StartsWith("--", StringComparison.Ordinal)) continue;
            string value = property.Value;
            for (int index = value.IndexOf("ch", StringComparison.OrdinalIgnoreCase); index >= 0;
                index = value.IndexOf("ch", index + 2, StringComparison.OrdinalIgnoreCase)) {
                bool afterNumber = index > 0 && (value[index - 1] is >= '0' and <= '9' or '.');
                if (afterNumber && (index + 2 == value.Length || !char.IsLetterOrDigit(value[index + 2]))) return true;
            }
        }
        return false;
    }
}
