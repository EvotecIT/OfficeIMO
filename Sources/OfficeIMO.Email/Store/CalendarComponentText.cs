namespace OfficeIMO.Email.Store;

/// <summary>Writes the text of a stored item into a calendar component that the shared calendar projection reads.</summary>
internal static class CalendarComponentText {
    internal static void AddText(ContentLineComponent component, string name, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) component.AddProperty(name, RemoveControls(IcsCalendarCodec.EscapeText(value!)));
    }

    internal static string OneLine(string value) => RemoveControls(value.Replace("\r", string.Empty).Replace("\n", string.Empty));

    /// <summary>Stored text can hold control characters that a calendar file cannot.</summary>
    private static string RemoveControls(string value) => value.Any(IsForbidden)
        ? string.Concat(value.Where(static character => !IsForbidden(character))) : value;

    private static bool IsForbidden(char character) => character < ' ' && character != '\t' || character == '\u007F';
}
