namespace OfficeIMO.BrowserData;

/// <summary>Reads and builds the JSON fields the Chromium and Firefox formats share.</summary>
internal static class JsonBookmarkFields {
    internal static string? Text(this JsonData data, string name) =>
        data.Kind == JsonDataKind.Object && data.TryGetProperty(name, out JsonData value) && value.Kind == JsonDataKind.String ? value.GetString() : null;

    internal static JsonData? Object(this JsonData data, string name) =>
        data.Kind == JsonDataKind.Object && data.TryGetProperty(name, out JsonData value) && value.Kind == JsonDataKind.Object ? value : null;

    internal static IReadOnlyList<JsonData> Children(this JsonData data) =>
        data.TryGetProperty("children", out JsonData value) && value.Kind == JsonDataKind.Array ? value.Items : Array.Empty<JsonData>();

    /// <summary>A whole number stored as a number or as text.</summary>
    internal static long? Whole(this JsonData data, string name) {
        if (!data.TryGetProperty(name, out JsonData value)) return null;
        if (value.Kind == JsonDataKind.String)
            return long.TryParse(value.GetString(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long parsed) ? parsed : null;
        return value.Kind == JsonDataKind.Number && value.TryGetDecimal(out decimal number) && number is >= long.MinValue and <= long.MaxValue
            ? (long)number : null;
    }

    internal static KeyValuePair<string, JsonData> Field(string name, JsonData value) => new(name, value);

    internal static KeyValuePair<string, JsonData> Field(string name, string value) => new(name, JsonData.CreateString(value));

    internal static KeyValuePair<string, JsonData> Field(string name, long value) => new(name, JsonData.CreateNumber(value));

    internal static byte[] Bytes(JsonData data) => new UTF8Encoding(false).GetBytes(data.ToString());

    /// <summary>A time in the round-trip form that backups and saved histories use, or null.</summary>
    internal static DateTimeOffset? Time(this JsonData data, string name) =>
        DateTimeOffset.TryParse(data.Text(name), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
            out DateTimeOffset time) ? time : null;
}
