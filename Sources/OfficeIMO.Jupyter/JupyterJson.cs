using System.Text;

namespace OfficeIMO.Jupyter;

internal static class JupyterJson {
    internal static JsonElement StringValue(string text) => JsonSerializer.SerializeToElement(text, JupyterJsonContext.Default.String);

    internal static JsonElement Property(JsonElement owner, string name) =>
        owner.ValueKind == JsonValueKind.Object && owner.TryGetProperty(name, out JsonElement value) ? value : default;

    internal static string? String(JsonElement owner, string name) {
        JsonElement property = Property(owner, name);
        return property.ValueKind == JsonValueKind.String ? Text(property) : null;
    }

    internal static int? Integer(JsonElement owner, string name) {
        JsonElement property = Property(owner, name);
        return property.ValueKind == JsonValueKind.Number && property.TryGetInt32(out int value) ? value : null;
    }

    internal static Dictionary<string, JsonElement> ReadMap(JsonElement value, Func<string, string>? mapName = null) {
        var map = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        if (value.ValueKind == JsonValueKind.Object) {
            foreach (JsonProperty property in value.EnumerateObject()) {
                map[mapName?.Invoke(property.Name) ?? property.Name] = property.Value;
            }
        }
        return map;
    }

    internal static Dictionary<string, JsonElement> CopyMap(IReadOnlyDictionary<string, JsonElement>? source) {
        var map = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        if (source != null) {
            foreach (KeyValuePair<string, JsonElement> property in source) {
                map.Add(property.Key, CloneValue(property.Value));
            }
        }
        return map;
    }

    internal static JsonElement CloneValue(JsonElement value) {
        if (value.ValueKind == JsonValueKind.Undefined) throw new ArgumentException("A defined JSON value is required.", nameof(value));
        return value.Clone();
    }

    /// <summary>The text of a JSON string. An escaped half of a surrogate pair, which some writers store, becomes U+FFFD.</summary>
    internal static string Text(JsonElement value) {
        try {
            return value.GetString()!;
        } catch (InvalidOperationException) {
            using JsonDocument repaired = JsonDocument.Parse(RepairSurrogates(value.GetRawText()));
            return repaired.RootElement.GetString()!;
        }
    }

    private static string RepairSurrogates(string json) {
        var repaired = new StringBuilder(json);
        for (int index = 0; index < json.Length; index++) {
            if (json[index] != '\\') continue;
            if (Escaped(index) is not { } first) {
                index++;
                continue;
            }
            bool pair = char.IsHighSurrogate(first) && Escaped(index + 6) is { } second && char.IsLowSurrogate(second);
            if (!pair && char.IsSurrogate(first)) repaired.Remove(index + 2, 4).Insert(index + 2, "FFFD");
            index += pair ? 11 : 5;
        }
        return repaired.ToString();

        char? Escaped(int start) => start + 6 <= json.Length && json[start] == '\\' && json[start + 1] == 'u'
            && ushort.TryParse(json.Substring(start + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ushort unit) ? (char)unit : null;
    }

    internal static string ReadText(JsonElement value) => ReadText(value, int.MaxValue, out _);

    internal static string ReadText(JsonElement value, int maxChars, out bool truncated) {
        truncated = false;
        if (value.ValueKind == JsonValueKind.String) {
            return LimitText(Text(value), maxChars, out truncated);
        }
        if (value.ValueKind != JsonValueKind.Array) return string.Empty;
        var text = new StringBuilder(Math.Min(maxChars, 512));
        foreach (JsonElement part in value.EnumerateArray()) {
            if (part.ValueKind != JsonValueKind.String) continue;
            string fragment = LimitText(Text(part), maxChars - text.Length, out truncated);
            text.Append(fragment);
            if (truncated) break;
        }
        return text.ToString();
    }

    internal static string LimitText(string text, int maxChars, out bool truncated) {
        truncated = text.Length > maxChars;
        if (!truncated) return text;
        if (maxChars > 0 && char.IsHighSurrogate(text[maxChars - 1])) maxChars--;
        return text.Substring(0, maxChars);
    }

    internal static bool WriteOriginal(Utf8JsonWriter writer, string name, JsonElement value) {
        if (value.ValueKind == JsonValueKind.Undefined) return false;
        writer.WritePropertyName(name);
        value.WriteTo(writer);
        return true;
    }

    internal static void WriteMap(Utf8JsonWriter writer, string name, IReadOnlyDictionary<string, JsonElement> map) {
        writer.WriteStartObject(name);
        foreach (KeyValuePair<string, JsonElement> property in map) {
            writer.WritePropertyName(property.Key);
            property.Value.WriteTo(writer);
        }
        writer.WriteEndObject();
    }

    internal static void CopyProperties(Utf8JsonWriter writer, JsonElement owner, Func<JsonProperty, bool> include) {
        if (owner.ValueKind != JsonValueKind.Object) return;
        foreach (JsonProperty property in owner.EnumerateObject()) {
            if (include(property)) property.WriteTo(writer);
        }
    }
}
