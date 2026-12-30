namespace OfficeIMO.Json;

/// <summary>The syntax <see cref="JsonData.Parse(string, JsonSyntax)"/> accepts.</summary>
public enum JsonSyntax {
    /// <summary>JSON as RFC 8259 defines it.</summary>
    Strict = 0,
    /// <summary>JSON with <c>//</c> and <c>/* */</c> comments and trailing commas, as in <c>.jsonc</c> settings files.</summary>
    Comments,
    /// <summary>JSON5 1.0.0, as in <c>.json5</c> files: also unquoted names, single-quoted strings, hexadecimal numbers and the rest of that specification.</summary>
    Json5
}

/// <summary>Which syntax a file is read with.</summary>
internal static class JsonSyntaxes {
    /// <summary>Gets the syntax a file name or extension asks for: relaxed only for <c>.jsonc</c> and <c>.json5</c>.</summary>
    public static JsonSyntax FromPath(string? path) {
        if (path is null) return JsonSyntax.Strict;
        if (path.EndsWith(".jsonc", StringComparison.OrdinalIgnoreCase)) return JsonSyntax.Comments;
        return path.EndsWith(".json5", StringComparison.OrdinalIgnoreCase) ? JsonSyntax.Json5 : JsonSyntax.Strict;
    }
}
