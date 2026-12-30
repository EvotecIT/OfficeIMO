namespace OfficeIMO.Core.Internal;

/// <summary>JSON with comments and JSON5 files are input only: their comments have no place in the data that is written.</summary>
internal static class OfficeRelaxedJson {
    /// <summary>Whether the file name or extension is <c>.jsonc</c> or <c>.json5</c>.</summary>
    internal static bool IsRelaxed(string? path) =>
        path != null && (path.EndsWith(".jsonc", StringComparison.OrdinalIgnoreCase) || path.EndsWith(".json5", StringComparison.OrdinalIgnoreCase));

    /// <summary>Why such a file is not written, or null for any other file.</summary>
    internal static string? WhyNotWritten(string? path) => !IsRelaxed(path) ? null
        : "'" + path!.Substring(path.Length - ".jsonc".Length) + "' files are read but not written, because the comments of an existing file would be lost; write .json instead.";
}
