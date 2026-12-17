namespace OfficeIMO.Word;

internal static class WordTextBoxHorizontalAlignmentSerializer {
    // Older text boxes may include whitespace or noncanonical casing around the alignment.
    internal static WordHorizontalPlacement FromString(string? value) =>
        value != null && WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(value.Trim().ToLowerInvariant(), out WordHorizontalPlacement placement)
            ? placement : WordHorizontalPlacement.Center;
}
