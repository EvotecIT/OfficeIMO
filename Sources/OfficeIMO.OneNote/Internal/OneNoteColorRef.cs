namespace OfficeIMO.OneNote;

/// <summary>
/// Maps the native MS-ONE COLORREF layout (0x00BBGGRR, with a nonzero high byte for automatic or no color)
/// to and from the ARGB values exposed by the typed model.
/// </summary>
internal static class OneNoteColorRef {
    internal static uint? ToArgb(uint? colorRef) {
        if (!colorRef.HasValue || (colorRef.Value & 0xFF000000U) != 0) return null;
        uint value = colorRef.Value;
        return 0xFF000000U | ((value & 0xFFU) << 16) | (value & 0xFF00U) | ((value >> 16) & 0xFFU);
    }

    internal static uint FromArgb(uint argb) =>
        ((argb & 0xFFU) << 16) | (argb & 0xFF00U) | ((argb >> 16) & 0xFFU);
}
