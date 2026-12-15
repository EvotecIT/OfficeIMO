namespace OfficeIMO.OneNote;

/// <summary>
/// Maps the native MS-ONE COLORREF layout (0x00BBGGRR, with a nonzero high byte for automatic or no color)
/// to and from the opaque colors exposed by the typed model.
/// </summary>
internal static class OneNoteColorRef {
    internal static OfficeColor? ToColor(uint? colorRef) {
        if (!colorRef.HasValue || (colorRef.Value & 0xFF000000U) != 0) return null;
        uint value = colorRef.Value;
        return OfficeColor.FromRgb((byte)(value & 0xFFU), (byte)((value >> 8) & 0xFFU), (byte)((value >> 16) & 0xFFU));
    }

    internal static uint FromColor(OfficeColor color) =>
        ((uint)color.B << 16) | ((uint)color.G << 8) | color.R;
}
