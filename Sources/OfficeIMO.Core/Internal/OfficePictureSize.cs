namespace OfficeIMO.Core.Internal;

/// <summary>Compares the size a document shows a picture in with the size the picture has by itself.</summary>
internal static class OfficePictureSize {
    /// <summary>
    /// Whether a size differs from the picture's own size, at 96 DPI or at the resolution stored in the picture, by more than a
    /// pixel and one percent. A size that isn't stated, or a picture whose own size is unknown, doesn't count as different.
    /// </summary>
    internal static bool Differs(OfficeImageInfo? info, OfficeLength? width, OfficeLength? height) =>
        info != null && Differs(info, width, height, 96D, 96D) && Differs(info, width, height, info.DpiX, info.DpiY);

    private static bool Differs(OfficeImageInfo info, OfficeLength? width, OfficeLength? height, double dpiX, double dpiY) =>
        Differs(info.Width, width, dpiX) || Differs(info.Height, height, dpiY);

    private static bool Differs(int pixels, OfficeLength? shown, double dpi) {
        if (pixels <= 0 || shown == null) return false;
        double own = pixels * 96D / (dpi > 0D ? dpi : 96D);
        return Math.Abs(shown.Value.ToPixels() - own) > Math.Max(1D, own * 0.01D);
    }
}
