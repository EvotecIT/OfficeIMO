namespace OfficeIMO.Drawing;

/// <summary>Exports one options set in several formats without changing the caller's options.</summary>
internal static class ImageOptionsTestExtensions {
    internal static T WithFormat<T>(this T options, OfficeImageExportFormat format) where T : OfficeImageExportOptions {
        var copy = (T)options.Clone();
        copy.Format = format;
        return copy;
    }
}
