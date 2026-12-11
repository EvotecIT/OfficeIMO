using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Shorthands the Visio tests use for SVG text and for one options set exported in several formats.</summary>
internal static class VisioImageTestExtensions {
    internal static string ToSvgText(this VisioPage page, VisioImageExportOptions? options = null) =>
        Encoding.UTF8.GetString(page.ToImage((options ?? new VisioImageExportOptions()).WithFormat(OfficeImageExportFormat.Svg)).Bytes);

    internal static string ToSvgText(this VisioDocument document, VisioImageExportOptions? options = null) =>
        Encoding.UTF8.GetString(document.ToImage((options ?? new VisioImageExportOptions()).WithFormat(OfficeImageExportFormat.Svg)).Bytes);

    internal static T WithFormat<T>(this T options, OfficeImageExportFormat format) where T : OfficeImageExportOptions {
        var copy = (T)options.Clone();
        copy.Format = format;
        return copy;
    }
}
