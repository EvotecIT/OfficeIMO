using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Whether every path of a custom geometry leaves out its fill (<c>fill="none"</c>) or its outline
    /// (<c>stroke="0"</c>), or null when the paths differ, which one shape cannot show.
    /// </summary>
    private static bool? OmitsNativeCustomPathPaint(OfficeXmlNode properties, bool fill) {
        bool[] omitted = properties.IsNone ? Array.Empty<bool>()
            : properties.Child(WordXml.A, "custGeom").Child(WordXml.A, "pathLst").Elements(WordXml.A, "path")
                .Select(path => fill ? path.Attr("fill") == "none" : path.Attr("stroke") is "0" or "false").ToArray();
        return omitted.Length == 0 || !omitted.Contains(true) ? false : omitted.Contains(false) ? null : true;
    }

    /// <summary>
    /// The outline a shape stores as its own path (<c>a:custGeom</c>), scaled from the path's coordinate space to the
    /// shape's size. Points that name guides need the guide formulas, which this reader leaves to the caller.
    /// </summary>
    private static OfficeShape? CreateNativeCustomGeometryShape(OfficeXmlNode properties, double width, double height,
        bool horizontalFlip, bool verticalFlip) {
        OfficeXmlNode paths = properties.IsNone ? default : properties.Child(WordXml.A, "custGeom").Child(WordXml.A, "pathLst");
        if (paths.IsNone || width <= 0D || height <= 0D) return null;
        var commands = new List<OfficePathCommand>();
        foreach (OfficeXmlNode path in paths.Elements(WordXml.A, "path")) {
            // A path without its own size uses the shape's size in English Metric Units.
            double pathWidth = path.Int64Attr("w") is > 0 and long w ? w : width * 12700D;
            double pathHeight = path.Int64Attr("h") is > 0 and long h ? h : height * 12700D;
            foreach (OfficeXmlNode command in path.Elements()) {
                if (command.Is(WordXml.A, "close")) {
                    commands.Add(OfficePathCommand.Close());
                    continue;
                }
                var points = new List<OfficePoint>();
                foreach (OfficeXmlNode point in command.Elements(WordXml.A, "pt")) {
                    if (!double.TryParse(point.Attr("x"), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out double x) ||
                        !double.TryParse(point.Attr("y"), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out double y)) return null;
                    x *= width / pathWidth;
                    y *= height / pathHeight;
                    // Scaling can pass the shape's edge by a rounding error; an outline that really leaves the shape cannot be drawn in it.
                    if (!(x >= -0.05D && y >= -0.05D && x <= width + 0.05D && y <= height + 0.05D)) return null;
                    x = Math.Max(0D, Math.Min(x, width));
                    y = Math.Max(0D, Math.Min(y, height));
                    points.Add(new OfficePoint(horizontalFlip ? width - x : x, verticalFlip ? height - y : y));
                }
                switch (command.LocalName) {
                    case "moveTo" when points.Count == 1: commands.Add(OfficePathCommand.MoveTo(points[0])); break;
                    case "lnTo" when points.Count == 1: commands.Add(OfficePathCommand.LineTo(points[0])); break;
                    case "quadBezTo" when points.Count == 2: commands.Add(OfficePathCommand.QuadraticBezierTo(points[0], points[1])); break;
                    case "cubicBezTo" when points.Count == 3: commands.Add(OfficePathCommand.CubicBezierTo(points[0], points[1], points[2])); break;
                    default: return null;
                }
            }
        }
        return commands.Count > 1 && commands[0].Kind == OfficePathCommandKind.MoveTo &&
            commands.Any(command => command.Kind is not (OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close))
            ? OfficeShape.Path(width, height, commands)
            : null;
    }
}
