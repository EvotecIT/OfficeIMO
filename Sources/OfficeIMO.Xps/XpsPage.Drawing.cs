using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Xps;

public sealed partial class XpsPage {
    /// <summary>
    /// Writes the solid vector subset of the shared drawing exporter. No markup changes are committed
    /// if any paint, clipping or text operation needs the caller's raster fallback.
    /// </summary>
    internal bool TryDraw(OfficeDrawing drawing, long remaining, long maximumPixels, CancellationToken token) {
        if (remaining <= 0) return false;
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        byte[] svg = OfficeDrawingSvgExporter.ToSvgBytes(drawing, 1, OfficeSvgSizeUnit.Pixel, null, null,
            remaining, token, maximumPixels, diagnostics);
        if (diagnostics.Count > 0) return false;
        using var stream = new MemoryStream(svg, writable: false);
        XElement root = XElement.Load(stream);
        XNamespace ns = _markup.Name.Namespace;
        var clips = new Dictionary<string, string>(StringComparer.Ordinal);
        var canvas = new XElement(ns + "Canvas", new XAttribute("RenderTransform",
            FormattableString.Invariant($"{Width / drawing.Width:R},0,0,{Height / drawing.Height:R},0,0")));
        foreach (XElement definition in root.Descendants().Where(e => e.Name.LocalName == "clipPath")) {
            if (definition.Attribute("id") is not { } id || definition.Elements().Count() != 1 ||
                definition.Attributes().Any(a => a.Name.LocalName != "id")) return false;
            var child = definition.Elements().First();
            if (child.Attributes().Any(a => !GeometryAttribute(a.Name.LocalName)) || Geometry(child) is not string data) return false;
            clips["url(#" + id.Value + ")"] = data;
        }

        bool Paint(XElement parent, XElement source) {
            token.ThrowIfCancellationRequested();
            string kind = source.Name.LocalName;
            if (kind == "defs") return true;
            if (source.Attributes().Any(a => !GeometryAttribute(a.Name.LocalName) && a.Name.LocalName is not
                ("id" or "role" or "aria-label" or "transform" or "clip-path" or "fill" or "fill-rule" or "stroke" or "stroke-width"
                or "stroke-linejoin" or "stroke-linecap" or "stroke-miterlimit" or "opacity"))) return false;
            var element = new XElement(ns + (kind == "g" ? "Canvas" : "Path"));
            if (source.Attribute("transform") is { } transform) {
                if (!transform.Value.StartsWith("matrix(", StringComparison.Ordinal) || !transform.Value.EndsWith(")", StringComparison.Ordinal)) return false;
                string[] numbers = transform.Value.Substring(7, transform.Value.Length - 8).Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                if (numbers.Length != 6 || !numbers.All(Number)) return false;
                element.SetAttributeValue("RenderTransform", string.Join(",", numbers));
            }
            if (source.Attribute("clip-path") is { } clip) {
                if (!clips.TryGetValue(clip.Value, out string? data)) return false;
                element.SetAttributeValue("Clip", "F1 " + data);
            }
            if (source.Attribute("opacity") is { } opacity) element.SetAttributeValue("Opacity", opacity.Value);
            if (kind == "g") {
                if (source.Attributes().Any(a => a.Name.LocalName.StartsWith("stroke", StringComparison.Ordinal) || a.Name.LocalName.StartsWith("fill", StringComparison.Ordinal))) return false;
                foreach (var child in source.Elements()) if (!Paint(element, child)) return false;
            } else {
                if (source.HasElements || Geometry(source) is not string geometry) return false;
                element.SetAttributeValue("Data", ((string?)source.Attribute("fill-rule") == "evenodd" ? "F0 " : "F1 ") + geometry);
                string fill = (string?)source.Attribute("fill") ?? (kind == "line" ? "none" : "#000000");
                string stroke = (string?)source.Attribute("stroke") ?? "none";
                if (!Solid(fill) || !Solid(stroke)) return false;
                if (fill != "none") element.SetAttributeValue("Fill", fill);
                if (stroke != "none") {
                    element.SetAttributeValue("Stroke", stroke);
                    element.SetAttributeValue("StrokeThickness", (string?)source.Attribute("stroke-width") ?? "1");
                    element.SetAttributeValue("StrokeMiterLimit", (string?)source.Attribute("stroke-miterlimit") ?? "4");
                    string cap = (string?)source.Attribute("stroke-linecap") switch { "round" => "Round", "square" => "Square", _ => "Flat" };
                    element.SetAttributeValue("StrokeStartLineCap", cap);
                    element.SetAttributeValue("StrokeEndLineCap", cap);
                    element.SetAttributeValue("StrokeLineJoin", (string?)source.Attribute("stroke-linejoin") switch { "round" => "Round", "bevel" => "Bevel", _ => "Miter" });
                }
            }
            parent.Add(element);
            return true;
        }

        foreach (var child in root.Elements()) if (!Paint(canvas, child)) return false;
        if (!canvas.Descendants(ns + "Path").Any()) return false;
        XElement page = GetMarkup();
        page.Add(canvas);
        ReplaceMarkup(page);
        return true;
    }

    private static bool Solid(string paint) => paint == "none" || paint.Length == 7 && paint[0] == '#' && paint.Skip(1).All(Uri.IsHexDigit);
    private static bool Number(string value) => double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) &&
        !double.IsInfinity(n) && !double.IsNaN(n);
    private static bool GeometryAttribute(string name) => name is "x" or "y" or "width" or "height" or "d" or "x1" or "x2" or "y1" or "y2";
    // The Windows XPS reader requires commas within coordinate pairs, even for
    // SVG outlines that use whitespace. Other path commands need separate grammars.
    private static string? Outline(string? data) {
        if (string.IsNullOrEmpty(data)) return null;
        var output = new System.Text.StringBuilder();
        int coordinates = 0;
        foreach (string part in System.Text.RegularExpressions.Regex.Replace(data!, "[MmLlZz]", " $0 ").Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries)) {
            string value = part;
            if (char.IsLetter(part[0])) {
                if (coordinates % 2 != 0 || "MmLlZz".IndexOf(part[0]) < 0) return null;
                output.Append(' ').Append(part[0]);
                coordinates = 0;
                value = part.Substring(1);
                if (value.Length == 0) continue;
            }
            if (!Number(value)) return null;
            if (coordinates > 0) output.Append(coordinates % 2 == 0 ? ' ' : ',');
            output.Append(value);
            coordinates++;
        }
        return coordinates % 2 == 0 ? output.ToString().Trim() : null;
    }

    private static string? Geometry(XElement element) {
        string Read(string name) => (string?)element.Attribute(name) ?? "0";
        return element.Name.LocalName switch {
            "rect" => $"M{Read("x")},{Read("y")} h{Read("width")} v{Read("height")} h-{Read("width")} Z",
            "line" => $"M{Read("x1")},{Read("y1")} L{Read("x2")},{Read("y2")}",
            "path" => Outline((string?)element.Attribute("d")),
            _ => null
        };
    }
}
