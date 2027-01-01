using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    // Coordinates inside a shape count hundredths of a point.
    private const double OdpPathUnits = 100D;

    /// <summary>
    /// Writes the outline of a shape other than a rectangle: a line with its direction, an ellipse, one path, or a custom shape when it
    /// holds text or has parts of its own. Returns null when a rectangle has to stand for it, which <paramref name="exact"/> then tells.
    /// </summary>
    private static OdpShape? AddOdpOutline(PowerPointShape source, OdpSlide target, OfficeRect bounds, out bool exact) {
        exact = true;
        bool flipX = source.HorizontalFlip == true, flipY = source.VerticalFlip == true, text = source is PowerPointTextBox;
        bool custom = source.GeometryPropertiesForExport().Child(Drawing, "custGeom").Exists;
        string preset = custom ? string.Empty : PowerPointSlideImageRenderer.GetAutoShapePresetName(source) ?? (source is PowerPointConnector ? "line" : "rect");
        double width = bounds.Width.ToPoints(), height = bounds.Height.ToPoints();
        bool line = PowerPointSlideImageRenderer.IsLineShape(source);
        if (!custom && !text && (preset is "line" or "lineInv" or "straightConnector1" || line && (width <= 0D || height <= 0D))) {
            OfficePoint start = Turn(flipX ? width : 0D, flipY != (preset == "lineInv") ? height : 0D), end = Turn(flipX ? 0D : width, flipY != (preset == "lineInv") ? 0D : height);
            return target.AddLine(OfficeLength.Points(start.X), OfficeLength.Points(start.Y), OfficeLength.Points(end.X), OfficeLength.Points(end.Y), source.Name);
        }
        // Words in a rectangle stay upright when it is mirrored sideways, and turn over when it is mirrored the other way.
        if (text && flipY) exact = false;
        if (!custom && preset == "rect") return null;
        if (!custom && !text && preset == "ellipse") return target.AddEllipse(bounds, source.Name);
        if (!(width > 0D && height > 0D) || !PowerPointSlideImageRenderer.TryCreateShapeGeometry(source, width, height, out OfficePresetGeometry? geometry, Stretch(width, source.Width), Stretch(height, source.Height))) { exact = false; return null; }
        // ODP has no lighter and darker parts of one fill.
        if (geometry!.Parts.Any(static part => part.Fill is not (OfficePresetPartFill.Normal or OfficePresetPartFill.None))) exact = false;
        bool single = !text && (geometry.IsPlain || line);
        IReadOnlyList<OfficeShape> outlines = single ? new[] { geometry.Outline } : geometry.Parts.Select(static part => part.Shape).ToArray();
        if (outlines.Sum(static outline => outline.PathCommands.Count) > OdgShape.MaximumGeometryItems) { exact = false; return null; }

        OdpShape result = target.AddRectangle(bounds, source.Name);
        var viewBox = new XAttribute(OdfNamespaces.Svg + "viewBox", "0 0 " + Unit(width) + " " + Unit(height));
        if (single) {
            result.Element.Name = OdfNamespaces.Draw + "path";
            result.Element.Add(viewBox, new XAttribute(OdfNamespaces.Svg + "d", Path(geometry.Outline)));
            if (!line) result.FillRule = OfficeFillRule.NonZero;
            return result;
        }
        var path = new StringBuilder();
        foreach (OfficePresetPart part in geometry.Parts) {
            if (path.Length > 0) path.Append(' ');
            path.Append(Path(part.Shape));
            if (line || part.Fill == OfficePresetPartFill.None) path.Append(" F");
            if (!part.Stroked) path.Append(" S");
            path.Append(" N");
        }
        var area = geometry.TextArea;
        if (!(area.Width > 0D && area.Height > 0D)) area = (0D, 0D, width, height);
        double left = flipX ? width - area.X - area.Width : area.X, top = flipY ? height - area.Y - area.Height : area.Y;
        result.Element.Name = OdfNamespaces.Draw + "custom-shape";
        result.Element.Add(new XElement(OdfNamespaces.Draw + "enhanced-geometry", viewBox, new XAttribute(OdfNamespaces.Draw + "type", "non-primitive"),
            new XAttribute(OdfNamespaces.Draw + "text-areas", string.Join(" ", new[] { left, top, left + area.Width, top + area.Height }.Select(Unit))),
            new XAttribute(OdfNamespaces.Draw + "enhanced-path", path.ToString())));
        return result;

        // A group stretches the corners of a shape with it.
        static double Stretch(double shown, OfficeLength own) => own.ToPoints() is > 0D and var length ? shown / length : 1D;

        OfficePoint Turn(double x, double y) {
            double angle = (source.Rotation ?? 0D) * Math.PI / 180D, fromX = x - width / 2D, fromY = y - height / 2D;
            return new OfficePoint(bounds.Left.ToPoints() + width / 2D + fromX * Math.Cos(angle) - fromY * Math.Sin(angle),
                bounds.Top.ToPoints() + height / 2D + fromX * Math.Sin(angle) + fromY * Math.Cos(angle));
        }

        string Path(OfficeShape outline) {
            var data = new StringBuilder();
            foreach (OfficePathCommand command in ReadPathCommands(outline)) {
                if (data.Length > 0) data.Append(' ');
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo: data.Append('M'); break;
                    case OfficePathCommandKind.LineTo: data.Append('L'); break;
                    case OfficePathCommandKind.QuadraticBezierTo: data.Append('Q'); Point(command.ControlPoint1); break;
                    case OfficePathCommandKind.CubicBezierTo: data.Append('C'); Point(command.ControlPoint1); Point(command.ControlPoint2); break;
                    default: data.Append('Z'); continue;
                }
                Point(command.Point);
            }
            return data.ToString();

            void Point(OfficePoint point) => data.Append(' ').Append(Unit(flipX ? width - point.X : point.X)).Append(' ').Append(Unit(flipY ? height - point.Y : point.Y));
        }

        static string Unit(double points) => ((long)Math.Round(points * OdpPathUnits)).ToString(CultureInfo.InvariantCulture);
    }

    private static IReadOnlyList<OfficePathCommand> ReadPathCommands(OfficeShape shape) => shape.Kind switch {
        OfficeShapeKind.Path => shape.PathCommands,
        OfficeShapeKind.Ellipse => OfficeShapePresets.CreateEllipsePath(shape.Width / 2D, shape.Height / 2D, shape.Width / 2D, shape.Height / 2D, clockwise: true),
        OfficeShapeKind.Line or OfficeShapeKind.Polygon => shape.Points.Select(static (point, index) => index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point))
            .Concat(shape.Kind == OfficeShapeKind.Polygon ? new[] { OfficePathCommand.Close() } : Array.Empty<OfficePathCommand>()).ToArray(),
        _ => OfficeShapePresets.CreateRoundedRectanglePath(shape.Width, shape.Height, shape.Kind == OfficeShapeKind.RoundedRectangle ? shape.CornerRadius : 0D)
    };

    /// <summary>Adds a paragraph to a text box or, before its outline, to a custom shape.</summary>
    private static OdpParagraph AddOdpShapeParagraph(OdpShape shape) {
        if (shape is OdpTextBox box) return box.AddParagraph();
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        shape.Element.Element(OdfNamespaces.Draw + "enhanced-geometry")!.AddBeforeSelf(paragraph);
        shape.Dirty();
        return new OdpParagraph(shape.Presentation, paragraph);
    }

    /// <summary>Writes a gradient, picture or pattern that fills a shape. False leaves the shape to its plain color, and <paramref name="exact"/> tells whether the fill looks the same.</summary>
    private static bool TryCopyPowerPointFill(PowerPointShape source, OdpShape target, out bool exact) {
        exact = true;
        OfficeXmlNode fill = source.FillForExport(out PowerPointPartRef owner, out _, out OfficeXmlNode placeholder);
        if (fill.Is(Drawing, "gradFill")) return TryCopyPowerPointGradient(source, fill, placeholder, target);
        try {
            if (fill.Is(Drawing, "blipFill") && fill.Child(Drawing, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed") is { Length: > 0 } id) {
                if (!owner.TryGetRelationship(id, out PowerPointRelationship relationship) || relationship.TargetPart.IsNone) return false;
                byte[] bytes = relationship.TargetPart.ReadBytes();
                if (!target.Document.ImageChecks.TryResolveFileName(bytes, FileNameForContentType(relationship.TargetPart.ContentType), out string name)) return false;
                // ODP doesn't mirror the picture with its shape.
                if (fill.BooleanAttribute("rotWithShape") != false && (source.HorizontalFlip == true || source.VerticalFlip == true)) {
                    exact = TryMirrorPicture(bytes, source.HorizontalFlip == true, source.VerticalFlip == true, out byte[] mirrored);
                    if (exact) (bytes, name) = (mirrored, "fill.png");
                }
                WriteOdpFillImage(target, bytes, name, fill.Child(Drawing, "tile").Exists ? "repeat" : "stretch");
                if (OfficeDrawingColorTransforms.ParsePercentage(fill.Child(Drawing, "blip").Child(Drawing, "alphaModFix").Attribute("amt")) is { } amount and < 100000) target.FillOpacity = amount / 100000D;
                return true;
            }
            if (fill.Is(Drawing, "pattFill")) {
                WriteOdpFillImage(target, PowerPointSlideImageRenderer.CreatePatternTile(source, fill, placeholder, 8), "pattern.png", "repeat");
                return true;
            }
        } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or ArgumentException or InvalidDataException) { }
        return false;
    }

    private static bool TryMirrorPicture(byte[] bytes, bool sideways, bool upsideDown, out byte[] mirrored) {
        mirrored = bytes;
        try {
            OfficeRasterImage picture = OfficeRasterImage.Load(bytes), result = new(picture.Width, picture.Height);
            for (int y = 0; y < picture.Height; y++) {
                for (int x = 0; x < picture.Width; x++) result.SetPixel(sideways ? picture.Width - 1 - x : x, upsideDown ? picture.Height - 1 - y : y, picture.GetPixel(x, y));
            }
            mirrored = result.ToBytes(OfficeImageExportFormat.Png);
            return true;
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or ArgumentException or OfficeRasterDecodeException or OfficeLimitExceededException) { return false; }
    }

    private static void WriteOdpFillImage(OdpShape target, byte[] bytes, string fileName, string repeat) {
        string image = target.Document.Styles.CreateFillImage(OdfImageStore.Add(target.Document, bytes, fileName));
        OdfStyle style = target.EnsureGraphicStyle();
        XName properties = OdfNamespaces.Style + "graphic-properties";
        style.SetProperty(properties, OdfNamespaces.Draw + "fill", "bitmap");
        style.SetProperty(properties, OdfNamespaces.Draw + "fill-image-name", image);
        style.SetProperty(properties, OdfNamespaces.Style + "repeat", repeat);
    }

    /// <summary>Writes a gradient. ODP has two colors, or three that mirror each other, so the first and last stand for any others.</summary>
    private static bool TryCopyPowerPointGradient(PowerPointShape source, OfficeXmlNode fill, OfficeXmlNode placeholder, OdpShape target) {
        PowerPointThemeScope scope = PowerPointThemeScope.For(source.OwnerSlide?.PartRef ?? source.OwnerPartRef);
        if (!PowerPointSlideImageRenderer.TryResolveGradientStops(fill, scope.ColorScheme, placeholder, scope.ColorMap, out IReadOnlyList<OfficeGradientStop>? stops) || stops is not { Count: > 1 }) return false;
        bool even = stops.All(stop => stop.Color.A == stops[0].Color.A);
        OfficeGradientStop[] opaque = stops.Select(static stop => new OfficeGradientStop(stop.Offset, OfficeColor.FromRgb(stop.Color.R, stop.Color.G, stop.Color.B))).ToArray();
        if (fill.Child(Drawing, "path").Exists) {
            OfficeGradientPathShape shape = fill.Child(Drawing, "path").Attribute("path") == "circle" ? OfficeGradientPathShape.Circle : OfficeGradientPathShape.Rectangle;
            target.Fill = OfficeShapeFill.PathGradient(shape, Ends(opaque));
        } else {
            double angle = (fill.Child(Drawing, "lin").Int32Attribute("ang") ?? 0) / 60000D;
            // ODP turns the gradient with the shape but doesn't mirror it.
            if (fill.BooleanAttribute("rotWithShape") == false) angle -= source.Rotation ?? 0D;
            else {
                if (source.HorizontalFlip == true) angle = 180D - angle;
                if (source.VerticalFlip == true) angle = -angle;
            }
            angle = (angle % 360D + 360D) % 360D;
            // The resolved stops include those between the three that the shape has.
            int middle = Array.FindIndex(opaque, static stop => Math.Abs(stop.Offset - 0.5D) < 0.001D);
            bool mirrored = fill.Child(Drawing, "gsLst").Children(Drawing, "gs").Count == 3 && middle > 0 && opaque[0].Color == opaque[opaque.Length - 1].Color;
            target.Fill = OfficeShapeFill.LinearGradient(angle, mirrored
                ? new[] { opaque[0], new OfficeGradientStop(0.5D, opaque[middle].Color), opaque[opaque.Length - 1] } : Ends(opaque));
        }
        if (even && stops[0].Color.A < 255) target.FillOpacity = stops[0].Color.A / 255D;
        return true;

        static OfficeGradientStop[] Ends(OfficeGradientStop[] all) =>
            new[] { new OfficeGradientStop(0D, all[0].Color), new OfficeGradientStop(1D, all[all.Length - 1].Color) };
    }

    /// <summary>Writes dashes, line ends, corners and arrowheads.</summary>
    private static void CopyPowerPointStroke(PowerPointShape source, OdpShape target) {
        OfficeXmlNode[] outlines = source.OutlinesForExport().ToArray();
        double width = outlines.Select(static outline => outline.Int64Attribute("w")).FirstOrDefault(static value => value.HasValue) is { } emus ? emus / 12700D : 0.75D;
        target.StrokeWidth = OfficeLength.Points(width);
        target.StrokeDashStyle = PowerPointStrokeDash.Parse(First("prstDash").Attribute("val"));
        target.StrokeLineCap = outlines.Select(static outline => outline.Attribute("cap")).FirstOrDefault(static cap => cap != null) switch {
            "rnd" => OfficeStrokeLineCap.Round, "sq" => OfficeStrokeLineCap.Square, _ => null
        };
        target.StrokeLineJoin = outlines.SelectMany(static outline => outline.Children().ToList()).Select(static part => part.LocalName).FirstOrDefault(static name => name is "round" or "bevel" or "miter") switch {
            "round" => OfficeStrokeLineJoin.Round, "bevel" => OfficeStrokeLineJoin.Bevel, "miter" => OfficeStrokeLineJoin.Miter, _ => null
        };
        // Other shapes are closed and show no arrowheads.
        if (target.Element.Name.LocalName is not ("line" or "connector" or "path" or "custom-shape")) return;
        target.StrokeStartMarker = Marker("headEnd");
        target.StrokeEndMarker = Marker("tailEnd");

        OfficeXmlNode First(string name) => outlines.Select(outline => outline.Child(Drawing, name)).FirstOrDefault(static node => node.Exists);

        OfficeLineMarker? Marker(string name) {
            OfficeXmlNode end = First(name);
            return end.Attribute("type") is { } type && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(type, out OfficeLineMarkerKind kind) && kind != OfficeLineMarkerKind.None &&
                OfficeLineMarker.CreateOfficeLineEnd(kind, Size(end.Attribute("w")), Size(end.Attribute("len")), width) is { } head
                ? new OfficeLineMarker(kind, head.Width, head.Length) : null;
        }

        static int Size(string? size) => size switch { "sm" => 0, "lg" => 2, _ => 1 };
    }

    private static bool IsMappedPowerPointGradient(OfficeXmlNode fill) {
        if (!fill.Is(Drawing, "gradFill") || fill.Attributes().Any(static attribute => attribute.LocalName is not ("rotWithShape" or "flip") || attribute.LocalName == "flip" && attribute.Value != "none")) return false;
        List<OfficeXmlNode> stops = fill.Child(Drawing, "gsLst").Children(Drawing, "gs").ToList();
        if (stops.Any(static stop => !IsDirectColor(stop.FirstChild)) || stops.Select(static stop => stop.FirstChild.Child(Drawing, "alpha").Attribute("val")).Distinct().Count() > 1) return false;
        int[] places = stops.Select(static stop => OfficeDrawingColorTransforms.ParsePercentage(stop.Attribute("pos")) ?? -1).ToArray();
        bool two = places.Length == 2 && places[0] == 0 && places[1] == 100000;
        bool mirrored = places.Length == 3 && places[0] == 0 && places[1] == 50000 && places[2] == 100000 && stops[0].FirstChild.Attribute("val") == stops[2].FirstChild.Attribute("val");
        OfficeXmlNode path = fill.Child(Drawing, "path"), centre = path.Child(Drawing, "fillToRect");
        if (fill.Child(Drawing, "tileRect").HasAttributes) return false;
        // ODP turns every gradient with its shape. A line can turn back, unless a group turns it too, but not a frame around a middle.
        if (fill.BooleanAttribute("rotWithShape") == false && (path.Exists && IsTurned(fill.Parent) || IsInTurnedGroup(fill))) return false;
        return path.IsNone ? (two || mirrored) && fill.Child(Drawing, "lin").BooleanAttribute("scaled") != true
            : two && path.Attribute("path") is "circle" or "rect" && new[] { "l", "t", "r", "b" }.All(side => OfficeDrawingColorTransforms.ParsePercentage(centre.Attribute(side)) == 50000);
    }

    private static bool IsInTurnedGroup(OfficeXmlNode node) {
        for (OfficeXmlNode parent = node.Parent; parent.Exists; parent = parent.Parent)
            if (parent.Is(Presentation, "grpSp") && IsTurned(parent.Child(Presentation, "grpSpPr"))) return true;
        return false;
    }

    private static bool IsTurned(OfficeXmlNode properties) =>
        properties.Child(Drawing, "xfrm") is var frame && ((frame.Int32Attribute("rot") ?? 0) % 10800000 != 0 || frame.BooleanAttribute("flipH") == true || frame.BooleanAttribute("flipV") == true);

    private static bool IsMappedPowerPointPictureFill(OfficeXmlNode fill) => fill.Is(Drawing, "blipFill") && fill.Child(Drawing, "blip").FirstChild.IsNone &&
        !fill.Child(Drawing, "srcRect").HasAttributes && fill.Child(Drawing, "stretch").Exists && !fill.Child(Drawing, "stretch").Child(Drawing, "fillRect").HasAttributes &&
        // ODP turns the picture with its shape.
        (fill.BooleanAttribute("rotWithShape") != false || (fill.Parent.Child(Drawing, "xfrm").Int32Attribute("rot") ?? 0) == 0 && !IsInTurnedGroup(fill));

    private static bool IsDirectColor(OfficeXmlNode color) =>
        color.Is(Drawing, "srgbClr") && color.Children().ToList().All(static transform => transform.Is(Drawing, "alpha"));
}
