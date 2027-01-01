using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private const int MaximumOrientedContours = 256;

    private static bool CanTurnOdpShape(PowerPointShape shape) => shape is PowerPointTextBox or PowerPointImage or PowerPointAutoShape or PowerPointConnector or PowerPointMedia;

    /// <summary>Turns a shape around its centre. ODF turns it around the corner of the page first and then moves it into place.</summary>
    private static void TurnOdpShape(OdpShape target, double degrees) {
        if (degrees == 0D) return;
        OfficeRect bounds = target.Bounds;
        double angle = degrees * Math.PI / 180D, middle = bounds.Width.ToPoints() / 2D, centre = bounds.Height.ToPoints() / 2D;
        double left = bounds.Left.ToPoints() + middle - (middle * Math.Cos(angle) - centre * Math.Sin(angle));
        double top = bounds.Top.ToPoints() + centre - (middle * Math.Sin(angle) + centre * Math.Cos(angle));
        target.Element.SetAttributeValue(OdfNamespaces.Svg + "x", null);
        target.Element.SetAttributeValue(OdfNamespaces.Svg + "y", null);
        target.NativeTransform = string.Format(CultureInfo.InvariantCulture, "rotate({0:0.########}) translate({1:0.####}pt {2:0.####}pt)", -angle, left, top);
    }

    /// <summary>Writes the outline of a native shape. The last PowerPoint shape it needs holds the text.</summary>
    private static PowerPointShape? AddOdpDrawnShape(PowerPointSlide slide, OdpShape source, OdfDrawnShape drawn, bool holdsText, PowerPointOdpSettings options, ref int unsupportedMeasurements) {
        if (!TryPlaceOdpShape(drawn, out OfficeRect box, out double rotation, out bool flip, out _)) {
            unsupportedMeasurements++;
            return null;
        }
        PowerPointShape? last = null;
        List<List<OfficeShape>> groups = GroupOdpParts(drawn.Parts);
        for (int index = 0; index < groups.Count; index++) {
            List<OfficeShape> group = groups[index];
            bool text = holdsText && index == groups.Count - 1;
            OfficeShape first = group[0];
            OfficePresetShapeType preset = first.Kind switch {
                OfficeShapeKind.Ellipse => OfficePresetShapeType.Ellipse,
                OfficeShapeKind.RoundedRectangle => OfficePresetShapeType.RoundRectangle,
                _ => OfficePresetShapeType.Rectangle
            };
            PowerPointShape target;
            if (!text && group.Count == 1 && IsOdpStraightLine(drawn, first, out OfficePoint start, out OfficePoint end)) {
                // The line runs between corners of its frame, which already has the size its transforms give it.
                OfficeLength right = drawn.Width > 0D ? box.Right : box.Left, bottom = drawn.Height > 0D ? box.Bottom : box.Top;
                target = slide.AddLine(start.X <= end.X ? box.Left : right, start.Y <= end.Y ? box.Top : bottom,
                    start.X <= end.X ? right : box.Left, start.Y <= end.Y ? bottom : box.Top);
            } else {
                target = text ? slide.AddTextShape(preset, string.Empty, box.Left, box.Top, box.Width, box.Height)
                    : slide.AddShape(preset, box.Left, box.Top, box.Width, box.Height);
                if (group.Count > 1 || first.Kind is OfficeShapeKind.Path or OfficeShapeKind.Polygon) {
                    var paths = group.Select(part => (Part: part, Filled: HasOdpFill(part) || drawn.ImageParts.Contains(part)))
                        .Select(static item => (Commands: OrientOdpContours(item.Part, item.Filled), item.Filled, Stroked: item.Part.StrokeColor.HasValue))
                        .Where(static path => path.Commands.Any(static command => command.Kind is not (OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close))).ToList();
                    if (paths.Count > 0 && paths.Sum(static path => path.Commands.Count) <= PowerPointSlide.MaximumCustomGeometryCommands)
                        PowerPointSlide.SetCustomGeometry(target, first.Width, first.Height, paths);
                    else if (!text) { slide.RemoveShape(target); continue; }
                } else if (first.Kind == OfficeShapeKind.RoundedRectangle) SetOdpCornerRadius(target, first);
            }
            if (rotation != 0D) target.Rotation = rotation;
            if (flip) target.VerticalFlip = target.VerticalFlip != true;
            target.Name = source.Name;
            target.Hidden = source.Hidden;
            if (options.IncludeBasicFormatting) ApplyOdpPaint(source, drawn, group, target);
            last = target;
        }
        return last;
    }

    /// <summary>Moves a frame to where its transforms put it and paints it like the source.</summary>
    private static void PlaceOdpShape(OdpShape source, OdfDrawnShape? drawn, PowerPointShape target, ref int unsupportedMeasurements, bool paint = true) {
        if (drawn == null) return;
        if (!TryPlaceOdpShape(drawn, out OfficeRect box, out double rotation, out bool flip, out _)) { unsupportedMeasurements++; return; }
        target.Bounds = box;
        if (rotation != 0D) target.Rotation = rotation;
        if (flip) target.VerticalFlip = true;
        // An empty placeholder shows its frame and prompt only while editing.
        if (paint && (string?)source.Element.Attribute(OdfNamespaces.Presentation + "placeholder") != "true") ApplyOdpPaint(source, drawn, drawn.Parts, target);
    }

    private static bool HasUnmappedOdpTransform(OdpDocument source, OdpShape shape) {
        if (string.IsNullOrWhiteSpace(shape.NativeTransform) && !shape.Element.Ancestors(OdfNamespaces.Draw + "g").Any(static group => group.Attribute(OdfNamespaces.Draw + "transform") != null)) return false;
        return OdgPage.ReadDrawnShape(source, shape.Element) is not { } drawn || !TryPlaceOdpShape(drawn, out _, out _, out _, out bool skewed) || skewed;
    }

    /// <summary>Paints the slide background, its own or that of its master. False when something of it is lost.</summary>
    private static bool ApplyOdpSlideBackground(OdpDocument source, OdpSlide slide, (bool Override, bool Loss, OdfColor? Color, bool SuppressesMasterBackground) own,
        PowerPointSlide target, double width, double height) {
        if (own.Color is { } color) {
            target.BackgroundColor = OfficeColor.Parse(color.ToString());
            return !own.Loss;
        }
        XElement? properties = own.Loss ? Read((string?)slide.Element.Attribute(OdfNamespaces.Draw + "style-name"), "content.xml") : null;
        if ((string?)properties?.Attribute(OdfNamespaces.Draw + "fill") is null or "none") {
            if (own.SuppressesMasterBackground) return false;
            XElement? master = string.IsNullOrWhiteSpace(slide.MasterPageName) || !source.Package.ContainsEntry("styles.xml") ? null : source.Package.GetXml("styles.xml").Descendants(OdfNamespaces.Style + "master-page")
                .FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == slide.MasterPageName);
            properties = master == null ? null : Read((string?)master.Attribute(OdfNamespaces.Draw + "style-name"), "styles.xml");
        }
        double opacity = 1D;
        try {
            if ((string?)properties?.Attribute(OdfNamespaces.Draw + "opacity") is { } declared) opacity = OdfOpacity.Parse(declared);
            switch ((string?)properties?.Attribute(OdfNamespaces.Draw + "fill")) {
                case null or "none": return !own.Loss;
                case "solid":
                    if (!OdfColor.TryParse((string?)properties!.Attribute(OdfNamespaces.Draw + "fill-color"), out OdfColor solid)) return false;
                    target.BackgroundColor = OfficeColor.Parse(solid.ToString());
                    return opacity == 1D;
                case "gradient":
                    OdfGradientPattern gradient = source.Styles.FindGradient((string?)properties!.Attribute(OdfNamespaces.Draw + "fill-gradient-name") ?? string.Empty)?.Pattern
                        ?? throw new InvalidDataException("The background gradient has no definition.");
                    OfficeShapeFill fill = ToOdpGradientFill(gradient, 1D);
                    if (gradient.Style == OdfGradientStyle.Linear && gradient.Border == 0D)
                        target.SetBackgroundGradient(fill.GradientStops[0].Color, fill.GradientStops[fill.GradientStops.Count - 1].Color, fill.GradientAngleDegrees);
                    else {
                        // A slide background only has a plain two-color gradient, so a rectangle behind everything paints the others.
                        PowerPointAutoShape paint = target.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(width), OfficeLength.Points(height));
                        paint.Name = "Background";
                        paint.Fill = fill;
                    }
                    return opacity == 1D;
                case "bitmap":
                    byte[] image = source.Styles.ReadFillImage((string?)properties!.Attribute(OdfNamespaces.Draw + "fill-image-name") ?? string.Empty);
                    if (!OfficeImageReader.TryIdentifyByContent(image, null, out OfficeImageInfo info)) return false;
                    string? repeat = (string?)properties.Attribute(OdfNamespaces.Style + "repeat");
                    double tileWidth = TileSize("fill-image-width", width, info.Width * 72D / info.DpiX), tileHeight = TileSize("fill-image-height", height, info.Height * 72D / info.DpiY);
                    string alignment = (string?)properties.Attribute(OdfNamespaces.Draw + "fill-image-ref-point") switch {
                        "top-left" => "tl", "top" => "t", "top-right" => "tr", "left" => "l", "right" => "r", "bottom-left" => "bl", "bottom" => "b", "bottom-right" => "br", _ => "ctr"
                    };
                    using (var stream = new MemoryStream(image, writable: false)) {
                        if (repeat == "no-repeat") {
                            (double left, double top) = PowerPointBackgroundTiles.Anchor(alignment, width - tileWidth, height - tileHeight);
                            target.AddImage(stream, OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(tileWidth), OfficeLength.Points(tileHeight)).Name = "Background";
                            return opacity == 1D;
                        }
                        target.SetBackgroundImage(stream);
                    }
                    if (repeat != "stretch")
                        target.TileBackgroundImage(info, tileWidth, tileHeight, alignment, tileWidth * Share("fill-image-ref-point-x"), tileHeight * Share("fill-image-ref-point-y"));
                    return opacity == 1D;

                    double TileSize(string name, double slide, double natural) {
                        string? value = (string?)properties.Attribute(OdfNamespaces.Draw + name);
                        double size = value == null ? 0D : value.TrimEnd().EndsWith("%", StringComparison.Ordinal) ? slide * Share(name) : OdfLength.Parse(value).ToPoints();
                        return size > 0D ? size : natural;
                    }

                    double Share(string name) => (string?)properties.Attribute(OdfNamespaces.Draw + name) is { } value && value.TrimEnd().EndsWith("%", StringComparison.Ordinal) &&
                        double.TryParse(value.TrimEnd().TrimEnd('%'), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double percent) ? percent / 100D : 0D;
                default: return false;
            }
        } catch (Exception exception) when (exception is InvalidDataException or ArgumentException or FormatException or NotSupportedException or OfficeLimitExceededException) { return false; }

        XElement? Read(string? styleName, string part) => EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage, styleName, OdfNamespaces.Style + "drawing-page-properties", part, includeDefault: false);
    }

    /// <summary>Splits a shape into the PowerPoint shapes it needs: one for each fill color.</summary>
    private static List<List<OfficeShape>> GroupOdpParts(IReadOnlyList<OfficeShape> parts) {
        var groups = new List<List<OfficeShape>>();
        OfficeColor? fill = null;
        foreach (OfficeShape part in parts) {
            bool fits = groups.Count > 0 && (!HasOdpFill(part) || part.FillColor == fill || fill == null && !groups[groups.Count - 1].Any(HasOdpFill));
            if (!fits) groups.Add(new List<OfficeShape>());
            groups[groups.Count - 1].Add(part);
            if (!fits || HasOdpFill(part)) fill = part.FillColor;
        }
        return groups;
    }

    private static bool HasOdpFill(OdpShape shape) => shape.ReadGraphicProperty(OdfNamespaces.Draw + "fill") is "solid" or "gradient" or "bitmap";

    private static bool HasOdpFill(OfficeShape shape) => shape.FillColor.HasValue || shape.FillGradient != null || shape.FillRadialGradient != null;

    /// <summary>Finds the frame, turn and flip that PowerPoint needs for a native frame and its transform.</summary>
    private static bool TryPlaceOdpShape(OdfDrawnShape drawn, out OfficeRect box, out double rotation, out bool flip, out bool skewed) {
        OfficeTransform transform = drawn.Transform;
        double scaleX = Math.Sqrt(transform.M11 * transform.M11 + transform.M12 * transform.M12);
        double determinant = transform.M11 * transform.M22 - transform.M12 * transform.M21;
        double scaleY = scaleX > 0D ? Math.Abs(determinant) / scaleX : 0D;
        rotation = Math.Round(Math.Atan2(transform.M12, transform.M11) * 180D / Math.PI, 4);
        if (rotation < 0D) rotation += 360D;
        flip = determinant < 0D;
        skewed = Math.Abs(transform.M11 * transform.M21 + transform.M12 * transform.M22) > 0.001D * Math.Max(1D, scaleX * scaleY);
        double width = Math.Max(0.01D, drawn.Width * scaleX), height = Math.Max(0.01D, drawn.Height * scaleY);
        OfficePoint center = transform.TransformPoint(new OfficePoint(drawn.Left + drawn.Width / 2D, drawn.Top + drawn.Height / 2D));
        double left = center.X - width / 2D, top = center.Y - height / 2D;
        // DrawingML coordinates are 32-bit EMUs in every reader.
        const double limit = 160000D;
        if (!(Math.Abs(left) < limit && Math.Abs(top) < limit && width < limit && height < limit)) {
            box = default;
            return false;
        }
        box = new OfficeRect(OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(width), OfficeLength.Points(height));
        return true;
    }

    private static bool IsOdpStraightLine(OdfDrawnShape drawn, OfficeShape shape, out OfficePoint start, out OfficePoint end) {
        start = end = default;
        if (shape.Kind != OfficeShapeKind.Path || shape.PathCommands.Count != 2 || shape.PathCommands[0].Kind != OfficePathCommandKind.MoveTo ||
            shape.PathCommands[1].Kind != OfficePathCommandKind.LineTo) return false;
        start = shape.PathCommands[0].Point;
        end = shape.PathCommands[1].Point;
        // A custom shape can draw a line that covers only a part of its frame.
        return Spans(start.X, end.X, drawn.Width) && Spans(start.Y, end.Y, drawn.Height);

        static bool Spans(double from, double to, double size) => Math.Abs(Math.Min(from, to)) < 0.01D && Math.Abs(Math.Max(from, to) - size) < 0.01D;
    }

    private static void SetOdpCornerRadius(PowerPointShape target, OfficeShape shape) {
        var geometry = target.ShapePropertiesElement(create: true).Child(Drawing, "prstGeom");
        if (geometry.IsNone) return;
        geometry.RemoveChildren(Drawing, "avLst");
        var guide = geometry.Append(geometry.CreateElement(Drawing, "avLst"));
        guide = guide.Append(guide.CreateElement(Drawing, "gd"));
        guide.SetAttribute("name", "adj");
        double share = shape.CornerRadius / Math.Max(0.01D, Math.Min(shape.Width, shape.Height));
        guide.SetAttribute("fmla", "val " + ((int)Math.Round(Math.Min(0.5D, share) * 100000D)).ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    /// <summary>Whether outlines cross, so that ODF leaves an overlap empty that PowerPoint fills. Shapes too large to check count as crossing, and so do those with too many outlines to turn their holes.</summary>
    private static bool HasCrossingOdpOutlines(OdfDrawnShape drawn) {
        int budget = 4_000_000;
        foreach (OfficeShape part in drawn.Parts) {
            if (part.Kind != OfficeShapeKind.Path || part.FillRule != OfficeFillRule.EvenOdd || !HasOdpFill(part) && !drawn.ImageParts.Contains(part)) continue;
            if (PowerPointSlide.ContourCount(part.PathCommands) > MaximumOrientedContours) return true;
            var segments = new List<(OfficePoint From, OfficePoint To)>();
            foreach (var contour in OfficePathContour.Split(part.PathCommands)) {
                List<OfficePoint> outline = PowerPointSlide.FlattenContour(contour.Commands);
                for (int point = 0; point < outline.Count; point++) {
                    OfficePoint a = outline[point], b = outline[(point + 1) % outline.Count];
                    segments.Add(a.X <= b.X ? (a, b) : (b, a));
                }
            }
            segments.Sort(static (a, b) => a.From.X.CompareTo(b.From.X));
            for (int first = 0; first < segments.Count; first++)
                for (int second = first + 1; second < segments.Count && segments[second].From.X < segments[first].To.X; second++) {
                    if (--budget < 0) return true;
                    if (Apart(segments[first], segments[second]) && Apart(segments[second], segments[first])) return true;
                }
        }
        return false;

        // A thousandth of a square point keeps outlines that only touch from counting.
        static bool Apart((OfficePoint From, OfficePoint To) line, (OfficePoint From, OfficePoint To) other) {
            double from = Side(line, other.From), to = Side(line, other.To);
            return from > 0.001D && to < -0.001D || from < -0.001D && to > 0.001D;
        }

        static double Side((OfficePoint From, OfficePoint To) line, OfficePoint point) =>
            (line.To.X - line.From.X) * (point.Y - line.From.Y) - (line.To.Y - line.From.Y) * (point.X - line.From.X);
    }

    /// <summary>Turns the holes of a shape against its outside, because PowerPoint and ODF fill crossing outlines differently.</summary>
    private static IReadOnlyList<OfficePathCommand> OrientOdpContours(OfficeShape shape, bool filled) {
        IReadOnlyList<OfficePathCommand> commands = shape.PathCommands;
        if (!filled || shape.FillRule != OfficeFillRule.EvenOdd || PowerPointSlide.ContourCount(commands) is < 2 or > MaximumOrientedContours) return commands;
        IReadOnlyList<OfficePathCommand>[] contours = OfficePathContour.Split(commands).Select(static contour => contour.Commands).ToArray();
        List<OfficePoint>[] outlines = contours.Select(PowerPointSlide.FlattenContour).ToArray();
        var result = new List<OfficePathCommand>(commands.Count);
        for (int index = 0; index < contours.Length; index++) {
            List<OfficePoint> outline = outlines[index];
            if (outline.Count == 0) continue;
            int around = 0;
            for (int other = 0; other < outlines.Length; other++) if (other != index && Contains(outlines[other], outline[0])) around++;
            double area = 0D;
            for (int point = 0; point < outline.Count; point++) {
                OfficePoint next = outline[(point + 1) % outline.Count];
                area += outline[point].X * next.Y - next.X * outline[point].Y;
            }
            result.AddRange(area > 0D == (around % 2 == 0) ? contours[index] : Reverse(contours[index]));
        }
        return result;

        static bool Contains(List<OfficePoint> outline, OfficePoint point) {
            bool inside = false;
            for (int current = 0, previous = outline.Count - 1; current < outline.Count; previous = current++) {
                OfficePoint a = outline[current], b = outline[previous];
                if (a.Y > point.Y != b.Y > point.Y && point.X < (b.X - a.X) * (point.Y - a.Y) / (b.Y - a.Y) + a.X) inside = !inside;
            }
            return inside;
        }

        static IEnumerable<OfficePathCommand> Reverse(IReadOnlyList<OfficePathCommand> contour) {
            List<OfficePathCommand> drawn = contour.Where(static command => command.Kind != OfficePathCommandKind.Close).ToList();
            yield return OfficePathCommand.MoveTo(drawn[drawn.Count - 1].Point);
            for (int index = drawn.Count - 1; index > 0; index--) {
                OfficePoint end = drawn[index - 1].Point;
                yield return drawn[index].Kind switch {
                    OfficePathCommandKind.CubicBezierTo => OfficePathCommand.CubicBezierTo(drawn[index].ControlPoint2, drawn[index].ControlPoint1, end),
                    OfficePathCommandKind.QuadraticBezierTo => OfficePathCommand.QuadraticBezierTo(drawn[index].ControlPoint1, end),
                    _ => OfficePathCommand.LineTo(end)
                };
            }
            if (contour.Count != drawn.Count) yield return OfficePathCommand.Close();
        }
    }

    private static void ApplyOdpStroke(OfficeShape stroked, OfficeColor stroke, PowerPointShape target) {
        target.StrokeColor = stroke;
        target.StrokeWidth = OfficeLength.Points(Math.Min(1584D, stroked.StrokeWidth));
        target.SetStrokePattern(stroked, stroked.StrokeWidth > 0D ? stroked.StrokeDashArray.Select(length => length / stroked.StrokeWidth).ToArray() : null);
        if (stroked.StrokeOpacity is < 1D and var strokeOpacity) target.StrokeOpacity = strokeOpacity;
    }

    private static void ApplyOdpPaint(OdpShape source, OdfDrawnShape drawn, IReadOnlyList<OfficeShape> parts, PowerPointShape target) {
        OfficeShape? filled = parts.FirstOrDefault(HasOdpFill), stroked = parts.FirstOrDefault(static part => part.StrokeColor.HasValue);
        double opacity = (filled ?? parts[0]).FillOpacity ?? 1D;
        if (drawn.FillImage is { } image) target.Fill = OfficeShapeFill.Picture(image, tile: drawn.TilesFillImage, opacity: opacity < 1D ? opacity : null);
        else if (filled is { FillColor: { } color }) {
            target.FillColor = color;
            if (opacity < 1D) target.FillOpacity = opacity;
        } else if (filled != null && drawn.Gradient is { } gradient) target.Fill = ToOdpGradientFill(gradient, opacity);
        if (stroked is not { StrokeColor: { } stroke }) return;
        ApplyOdpStroke(stroked, stroke, target);
        if (filled != null || stroked.Kind != OfficeShapeKind.Path || OfficePathContour.Split(stroked.PathCommands).All(static contour => contour.IsClosed)) return;
        if (ReadOdpArrow(source, source.StrokeStartMarkerName, source.StrokeStartMarkerWidth, stroked.StrokeWidth) is { } start) {
            target.StartArrow = start.Kind; target.StartArrowWidth = start.Size; target.StartArrowLength = start.Length;
        }
        if (ReadOdpArrow(source, source.StrokeEndMarkerName, source.StrokeEndMarkerWidth, stroked.StrokeWidth) is { } end) {
            target.EndArrow = end.Kind; target.EndArrowWidth = end.Size; target.EndArrowLength = end.Length;
        }
    }

    /// <summary>Picks the PowerPoint arrowhead closest to a native one, which can have any outline.</summary>
    private static (OfficeLineMarkerKind Kind, OfficeLineMarkerSize Size, OfficeLineMarkerSize Length)? ReadOdpArrow(OdpShape source, string? name, OfficeLength? width, double strokeWidth) {
        if (name == null || width is not { } markerWidth || markerWidth.ToPoints() <= 0D) return null;
        double length = markerWidth.ToPoints();
        OfficeLineMarkerKind kind = OfficeLineMarkerKind.Triangle;
        try {
            if (source.Document.Styles.FindMarker(name) is not { } marker) return null;
            OdfMarkerGeometry geometry = marker.Geometry;
            var bounds = geometry.Bounds;
            length *= (bounds.Bottom - bounds.Top) / (bounds.Right - bounds.Left);
            int corners = geometry.Commands.Count(static command => command.Kind == OfficePathCommandKind.LineTo);
            bool curved = geometry.Commands.Any(static command => command.Kind is OfficePathCommandKind.CubicBezierTo or OfficePathCommandKind.QuadraticBezierTo);
            if (Named("circle") || curved && corners == 0) kind = OfficeLineMarkerKind.Oval;
            else if (Named("diamond") || Named("square")) kind = OfficeLineMarkerKind.Diamond;
            else if (Named("concave") || Named("stealth")) kind = OfficeLineMarkerKind.Stealth;
            else if (Named("open") || Named("line")) kind = OfficeLineMarkerKind.Arrow;
        } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException or InvalidDataException) { return null; }
        return (kind, Size(markerWidth.ToPoints()), Size(length, along: true));

        bool Named(string part) => name.IndexOf(part, StringComparison.OrdinalIgnoreCase) >= 0;
        OfficeLineMarkerSize Size(double points, bool along = false) => new[] { OfficeLineMarkerSize.Small, OfficeLineMarkerSize.Medium, OfficeLineMarkerSize.Large }
            .OrderBy(size => OfficeLineMarker.CreateOfficeLineEnd(kind, (int)size, (int)size, Math.Max(0.01D, strokeWidth)) is { } end ? Math.Abs((along ? end.Length : end.Width) - points) : 0D).First();
    }

    private static OfficeShapeFill ToOdpGradientFill(OdfGradientPattern gradient, double opacity) {
        OfficeColor start = Color(gradient.StartColor, gradient.StartIntensity), end = Color(gradient.EndColor, gradient.EndIntensity);
        double border = gradient.Border;
        switch (gradient.Style) {
            case OdfGradientStyle.Linear:
                // ODF counts from top to bottom, PowerPoint from left to right.
                return OfficeShapeFill.LinearGradient(90D - gradient.AngleDegrees, Stops((0D, start), (border, start), (1D, end)));
            case OdfGradientStyle.Axial:
                return OfficeShapeFill.LinearGradient(90D - gradient.AngleDegrees, Stops((0D, end), (border / 2D, end), (0.5D, start), (1D - border / 2D, end), (1D, end)));
            default:
                return OfficeShapeFill.PathGradient(gradient.Style is OdfGradientStyle.Square or OdfGradientStyle.Rectangular ? OfficeGradientPathShape.Rectangle : OfficeGradientPathShape.Circle,
                    Stops((0D, end), (1D - border, start), (1D, start)));
        }

        // Without a border, the stops beside it are those at the ends.
        static OfficeGradientStop[] Stops(params (double Place, OfficeColor Color)[] stops) => stops.Where((stop, index) => index == 0 || stop != stops[index - 1]).Select(static stop => new OfficeGradientStop(stop.Place, stop.Color)).ToArray();

        OfficeColor Color(OfficeColor color, double intensity) => OfficeColor.FromRgba((byte)Math.Round(color.R * intensity), (byte)Math.Round(color.G * intensity),
            (byte)Math.Round(color.B * intensity), (byte)Math.Round(255D * opacity));
    }

    /// <summary>Copies how text sits in its frame: beside the edges of the text area, wrapped, shrunk or growing with the text.</summary>
    private static void CopyOdpTextFrame(OdpShape source, OdfDrawnShape? drawn, PowerPointTextBox target) {
        if (drawn?.TextArea is { } area) {
            target.TextMarginLeft = Inset(target.TextMarginLeft, area.Left);
            target.TextMarginTop = Inset(target.TextMarginTop, area.Top);
            target.TextMarginRight = Inset(target.TextMarginRight, drawn.Width - area.Left - area.Width);
            target.TextMarginBottom = Inset(target.TextMarginBottom, drawn.Height - area.Top - area.Height);
        }
        // A text box that grows to the width of its text has nothing to wrap, unless it stops growing at some width.
        if (source.Element.Name == OdfNamespaces.Draw + "custom-shape" && source.ReadGraphicProperty(OdfNamespaces.Fo + "wrap-option") == "no-wrap" ||
            source is OdpTextBox && source.Element.Element(OdfNamespaces.Draw + "text-box")?.Attribute(OdfNamespaces.Fo + "max-width") == null && source.ReadGraphicProperty(OdfNamespaces.Draw + "auto-grow-width") is "true" or "1") target.DisableTextWrapping();
        if (source.ReadGraphicProperty(OdfNamespaces.Draw + "fit-to-size") == "shrink-to-fit" || source.ReadGraphicProperty(OdfNamespaces.Style + "shrink-to-fit") is "true" or "1")
            target.TextAutoFit = PowerPointTextAutoFit.Normal;
        else if (source is OdpTextBox && source.ReadGraphicProperty(OdfNamespaces.Draw + "auto-grow-height") is null or "true" or "1")
            target.TextAutoFit = PowerPointTextAutoFit.Shape;

        static OfficeLength Inset(OfficeLength? margin, double edge) => OfficeLength.Points(Math.Min(1584D, Math.Max(0D, (margin?.ToPoints() ?? 0D) + edge)));
    }

    /// <summary>Copies indents, spacing and the list label of a paragraph, and returns how many tab stops PowerPoint cannot hold.</summary>
    private static int ApplyOdpPlacement(OdpParagraph source, OdfParagraphPlacement placement, PowerPointParagraph target, bool placeholder, Dictionary<int, (long Number, int Start, PowerPointNumberingScheme Scheme)> numbering, OdpDocument document, Dictionary<string, string> bulletPictures) {
        double left = Math.Min(4000D, placement.Left), first = Math.Max(-left, Math.Min(4000D, placement.FirstLine));
        if (placeholder || left > 0D || first != 0D) {
            target.IndentStart = OfficeLength.Points(left);
            target.FirstLineIndent = OfficeLength.Points(first);
        }
        if (placeholder || placement.Right > 0D) target.SetLayoutAttribute("marR", OfficeLength.Points(Math.Min(4000D, placement.Right)).ToEmus().ToString(CultureInfo.InvariantCulture));
        int lost = ApplyOdpTabStops(source, placement.TabOrigin, target);
        if (placeholder || placement.Before > 0D) target.SpacingBefore = OfficeLength.Points(Math.Min(1584D, placement.Before));
        if (placeholder || placement.After > 0D) target.SpacingAfter = OfficeLength.Points(Math.Min(1584D, placement.After));
        XElement? level = placement.ListLevel;
        if (level == null || string.IsNullOrEmpty(placement.Label)) {
            // A paragraph without a label ends a PowerPoint list, so the next item needs its own start value.
            numbering.Clear();
            if (placeholder) target.ClearBullet();
            return lost;
        }
        int depth = int.TryParse((string?)level.Attribute(OdfNamespaces.Text + "level"), out int declared) ? Math.Min(9, Math.Max(1, declared)) : 1;
        if (depth > 1) target.Level = depth - 1;
        if (level.Name == OdfNamespaces.Text + "list-level-style-image") {
            double textSize = source.InlineNodes.Select(static node => node.Run?.FontSize ?? node.Hyperlink?.FontSize).FirstOrDefault(static size => size != null)?.ToPoints()
                ?? (source.FontSizeValue is { } own && own.TryToPoints(out double ownPoints) ? ownPoints : PowerPointTextDefaults.DefaultFontSizePoints);
            if (TryApplyOdpPictureBullet(document, level, textSize, target, bulletPictures)) {
                numbering.Remove(depth);
                return lost;
            }
        }
        // The round bullet of the symbol font that comes with LibreOffice looks at 45 % like the ordinary one at full size.
        bool largeDot = (string?)level.Attribute(OdfNamespaces.Text + "bullet-char") == "\u25CF" && placement.LabelRun?.FontFamily is "StarSymbol" or "OpenSymbol";
        // Its square bullet has a code that other fonts use for something else.
        bool square = (string?)level.Attribute(OdfNamespaces.Text + "bullet-char") == "\uE00A" && placement.LabelRun?.FontFamily is null or "StarSymbol" or "OpenSymbol";
        foreach (int deeper in numbering.Keys.Where(key => key > depth).ToArray()) numbering.Remove(deeper);
        if (level.Name == OdfNamespaces.Text + "list-level-style-number") {
            PowerPointNumberingScheme scheme = ReadOdpNumberingScheme(level);
            int start = numbering.TryGetValue(depth, out var last) && last.Scheme == scheme && last.Number + 1 == placement.Number ? last.Start
                : (int)Math.Min(32767L, Math.Max(1L, placement.Number));
            target.SetNumbered(scheme, start);
            numbering[depth] = (placement.Number, start, scheme);
        } else {
            target.SetBullet(largeDot ? '•' : square ? '\u25A0' : ((string?)level.Attribute(OdfNamespaces.Text + "bullet-char") ?? "•")[0]);
            numbering.Remove(depth);
        }
        if (placement.LabelRun is not { } label) return lost;
        XElement? properties = level.Element(OdfNamespaces.Style + "text-properties");
        string? labelSize = (string?)level.Attribute(OdfNamespaces.Text + "bullet-relative-size") ?? (string?)properties?.Attribute(OdfNamespaces.Fo + "font-size");
        double points = 0D;
        bool relative = labelSize != null && labelSize.EndsWith("%", StringComparison.Ordinal) &&
            double.TryParse(labelSize.Substring(0, labelSize.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out points) && points is > 0D and < 10000D;
        if (relative || source.FontSizeValue is { } size && size.TryToPoints(out points) && points > 0D) {
            int percent = (int)Math.Round(relative ? points : label.FontSize.ToPoints() / points * 100D);
            if (largeDot) percent = percent * 100 / 45;
            if (percent != 100) target.BulletSizePercent = Math.Min(400, Math.Max(25, percent));
        }
        if (properties?.Attribute(OdfNamespaces.Fo + "font-family") != null || properties?.Attribute(OdfNamespaces.Style + "font-name") != null) target.BulletFontFamily = largeDot || square ? "Arial" : label.FontFamily;
        if (properties?.Attribute(OdfNamespaces.Fo + "color") != null) target.SetBulletColor(label.Color);
        return lost;
    }

    private static PowerPointNumberingScheme ReadOdpNumberingScheme(XElement level) {
        bool closed = (string?)level.Attribute(OdfNamespaces.Style + "num-suffix") is { } suffix && suffix.Trim() == ")";
        bool both = closed && ((string?)level.Attribute(OdfNamespaces.Style + "num-prefix"))?.Trim() == "(";
        return (string?)level.Attribute(OdfNamespaces.Style + "num-format") switch {
            "a" => both ? PowerPointNumberingScheme.AlphaLowerCharacterParenBoth : closed ? PowerPointNumberingScheme.AlphaLowerCharacterParenR : PowerPointNumberingScheme.AlphaLowerCharacterPeriod,
            "A" => both ? PowerPointNumberingScheme.AlphaUpperCharacterParenBoth : closed ? PowerPointNumberingScheme.AlphaUpperCharacterParenR : PowerPointNumberingScheme.AlphaUpperCharacterPeriod,
            "i" => both ? PowerPointNumberingScheme.RomanLowerCharacterParenBoth : closed ? PowerPointNumberingScheme.RomanLowerCharacterParenR : PowerPointNumberingScheme.RomanLowerCharacterPeriod,
            "I" => both ? PowerPointNumberingScheme.RomanUpperCharacterParenBoth : closed ? PowerPointNumberingScheme.RomanUpperCharacterParenR : PowerPointNumberingScheme.RomanUpperCharacterPeriod,
            _ => both ? PowerPointNumberingScheme.ArabicParenBoth : closed ? PowerPointNumberingScheme.ArabicParenR
                : string.IsNullOrWhiteSpace((string?)level.Attribute(OdfNamespaces.Style + "num-suffix")) ? PowerPointNumberingScheme.ArabicPlain : PowerPointNumberingScheme.ArabicPeriod
        };
    }
}
