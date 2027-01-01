using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>The painted outline of a native shape, for converters that keep shapes instead of drawing them.</summary>
internal sealed class OdfDrawnShape {
    internal OdfDrawnShape(IReadOnlyList<OfficeShape> parts, double left, double top, double width, double height, OfficeTransform transform) {
        Parts = parts; Left = left; Top = top; Width = width; Height = height; Transform = transform;
    }
    /// <summary>The parts in painting order. Their points count from the corner of the frame and can lie outside it.</summary>
    internal IReadOnlyList<OfficeShape> Parts { get; }
    internal double Left { get; }
    internal double Top { get; }
    internal double Width { get; }
    internal double Height { get; }
    /// <summary>The transform of the shape and the groups around it, from page coordinates to page coordinates.</summary>
    internal OfficeTransform Transform { get; }
    /// <summary>The text area of a custom shape inside its frame.</summary>
    internal (double Left, double Top, double Width, double Height)? TextArea { get; set; }
    internal OdfGradientPattern? Gradient { get; set; }
    internal byte[]? FillImage { get; set; }
    /// <summary>The parts that <see cref="FillImage"/> fills.</summary>
    internal HashSet<OfficeShape> ImageParts { get; } = new();
    internal bool TilesFillImage { get; set; }
    /// <summary>Whether something about the look of the shape could not be read.</summary>
    internal bool HasLosses { get; set; }
}

/// <summary>Where a paragraph starts, the space around it and its list label.</summary>
internal sealed class OdfParagraphPlacement {
    internal double Left { get; set; }
    internal double Right { get; set; }
    internal double Before { get; set; }
    internal double After { get; set; }
    /// <summary>Where the first line, or the list label in front of it, starts from <see cref="Left"/>.</summary>
    internal double FirstLine { get; set; }
    /// <summary>Where the positions of the tab stops count from.</summary>
    internal double TabOrigin { get; set; }
    /// <summary>The list level style, or null outside lists.</summary>
    internal XElement? ListLevel { get; set; }
    internal string? Label { get; set; }
    internal long Number { get; set; }
    internal OfficeRichTextRun? LabelRun { get; set; }
}

public sealed partial class OdgPage {
    /// <summary>Reads the outline and paint of a shape in any OpenDocument page, or null for elements without an outline of their own.</summary>
    internal static OdfDrawnShape? ReadDrawnShape(OdfDocument document, XElement element) {
        var shape = new OdgShape(document, element);
        var report = new OdfConversionReport("ODF", "drawing");
        string feature = "shape";
        try {
            OfficeTransform transform = OdfDrawingTransform.Parse(shape.NativeTransform);
            foreach (XElement group in element.Ancestors(OdfNamespaces.Draw + "g"))
                transform = transform.Then(OdfDrawingTransform.Parse((string?)group.Attribute(OdfNamespaces.Draw + "transform")));
            double left, top, width, height;
            List<ShapePart> parts;
            (double, double, double, double)? textArea = null;
            if (shape.ElementName is "line" or "connector" or "measure") {
                IReadOnlyList<OfficePathCommand> route;
                if (shape.IsConnector) route = shape.ReadConnectorRoute(report, feature);
                else route = new[] { OfficePathCommand.MoveTo(End("x1"), End("y1")), OfficePathCommand.LineTo(End("x2"), End("y2")) };
                OfficePoint[] points = OdgShape.ConnectorPathPoints(route).ToArray();
                left = points.Min(static point => point.X); top = points.Min(static point => point.Y);
                width = points.Max(static point => point.X) - left; height = points.Max(static point => point.Y) - top;
                parts = new List<ShapePart> { new(OfficeShape.Path(Math.Max(width, 0.01D), Math.Max(height, 0.01D), route.Select(command => command.Translate(left, top)))) };
            } else {
                if (shape.ElementName is not ("rect" or "ellipse" or "circle" or "custom-shape" or "frame") && !shape.HasLocalGeometry) return null;
                OfficeRect bounds = shape.ReadDeclaredBounds();
                left = bounds.Left.ToPoints(); top = bounds.Top.ToPoints(); width = bounds.Width.ToPoints(); height = bounds.Height.ToPoints();
                if (shape.ElementName == "custom-shape") {
                    OdfEnhancedGeometry? geometry = ReadEnhancedGeometry(shape, width, height, report, feature);
                    if (geometry == null) return null;
                    parts = CreateShapeParts(geometry, width, height);
                    textArea = geometry.TextArea;
                } else parts = new List<ShapePart> { new(shape.CreateDrawingGeometry(width, height)) };
            }
            foreach (ShapePart part in parts) {
                PaintShapePart(shape, part, report, transform);
                OfficeShape geometry = part.Geometry;
                if (part.Source == null && HasFill(geometry) && !IsClosedDrawGeometry(geometry)) ClearFill(geometry);
            }
            var result = new OdfDrawnShape(parts.Select(static part => part.Geometry).ToArray(), left, top, width, height, transform) { TextArea = textArea };
            if (parts.Any(static part => part.Geometry.FillGradient != null || part.Geometry.FillRadialGradient != null)) result.Gradient = shape.ResolveFillGradient().Pattern;
            if (shape.ReadGraphicProperty(OdfNamespaces.Draw + "fill") is "bitmap" or "hatch" && shape.ReadGraphicProperty(OdfNamespaces.Draw + "fill-image-name") is { Length: > 0 } image) {
                try {
                    result.FillImage = document.Styles.ReadFillImage(image);
                    result.TilesFillImage = shape.ReadGraphicProperty(OdfNamespaces.Style + "repeat") is null or "repeat";
                    foreach (ShapePart part in parts) if (part.Source?.Filled ?? IsClosedDrawGeometry(part.Geometry)) result.ImageParts.Add(part.Geometry);
                } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or ArgumentException or OfficeLimitExceededException) { result.HasLosses = true; }
            }
            result.HasLosses |= report.Mappings.Any(static mapping => mapping.Status is OdfConversionMappingStatus.Unsupported or OdfConversionMappingStatus.Skipped);
            return result;
        } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException or InvalidDataException or OverflowException or OfficeLimitExceededException or InvalidOperationException) {
            return null;
        }

        double End(string name) => OdfLength.Parse((string?)element.Attribute(OdfNamespaces.Svg + name) ?? "0cm").ToPoints();
    }

    /// <summary>Reads where the paragraphs of a shape start and how their lists are labelled.</summary>
    internal static Dictionary<XElement, OdfParagraphPlacement> ReadParagraphPlacements(OdfDocument document, XElement element) {
        var shape = new OdgShape(document, element);
        var result = new Dictionary<XElement, OdfParagraphPlacement>();
        var losses = new HashSet<string>(StringComparer.Ordinal);
        OdfDrawingListResolver? lists = null;
        bool relativeTabs = (string?)document.Styles.FindDefaultProperties(OdfStyleFamily.Paragraph, OdfNamespaces.Style + "paragraph-properties")
            ?.Attribute(OdfNamespaces.Text + "relative-tab-stop-position") is not ("false" or "0");
        try { lists = new OdfDrawingListResolver(shape, losses); }
        catch (Exception exception) when (exception is NotSupportedException or FormatException or ArgumentException) { }
        foreach (XElement paragraph in OdfTextTraversal.Paragraphs(shape.TextRoot)) {
            var source = new OdfTextParagraph(document, paragraph, element);
            try {
                double left = ParagraphMargin(source, "margin-left"), tabOrigin = left;
                double indent = TextLength(source.Resolve(static style => style.TextIndentValue), allowNegative: true);
                var placement = new OdfParagraphPlacement {
                    Right = ParagraphMargin(source, "margin-right"), Before = ParagraphMargin(source, "margin-top"), After = ParagraphMargin(source, "margin-bottom")
                };
                if (lists?.For(paragraph) is { } entry) {
                    // A picture stands where a character would.
                    if (entry.Level.Name == OdfNamespaces.Text + "list-level-style-image" && paragraph.Parent?.Name == OdfNamespaces.Text + "list-item" &&
                        !paragraph.ElementsBeforeSelf().Any(OdfTextTraversal.IsParagraph)) entry = new OdfDrawingListResolver.Entry(entry.Level, "\u2022", entry.Number);
                    OfficeTextParagraphIndent hanging = OfficeTextParagraphIndent.Empty;
                    OfficeTextParagraphLabel? label = ProjectListLabel(entry, source, OdfTextStyleResolver.ResolveFontSize(source.Styles, losses), losses, ref left, ref hanging, ref tabOrigin);
                    indent = label == null ? 0D : label.Position - left;
                    placement.ListLevel = entry.Level; placement.Label = entry.Label; placement.Number = entry.Number; placement.LabelRun = label?.Run;
                }
                placement.Left = left; placement.FirstLine = indent;
                placement.TabOrigin = relativeTabs ? tabOrigin : 0D;
                result[paragraph] = placement;
            } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException or OverflowException) { }
        }
        return result;
    }
}
