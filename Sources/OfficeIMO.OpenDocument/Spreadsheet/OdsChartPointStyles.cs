using OfficeIMO.Drawing;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

/// <summary>Bounded ODF point-style projection and native chart style emission.</summary>
internal static class OdsChartPointStyles {
    internal const int MaximumPoints = 4096;

    internal static bool TryRead(XElement series,
        Func<string?, XElement?> findStyle, XElement? defaultStyle,
        IReadOnlyDictionary<string, XElement> hatches, bool radial,
        out IReadOnlyList<OfficeChartPointStyle?>? styles) {
        styles = null;
        XName dataPointName = OdfNamespaces.Chart + "data-point";
        XElement[] points = series.Elements(dataPointName).Take(MaximumPoints + 1).ToArray();
        if (points.Length > MaximumPoints) return false;
        if (!TryGetPointCount((string?)series.Attribute(OdfNamespaces.Chart + "values-cell-range-address"),
                out int pointCount)) return false;
        if (pointCount > MaximumPoints) return points.All(static point => point.Attribute(OdfNamespaces.Chart + "style-name") == null);
        var result = new List<OfficeChartPointStyle?>();
        foreach (XElement point in points) {
            string? repeatedText = (string?)point.Attribute(OdfNamespaces.Chart + "repeated");
            int count = 1;
            if (repeatedText != null && (!int.TryParse(repeatedText, NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out count) || count < 1)) return false;
            if (count > MaximumPoints - result.Count) return false;
            if (count > pointCount - result.Count) return false;
            string? name = (string?)point.Attribute(OdfNamespaces.Chart + "style-name");
            OfficeChartPointStyle? appearance = null;
            if (name != null && !TryReadStyle(name, series, findStyle, defaultStyle, hatches, radial,
                    out appearance)) return false;
            for (int index = 0; index < count; index++) result.Add(appearance);
        }
        while (result.Count < pointCount) result.Add(null);
        styles = result.Any(style => style != null) ? result.AsReadOnly() : null;
        return true;
    }

    private static bool TryGetPointCount(string? address, out int count) {
        count = 0;
        if (!SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument,
                out SpreadsheetRangeReference? range) || !range!.Start.IsCell) return false;
        SpreadsheetCellReference start = range.Start;
        SpreadsheetCellReference end = range.End ?? start;
        if (!end.IsCell || start.SheetName != end.SheetName && end.SheetName != null ||
            start.Row!.Value > end.Row!.Value || start.Column!.Value > end.Column!.Value ||
            start.Row.Value != end.Row.Value && start.Column.Value != end.Column.Value) return false;
        long length = start.Row.Value == end.Row.Value
            ? (long)end.Column.Value - start.Column.Value + 1
            : end.Row.Value - start.Row.Value + 1;
        if (length < 1 || length > OdsSheet.MaximumChartPoints) return false;
        count = (int)length;
        return true;
    }

    private static bool TryReadStyle(string name, XElement series,
        Func<string?, XElement?> findStyle, XElement? defaultStyle,
        IReadOnlyDictionary<string, XElement> hatches, bool radial, out OfficeChartPointStyle? appearance) {
        appearance = null;
        var attributes = new Dictionary<XName, string>();
        bool unsupportedChartProperties = false;
        bool? unprojectedPieOffset = null;
        void AddAttributes(XElement definition, bool pointOrSeries) {
            if (pointOrSeries && HasUnsupportedChartProperties(definition, radial, ref unprojectedPieOffset))
                unsupportedChartProperties = true;
            XElement? graphic = definition.Element(OdfNamespaces.Style + "graphic-properties");
            if (graphic != null)
                foreach (XAttribute attribute in graphic.Attributes())
                    if (!attributes.ContainsKey(attribute.Name)) attributes.Add(attribute.Name, attribute.Value);
        }
        bool AddChain(string? styleName, bool pointOrSeries) {
            var visited = new HashSet<string>(StringComparer.Ordinal);
            while (!string.IsNullOrEmpty(styleName)) {
                if (!visited.Add(styleName!) || visited.Count > 32) return false;
                XElement? definition = findStyle(styleName);
                if (definition == null || (string?)definition.Attribute(OdfNamespaces.Style + "family") != "chart")
                    return false;
                AddAttributes(definition, pointOrSeries);
                styleName = (string?)definition.Attribute(OdfNamespaces.Style + "parent-style-name");
            }
            return true;
        }
        if (!AddChain(name, pointOrSeries: true) ||
            !AddChain((string?)series.Attribute(OdfNamespaces.Chart + "style-name"), pointOrSeries: true)) return false;
        if (defaultStyle != null) AddAttributes(defaultStyle, pointOrSeries: true);
        if (unsupportedChartProperties || unprojectedPieOffset == true) return false;
        string? Get(XName key) => attributes.TryGetValue(key, out string? value) ? value : null;
        foreach (XName key in attributes.Keys) {
            if (key != OdfNamespaces.Draw + "fill" &&
                key != OdfNamespaces.Draw + "fill-color" &&
                key != OdfNamespaces.Draw + "fill-hatch-name" &&
                key != OdfNamespaces.Draw + "fill-hatch-solid" &&
                key != OdfNamespaces.Draw + "stroke" &&
                key != OdfNamespaces.Draw + "stroke-linejoin" &&
                key != OdfNamespaces.Svg + "stroke-color" &&
                key != OdfNamespaces.Svg + "stroke-width") return false;
        }
        string? fillMode = Get(OdfNamespaces.Draw + "fill");
        OfficeColor? fill = null;
        bool noFill = fillMode == "none";
        OfficeChartHatchPattern? hatch = null;
        OfficeColor? hatchColor = null;
        if (fillMode != null && fillMode is not ("none" or "solid" or "hatch")) return false;
        string? fillText = Get(OdfNamespaces.Draw + "fill-color");
        if (fillText != null && !OfficeColor.TryParse(fillText, OfficeColorSyntax.Hex, out _)) return false;
        if (fillMode == "hatch") {
            if (!OdfBoolean.TryParseXml(Get(OdfNamespaces.Draw + "fill-hatch-solid"), out bool solid) || !solid ||
                !OfficeColor.TryParse(fillText, OfficeColorSyntax.Hex, out OfficeColor background) ||
                !TryReadHatch(Get(OdfNamespaces.Draw + "fill-hatch-name"), hatches,
                    out OfficeChartHatchPattern pattern, out OfficeColor ink)) return false;
            fill = background;
            hatch = pattern;
            hatchColor = ink;
        } else if (!noFill && fillText != null) {
            OfficeColor.TryParse(fillText, OfficeColorSyntax.Hex, out OfficeColor color);
            fill = color;
        } else if (fillMode == "solid") return false;
        string? strokeMode = Get(OdfNamespaces.Draw + "stroke");
        if (strokeMode != null && strokeMode is not ("none" or "solid")) return false;
        bool? showOutline = strokeMode == "none" ? false : strokeMode == "solid" ? true : null;
        OfficeColor? outline = null;
        string? outlineText = Get(OdfNamespaces.Svg + "stroke-color");
        if (outlineText != null) {
            if (!OfficeColor.TryParse(outlineText, OfficeColorSyntax.Hex, out OfficeColor parsed)) return false;
            outline = parsed;
        }
        OfficeLength? width = null;
        string? widthText = Get(OdfNamespaces.Svg + "stroke-width");
        if (widthText != null) {
            if (string.IsNullOrWhiteSpace(widthText) ||
                !OdfLength.Parse(widthText).TryToPoints(out double points) ||
                double.IsNaN(points) || double.IsInfinity(points) || points <= 0 || points > 1584)
                return false;
            width = OfficeLength.Points(points);
            if (width.Value == OfficeLength.Zero) return false;
        }
        OfficeStrokeLineJoin? join = Get(OdfNamespaces.Draw + "stroke-linejoin") switch {
            "miter" => OfficeStrokeLineJoin.Miter,
            "round" => OfficeStrokeLineJoin.Round,
            "bevel" => OfficeStrokeLineJoin.Bevel,
            null => null,
            _ => (OfficeStrokeLineJoin)(-1)
        };
        if (join.HasValue && !Enum.IsDefined(typeof(OfficeStrokeLineJoin), join.Value)) return false;
        if (fill == null && !noFill && hatch == null && showOutline == null && outline == null && width == null && join == null)
            return true;
        appearance = new OfficeChartPointStyle(fill, noFill, hatch, hatchColor, outline, width, showOutline, join);
        return true;
    }

    internal static bool HasUnprojectedSeriesPieOffset(XElement series,
        Func<string?, XElement?> findStyle, XElement? defaultStyle) {
        bool? seriesOffset = ReadPieOffset((string?)series.Attribute(OdfNamespaces.Chart + "style-name"), findStyle)
            ?? ReadPieOffset(defaultStyle);
        if (seriesOffset != true) return false;
        if (!TryGetPointCount((string?)series.Attribute(OdfNamespaces.Chart + "values-cell-range-address"),
                out int pointCount)) return true;
        int covered = 0;
        foreach (XElement point in series.Elements(OdfNamespaces.Chart + "data-point")) {
            string? repeated = (string?)point.Attribute(OdfNamespaces.Chart + "repeated");
            int count = 1;
            if (repeated != null && (!int.TryParse(repeated, NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out count) || count < 1)) return true;
            if (count > pointCount - covered) return true;
            if (ReadPieOffset((string?)point.Attribute(OdfNamespaces.Chart + "style-name"), findStyle) != false)
                return true;
            covered += count;
        }
        return covered != pointCount;
    }

    private static bool? ReadPieOffset(string? styleName, Func<string?, XElement?> findStyle) {
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrEmpty(styleName)) {
            if (!visited.Add(styleName!) || visited.Count > 32) return true;
            XElement? definition = findStyle(styleName);
            if (definition == null) return true;
            bool? offset = ReadPieOffset(definition);
            if (offset.HasValue) return offset;
            styleName = (string?)definition.Attribute(OdfNamespaces.Style + "parent-style-name");
        }
        return null;
    }

    private static bool? ReadPieOffset(XElement? definition) {
        string? offset = (string?)definition?.Element(OdfNamespaces.Style + "chart-properties")?
            .Attribute(OdfNamespaces.Chart + "pie-offset");
        return offset == null ? null : !IsZeroPieOffset(offset);
    }

    private static bool HasUnsupportedChartProperties(XElement definition, bool radial, ref bool? unprojectedPieOffset) {
        XElement? properties = definition.Element(OdfNamespaces.Style + "chart-properties");
        if (properties == null) return false;
        foreach (XAttribute attribute in properties.Attributes()) {
            if (attribute.Name == OdfNamespaces.Chart + "pie-offset") {
                if (radial && !unprojectedPieOffset.HasValue)
                    unprojectedPieOffset = !IsZeroPieOffset(attribute.Value);
                continue;
            }
            if (attribute.Name == OdfNamespaces.Chart + "stacked" ||
                attribute.Name == OdfNamespaces.Chart + "percentage" ||
                attribute.Name == OdfNamespaces.Chart + "three-dimensional") {
                if (OdfBoolean.TryParseXml(attribute.Value, out bool enabled) && !enabled)
                    continue;
                return true;
            }
            if (attribute.Name == OdfNamespaces.Chart + "solid-type" && attribute.Value == "cuboid" ||
                attribute.Name == OdfNamespaces.Chart + "link-data-style-to-source" &&
                    OdfBoolean.TryParseXml(attribute.Value, out bool linked) && linked) continue;
            return true;
        }
        return false;
    }

    private static bool IsZeroPieOffset(string value) =>
        OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double offset) && offset == 0D;

    internal static IReadOnlyDictionary<string, XElement> IndexHatches(XDocument content, XDocument? styles) {
        var index = new Dictionary<string, XElement>(StringComparer.Ordinal);
        void Add(XDocument part) {
            foreach (XElement definition in part.Descendants(OdfNamespaces.Draw + "hatch")) {
                string? name = (string?)definition.Attribute(OdfNamespaces.Draw + "name");
                if (name != null && !index.ContainsKey(name)) index.Add(name, definition);
            }
        }
        Add(content);
        if (styles != null) Add(styles);
        return index;
    }

    private static bool TryReadHatch(string? name, IReadOnlyDictionary<string, XElement> hatches,
        out OfficeChartHatchPattern pattern, out OfficeColor color) {
        pattern = default;
        color = default;
        if (string.IsNullOrEmpty(name) || !hatches.TryGetValue(name!, out XElement? definition) ||
            !OfficeColor.TryParse((string?)definition.Attribute(OdfNamespaces.Draw + "color"), OfficeColorSyntax.Hex, out color) ||
            !int.TryParse((string?)definition.Attribute(OdfNamespaces.Draw + "rotation"), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out int rotation)) return false;
        string? distanceText = (string?)definition.Attribute(OdfNamespaces.Draw + "distance");
        if (string.IsNullOrWhiteSpace(distanceText) ||
            !OdfLength.Parse(distanceText!).TryToPoints(out double spacing)) return false;
        string? kind = (string?)definition.Attribute(OdfNamespaces.Draw + "style");
        int angle = ((rotation % 1800) + 1800) % 1800;
        pattern = kind switch {
            "single" when angle == 0 => OfficeChartHatchPattern.Horizontal,
            "single" when angle == 900 => OfficeChartHatchPattern.Vertical,
            "single" when angle == 450 => OfficeChartHatchPattern.ForwardDiagonal,
            "single" when angle == 1350 => OfficeChartHatchPattern.BackwardDiagonal,
            "double" when angle == 0 || angle == 900 => OfficeChartHatchPattern.Cross,
            "double" when angle == 450 || angle == 1350 => OfficeChartHatchPattern.DiagonalCross,
            _ => (OfficeChartHatchPattern)(-1)
        };
        if (!Enum.IsDefined(typeof(OfficeChartHatchPattern), pattern)) return false;
        double normalSpacing = OdfLength.Centimeters(0.15).ToPoints();
        double wideSpacing = OdfLength.Centimeters(0.3).ToPoints();
        if (Math.Abs(spacing - normalSpacing) <= 0.05D) return true;
        if (pattern == OfficeChartHatchPattern.ForwardDiagonal &&
            Math.Abs(spacing - wideSpacing) <= 0.05D) {
            pattern = OfficeChartHatchPattern.WideForwardDiagonal;
            return true;
        }
        return false;
    }

    internal static void Write(IReadOnlyList<OfficeChartPointStyle?>? pointStyles, int pointCount,
        int seriesIndex, XElement series, ICollection<XElement> styleDefinitions,
        ICollection<XElement> hatchDefinitions) {
        if (pointStyles == null || pointStyles.All(style => !HasAppearanceOverride(style))) {
            series.Add(new XElement(OdfNamespaces.Chart + "data-point",
                new XAttribute(OdfNamespaces.Chart + "repeated", pointCount)));
            return;
        }
        if (pointStyles.Count != pointCount)
            throw new ArgumentException("Point-style count must match the chart category count.", nameof(pointStyles));
        for (int index = 0; index < pointCount; index++) {
            OfficeChartPointStyle? point = pointStyles[index];
            var dataPoint = new XElement(OdfNamespaces.Chart + "data-point");
            if (point != null && HasAppearanceOverride(point)) {
                string styleName = "ChartPoint" + seriesIndex.ToString(CultureInfo.InvariantCulture) + "_" + index.ToString(CultureInfo.InvariantCulture);
                var graphic = new XElement(OdfNamespaces.Style + "graphic-properties");
                if (point.NoFill) graphic.SetAttributeValue(OdfNamespaces.Draw + "fill", "none");
                else if (point.Hatch.HasValue) {
                    string hatchName = "ChartHatch" + seriesIndex.ToString(CultureInfo.InvariantCulture) + "_" + index.ToString(CultureInfo.InvariantCulture);
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "fill", "hatch");
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "fill-hatch-name", hatchName);
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "fill-hatch-solid", "true");
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "fill-color", OdfColor.Format(point.FillColor));
                    hatchDefinitions.Add(CreateHatch(hatchName, point));
                } else if (point.FillColor.HasValue) {
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "fill", "solid");
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "fill-color", OdfColor.Format(point.FillColor));
                }
                if (point.ShowOutline == false) graphic.SetAttributeValue(OdfNamespaces.Draw + "stroke", "none");
                else if (point.ShowOutline == true || point.OutlineColor.HasValue || point.OutlineWidth.HasValue || point.OutlineJoin.HasValue)
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "stroke", "solid");
                if (point.OutlineColor.HasValue)
                    graphic.SetAttributeValue(OdfNamespaces.Svg + "stroke-color", OdfColor.Format(point.OutlineColor));
                if (point.OutlineWidth.HasValue)
                    graphic.SetAttributeValue(OdfNamespaces.Svg + "stroke-width", OdfLength.Points(point.OutlineWidth.Value.ToPoints()).ToString());
                if (point.OutlineJoin.HasValue)
                    graphic.SetAttributeValue(OdfNamespaces.Draw + "stroke-linejoin",
                        point.OutlineJoin.Value.ToString().ToLowerInvariant());
                styleDefinitions.Add(new XElement(OdfNamespaces.Style + "style",
                    new XAttribute(OdfNamespaces.Style + "name", styleName),
                    new XAttribute(OdfNamespaces.Style + "family", "chart"), graphic));
                dataPoint.SetAttributeValue(OdfNamespaces.Chart + "style-name", styleName);
            }
            series.Add(dataPoint);
        }
    }

    internal static void Validate(IReadOnlyList<OfficeChartPointStyle?>? styles) {
        if (styles == null) return;
        foreach (OfficeChartPointStyle? style in styles) {
            if (style == null) continue;
            foreach (OfficeColor? color in new[] { style.FillColor, style.HatchColor, style.OutlineColor })
                if (color.HasValue && color.Value.Resolve(OfficeTheme.Default).A != 255)
                    throw new NotSupportedException("ODF chart point colors require opaque RGB values.");
            if (style.OutlineWidth.HasValue &&
                (!OdfLength.Points(style.OutlineWidth.Value.ToPoints()).TryToPoints(out double emittedWidth) || emittedWidth <= 0))
                throw new NotSupportedException("ODF chart point outline width is too small to serialize.");
        }
    }

    internal static bool HasAppearanceOverride(OfficeChartPointStyle? style) =>
        style != null && (style.FillColor.HasValue || style.NoFill || style.Hatch.HasValue ||
            style.HatchColor.HasValue || style.OutlineColor.HasValue || style.OutlineWidth.HasValue ||
            style.ShowOutline.HasValue || style.OutlineJoin.HasValue);

    private static XElement CreateHatch(string name, OfficeChartPointStyle point) {
        OfficeChartHatchPattern pattern = point.Hatch!.Value;
        bool crossed = pattern is OfficeChartHatchPattern.Cross or OfficeChartHatchPattern.DiagonalCross;
        int rotation = pattern switch {
            OfficeChartHatchPattern.Horizontal or OfficeChartHatchPattern.Cross => 0,
            OfficeChartHatchPattern.Vertical => 900,
            OfficeChartHatchPattern.ForwardDiagonal or OfficeChartHatchPattern.WideForwardDiagonal or OfficeChartHatchPattern.DiagonalCross => 450,
            _ => 1350
        };
        return new XElement(OdfNamespaces.Draw + "hatch",
            new XAttribute(OdfNamespaces.Draw + "name", name),
            new XAttribute(OdfNamespaces.Draw + "style", crossed ? "double" : "single"),
            new XAttribute(OdfNamespaces.Draw + "color", OdfColor.Format(point.HatchColor)!),
            new XAttribute(OdfNamespaces.Draw + "distance", pattern == OfficeChartHatchPattern.WideForwardDiagonal ? "0.3cm" : "0.15cm"),
            new XAttribute(OdfNamespaces.Draw + "rotation", rotation));
    }
}
