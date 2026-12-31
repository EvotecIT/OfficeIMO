using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Shared native chart point-style codec; Core remains free of OpenXML dependencies.</summary>
internal static class OfficeOpenXmlChartPointStyles {
    internal static bool IsSupportedPattern(OfficeXmlNode pattern, OfficeXmlNode scheme) =>
        OfficeOpenXmlChartFills.IsSupported(pattern, scheme);

    /// <summary>Whether a gradient fill is a plain linear gradient or one that spreads from a focus, and its colours all resolve.</summary>
    internal static bool IsSupportedGradient(OfficeXmlNode gradient, OfficeXmlNode scheme) =>
        gradient.Child(NsA, "path").Exists ? OfficeOpenXmlChartFills.IsSupported(gradient, scheme) :
        gradient.Attribute("flip") is null or "none" &&
        !gradient.Child(NsA, "tileRect").HasAttributes &&
        !gradient.Child(NsA, "gsLst").Children().ToList().Any(OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms) &&
        ReadGradient(gradient, scheme) != null;

    internal static (List<OfficeGradientStop> Stops, double Degrees)? ReadGradient(OfficeXmlNode gradient, OfficeXmlNode scheme, OfficeXmlNode colorMap = default) {
        OfficeXmlNode linear = gradient.Child(NsA, "lin");
        return linear.IsNone || ReadStops(gradient, scheme, colorMap) is not { } stops ? null : (stops, (linear.IntAttr("ang") ?? 0) / 60000D);
    }

    internal static List<OfficeGradientStop>? ReadStops(OfficeXmlNode gradient, OfficeXmlNode scheme, OfficeXmlNode colorMap = default) {
        var stops = new List<OfficeGradientStop>();
        foreach (OfficeXmlNode stop in gradient.Child(NsA, "gsLst").Children(NsA, "gs")) {
            if (stop.IntAttr("pos") is not int position || position < 0 || position > 100000 ||
                OfficeOpenXmlThemeColorResolver.ResolveColor(stop, scheme, colorMap: colorMap) is not OfficeColor color) return null;
            stops.Add(new OfficeGradientStop(position / 100000D, color));
        }
        if (stops.Count < 2) return null;
        stops = stops.OrderBy(stop => stop.Offset).ToList();
        // The outer colours continue to the edges of the shape.
        if (stops[0].Offset > 0D) stops.Insert(0, new OfficeGradientStop(0D, stops[0].Color));
        if (stops[stops.Count - 1].Offset < 1D) stops.Add(new OfficeGradientStop(1D, stops[stops.Count - 1].Color));
        return stops;
    }

    internal static bool IsScaled(OfficeXmlNode gradient) => gradient.Child(NsA, "lin").BoolAttr("scaled") == true;

    /// <summary>Whether the shared renderer draws an effect list, a scene or a bevel: outer shadows, and round bevels of solid
    /// fills seen from the front under the three-point light.</summary>
    internal static bool IsSupportedEffect(OfficeXmlNode effect, OfficeXmlNode scheme, bool flattenThreeDimensional = false) {
        if (!effect.HasChildElements() && !effect.HasAttributes) return true;
        if (flattenThreeDimensional) return effect.LocalName == "sp3d";
        OfficeXmlNode properties = effect.Parent;
        OfficeXmlNode owner = properties.Parent;
        // Drop lines, up and down bars and the like are drawn without effects.
        if (!owner.IsChart("ser") && !owner.IsChart("dPt") && !owner.IsChart("marker")) return false;
        bool line = IsLineOwner(owner);
        // A single point of a line or an area is drawn without effects of its own.
        if (owner.IsChart("dPt") && (line || owner.Parent.Parent.IsChart("areaChart"))) return false;
        OfficeXmlNode paint = FindFill(properties);
        if (effect.LocalName == "effectLst")
            return effect.Children().ToList().TrueForAll(child => child.IsDrawing("outerShdw") && ReadShadow(child, scheme) != null) &&
                (line || paint.Child(NsA, "noFill").IsNone && paint.Child(NsA, "blipFill").IsNone);
        if (line || owner.ChildVal(NsC, "symbol") is "dash" or "plus" or "x" || effect.LocalName == "sp3d" && properties.Child(NsA, "scene3d").IsNone) return false;
        return ReadBevel(properties) != null && paint.Child(NsA, "noFill").IsNone && paint.Child(NsA, "gradFill").IsNone &&
            paint.Child(NsA, "pattFill").IsNone && paint.Child(NsA, "blipFill").IsNone && OfficeOpenXmlThemeColorResolver.ResolveColor(paint.Child(NsA, "solidFill"), scheme) is null or { A: 255 };
    }

    // The properties that hold the fill of a shape: its own, or those of the series for a point without a fill.
    private static OfficeXmlNode FindFill(OfficeXmlNode properties) {
        OfficeXmlNode owner = properties.Parent, point = owner.IsChart("marker") ? owner.Parent : owner;
        if (!point.IsChart("dPt") || properties.Children().ToList().Any(child => child.IsDrawing("noFill") || child.IsDrawing("solidFill") ||
                child.IsDrawing("gradFill") || child.IsDrawing("pattFill") || child.IsDrawing("blipFill"))) return properties;
        return (owner.IsChart("marker") ? point.Parent.Child(NsC, "marker") : point.Parent).Child(NsC, "spPr");
    }

    // The series and points whose properties describe a line instead of a filled shape.
    private static bool IsLineOwner(OfficeXmlNode owner) {
        OfficeXmlNode group = owner.IsChart("dPt") ? owner.Parent.Parent : owner.IsChart("ser") ? owner.Parent : OfficeXmlNode.None;
        return group.IsChart("lineChart") || group.IsChart("stockChart") || group.IsChart("scatterChart") ||
            group.IsChart("radarChart") && group.ChildVal(NsC, "radarStyle") != "filled";
    }

    /// <summary>The shadow and the bevel of a series, a point or the markers of a series with their shape properties. What the properties leave out
    /// comes from the theme, as the chart style says; null when nothing is drawn.</summary>
    internal static OfficeChartEffects? ReadEffects(OfficeXmlNode owner, OfficeXmlNode properties, OfficeXmlNode scheme, bool marker = false) {
        OfficeXmlNode list = properties.Child(NsA, "effectLst"), scene = properties.Child(NsA, "scene3d"), solid = properties.Child(NsA, "sp3d");
        // The effects of the theme are for shapes: lines have none, their markers do.
        OfficeXmlNode theme = IsLineOwner(owner) && !marker ? OfficeXmlNode.None : FindThemeEffects(owner, scheme);
        OfficeShadow? shadow = list.IsNone ? ReadShadow(theme.Child(NsA, "effectLst").Child(NsA, "outerShdw"), scheme, properties.Child(NsA, "solidFill"))
            : IsSupportedEffect(list, scheme) ? ReadShadow(list.Child(NsA, "outerShdw"), scheme) : null;
        OfficeChartBevel? bevel = scene.IsNone && solid.IsNone ? ReadBevel(theme)
            : scene.Exists && IsSupportedEffect(scene, scheme) ? ReadBevel(properties) : null;
        return shadow == null && bevel == null ? null : new OfficeChartEffects(shadow, bevel);
    }

    // Eight chart styles in a row share one of the three effects of the theme; the first eight and those with outlines have none.
    private static OfficeXmlNode FindThemeEffects(OfficeXmlNode owner, OfficeXmlNode scheme) {
        int position = ((OfficeOpenXmlChartAutomaticColors.ReadStyle(owner.Ancestor(NsC, "chartSpace")) - 1) / 8) switch { 1 => 0, 2 => 1, 3 or 5 => 2, _ => -1 };
        if (position < 0 || scheme.IsNone) return OfficeXmlNode.None;
        List<OfficeXmlNode> effects = scheme.Parent.Child(NsA, "fmtScheme").Child(NsA, "effectStyleLst").Children(NsA, "effectStyle").ToList();
        return position < effects.Count ? effects[position] : OfficeXmlNode.None;
    }

    private static OfficeShadow? ReadShadow(OfficeXmlNode shadow, OfficeXmlNode scheme, OfficeXmlNode placeholder = default) {
        if (shadow.IsNone || shadow.IntAttr("sx") is not (null or 100000) || shadow.IntAttr("sy") is not (null or 100000) ||
            shadow.IntAttr("kx") is not (null or 0) || shadow.IntAttr("ky") is not (null or 0) ||
            OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(shadow) ||
            OfficeOpenXmlThemeColorResolver.ResolveColor(shadow, scheme, placeholder) is not OfficeColor color) return null;
        double distance = Math.Max(0, shadow.IntAttr("dist") ?? 0) / 12700D, blur = Math.Max(0, shadow.IntAttr("blurRad") ?? 0) / 12700D;
        double direction = (shadow.IntAttr("dir") ?? 0) / 60000D * Math.PI / 180D;
        return new OfficeShadow(OfficeColor.FromRgb(color.R, color.G, color.B), color.A / 255D,
            // Office fades the shadows in charts over two thirds of the distance it uses for shapes.
            Math.Cos(direction) * distance, Math.Sin(direction) * distance, blur * 2D / 3D);
    }

    private static OfficeChartBevel? ReadBevel(OfficeXmlNode properties) {
        OfficeXmlNode scene = properties.Child(NsA, "scene3d"), solid = properties.Child(NsA, "sp3d");
        OfficeXmlNode camera = scene.Child(NsA, "camera"), light = scene.Child(NsA, "lightRig");
        OfficeXmlNode turn = light.Child(NsA, "rot"), view = camera.Child(NsA, "rot"), bevel = solid.Child(NsA, "bevelT");
        if (camera.Attribute("prst") != "orthographicFront" || IsTurned(view, "lat") || IsTurned(view, "lon") || IsTurned(view, "rev") ||
            light.Attribute("rig") != "threePt" || light.Attribute("dir") != "t" || IsTurned(turn, "lat") || IsTurned(turn, "lon") ||
            solid.Attribute("prstMaterial") is not (null or "warmMatte") || solid.IntAttr("z") is not (null or 0) ||
            solid.IntAttr("extrusionH") is not (null or 0) || solid.IntAttr("contourW") is not (null or 0) ||
            bevel.Attribute("prst") is not (null or "circle")) return null;
        // The back of the shape does not show, and a contour without a width draws nothing.
        return new OfficeChartBevel(Size("w"), Size("h"), (turn.IntAttr("rev") ?? 0) / 60000D);

        double Size(string name) => bevel.IsNone ? 0D : Math.Max(0, bevel.IntAttr(name) ?? 76200) / 12700D;
        static bool IsTurned(OfficeXmlNode rotation, string axis) => rotation.IntAttr(axis) is not (null or 0);
    }

    // Preserve each format's point-override budget independently of its cache limit.
    // Count duplicate and invalid records before interpreting appearances.
    internal static IReadOnlyList<OfficeXmlNode> GetBoundedPoints(OfficeXmlNode series, int maximum = 1_000_000) {
        var points = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode point in series.Children(NsC, "dPt")) {
            points.Add(point);
            if (points.Count > maximum)
                throw new System.IO.InvalidDataException($"The chart exceeds the supported limit of {maximum} point overrides.");
        }
        return points;
    }

    internal static bool IsSupported(OfficeXmlNode properties, OfficeXmlNode scheme, bool flattenThreeDimensional = false) {
        if (properties.HasAttributes) return false;
        foreach (OfficeXmlNode child in properties.Children()) {
            string name = child.NamespaceId == NsA ? child.LocalName : string.Empty;
            if (name is "effectLst" or "scene3d" or "sp3d") {
                if (!IsSupportedEffect(child, scheme, flattenThreeDimensional)) return false;
                continue;
            }
            if (name == "noFill") continue;
            if (name == "solidFill") {
                if (OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(child) ||
                    !OfficeOpenXmlThemeColorResolver.ResolveColor(child, scheme).HasValue) return false;
                continue;
            }
            if (name == "pattFill") {
                if (!IsSupportedPattern(child, scheme)) return false;
                continue;
            }
            if (name == "gradFill") {
                if (!IsSupportedGradient(child, scheme)) return false;
                continue;
            }
            if (name == "blipFill") {
                if (!OfficeOpenXmlChartFills.IsSupported(child, scheme)) return false;
                continue;
            }
            if (name == "ln") {
                int? width = child.IntAttr("w");
                if (width == 0 && child.Child(NsA, "noFill").IsNone) return false;
                if (width < 0 || width > 20116800 ||
                    HasUnsupportedLineAttributes(child)) return false;
                foreach (OfficeXmlNode lineChild in child.Children()) {
                    string lineName = lineChild.NamespaceId == NsA ? lineChild.LocalName : string.Empty;
                    if (lineName == "noFill") continue;
                    if (lineName == "solidFill" && !OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(lineChild) &&
                        OfficeOpenXmlThemeColorResolver.ResolveColor(lineChild, scheme).HasValue) continue;
                    if (lineName is "round" or "bevel") continue;
                    if (lineName == "prstDash" && lineChild.Val() == "solid") continue;
                    if (lineName == "miter" && !lineChild.HasAttributes && !lineChild.HasChildElements()) continue;
                    return false;
                }
                continue;
            }
            return false;
        }
        return true;
    }

    // Line caps are drawn on open series lines and have no visible effect on closed shapes,
    // so only pen alignment and compound lines change what a chart outline looks like.
    internal static bool HasUnsupportedLineAttributes(OfficeXmlNode outline) =>
        outline.Attribute("algn") is string alignment && alignment != "ctr" ||
        outline.Attribute("cmpd") is string compound && compound != "sng";

    internal static bool HasUnsupportedPointContent(OfficeXmlNode point) {
        OfficeXmlNode direct = point.Child(NsC, "spPr");
        bool sawMarker = false;
        foreach (OfficeXmlNode child in point.Children()) {
            string name = child.NamespaceId == NsC ? child.LocalName : string.Empty;
            if (name is "idx" or "spPr") continue;
            if (name == "explosion" && IsPieSeries(point.Parent)) continue;
            if (name == "marker" && !sawMarker && !child.HasAttributes &&
                child.Children().ToList().TrueForAll(markerChild => markerChild.Is(NsC, "spPr")) &&
                (child.Child(NsC, "spPr").IsNone || direct.IsNone ||
                    !direct.HasChildElements() && !direct.HasAttributes)) {
                sawMarker = true;
                continue;
            }
            if (name == "invertIfNegative") continue;
            if (name is "bubble3D" or "pictureOptions") continue;
            if (name == "extLst" && HasOnlyUniqueIdMetadata(child)) continue;
            return true;
        }
        return false;
    }

    private static bool HasOnlyUniqueIdMetadata(OfficeXmlNode extensions) {
        OfficeXmlNode extension = extensions.FirstChild;
        if (extensions.Children().Count != 1 || !extension.Is(NsC, "ext") ||
            !string.Equals(extension.Attribute("uri"), "{C3380CC4-5D6E-409C-BE32-E72D297353CC}", StringComparison.OrdinalIgnoreCase) ||
            extension.Children().Count != 1) return false;
        OfficeXmlNode uniqueId = extension.FirstChild;
        if (uniqueId.LocalName != "uniqueId" ||
            uniqueId.NamespaceUri != C16Uri ||
            uniqueId.HasChildElements()) return false;
        List<OfficeXmlAttribute> attributes = uniqueId.Attributes();
        return attributes.Count == 1 && attributes[0].LocalName == "val" &&
            attributes[0].NamespaceUri.Length == 0 && Guid.TryParse(attributes[0].Value, out _);
    }

    internal static IReadOnlyList<OfficeChartPointStyle?>? Read(OfficeXmlNode series, int count, OfficeXmlNode scheme) =>
        Read(GetBoundedPoints(series), count, scheme, series.Parent.LocalName.EndsWith("3DChart", StringComparison.Ordinal));

    internal static IReadOnlyList<OfficeChartPointStyle?>? Read(IReadOnlyList<OfficeXmlNode> points, int count, OfficeXmlNode scheme, bool flattenThreeDimensional = false) {
        OfficeChartPointStyle?[]? styles = null;
        foreach (OfficeXmlNode point in points) {
            uint? index = point.Child(NsC, "idx").UIntVal();
            if (!index.HasValue || index.Value >= (uint)count) continue;
            if (HasUnsupportedPointContent(point))
                throw new System.IO.InvalidDataException("The native point record contains unsupported appearance or behavior.");
            OfficeXmlNode properties = point.Child(NsC, "marker").Child(NsC, "spPr");
            if (properties.IsNone) properties = point.Child(NsC, "spPr");
            if (properties.IsNone) continue;
            if (!IsSupported(properties, scheme, flattenThreeDimensional))
                throw new System.IO.InvalidDataException("The native point appearance cannot be projected by the shared chart model.");
            var style = ReadStyle(properties, scheme);
            // Office does not draw the effects of the series on a point with its own properties.
            // On a line, such a point is its marker, which still has those of the theme.
            if (!flattenThreeDimensional)
                style = (style ?? new OfficeChartPointStyle()).WithEffects(ReadEffects(point, properties, scheme, marker: true) ?? OfficeChartEffects.None);
            if (style == null) continue;
            styles ??= new OfficeChartPointStyle?[count];
            styles[(int)index.Value] = style;
        }
        return styles;
    }

    internal static OfficeChartPointStyle? ReadSeriesStyle(OfficeXmlNode series, OfficeXmlNode scheme) {
        var style = ReadStyle(series.Child(NsC, "spPr"), scheme);
        if (!series.Parent.LocalName.EndsWith("3DChart", StringComparison.Ordinal) &&
            ReadEffects(series, series.Child(NsC, "spPr"), scheme) is { } effects)
            style = (style ?? new OfficeChartPointStyle()).WithEffects(effects);
        if (style == null || !OfficeOpenXmlChartAutomaticColors.HasAutomaticSeriesColor(series) || style.HasDrawnFill) return style;
        // The writer stores a concrete default colour for native Office. Keep that
        // colour on the series, so a caller palette can still replace it; do not
        // turn the stored default into a second explicit paint override.
        OfficeColor? automatic = style.FillColor ?? style.OutlineColor;
        return new OfficeChartPointStyle(null, style.NoFill, outlineColor: style.OutlineColor == automatic ? null : style.OutlineColor,
            outlineWidth: style.OutlineWidth, showOutline: style.ShowOutline, outlineJoin: style.OutlineJoin).WithOutlineCap(style.OutlineCap).WithEffects(style.Effects);
    }

    /// <summary>Projects qualified ribbon paint into the shared flat stroke without confusing its fill and border.</summary>
    internal static (OfficeChartPointStyle Paint, OfficeColor? Color, bool Automatic) ReadRibbonPaint(
        OfficeXmlNode series, OfficeXmlNode scheme, bool useSpreadsheetDefaultTheme = false) =>
        ReadRibbonPaint(series, scheme, new OfficeOpenXmlChartAutomaticColors.SeriesResolutionContext(),
            useSpreadsheetDefaultTheme);

    internal static (OfficeChartPointStyle Paint, OfficeColor? Color, bool Automatic) ReadRibbonPaint(
        OfficeXmlNode series, OfficeXmlNode scheme,
        OfficeOpenXmlChartAutomaticColors.SeriesResolutionContext colorContext,
        bool useSpreadsheetDefaultTheme = false) {
        var native = ReadStyle(series.Child(NsC, "spPr"), scheme);
        var inherited = ReadSeriesStyle(series, scheme);
        bool fill = native?.NoFill != true, outline = native?.ShowOutline != false;
        OfficeColor? automatic = (fill && native?.FillColor == null || outline && native?.OutlineColor == null)
            ? OfficeOpenXmlChartAutomaticColors.ResolveSeries(series, scheme, colorContext,
                useSpreadsheetDefaultTheme) : null;
        OfficeColor? body = native?.FillColor ?? (fill ? automatic : null);
        OfficeColor? border = native?.OutlineColor ?? (outline ? automatic : null);
        bool visibleFill = fill && (!body.HasValue || body.Value.A > 0);
        bool visibleOutline = outline && (!border.HasValue || border.Value.A > 0);
        OfficeColor? color = visibleFill ? body : visibleOutline ? border : body ?? border;
        bool automaticColor = OfficeOpenXmlChartAutomaticColors.HasAutomaticSeriesColor(series) ||
            (visibleFill ? native?.FillColor == null : visibleOutline && native?.OutlineColor == null);
        var paint = new OfficeChartPointStyle(inherited?.FillColor, native?.NoFill ?? false,
            inherited?.Hatch, inherited?.HatchColor, automaticColor ? null : color,
            native?.OutlineWidth, visibleFill || visibleOutline, native?.OutlineJoin);
        return (paint, color, automaticColor);
    }

    internal static OfficeChartPointStyle? ReadStyle(OfficeXmlNode properties, OfficeXmlNode scheme) {
        if (properties.IsNone) return null;
        OfficeColor? fill = OfficeOpenXmlThemeColorResolver.ResolveColor(properties.Child(NsA, "solidFill"), scheme);
        bool noFill = properties.Child(NsA, "noFill").Exists;
        OfficeXmlNode outline = properties.Child(NsA, "ln");
        OfficeColor? line = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), scheme);
        bool? showOutline = outline.IsNone ? null : outline.Child(NsA, "noFill").Exists ? false : true;
        OfficeLength? width = outline.IntAttr("w") is int emu && emu > 0 ? OfficeLength.Emus(emu) : null;
        OfficeStrokeLineJoin? join = outline.Child(NsA, "round").Exists ? OfficeStrokeLineJoin.Round :
            outline.Child(NsA, "bevel").Exists ? OfficeStrokeLineJoin.Bevel :
            outline.Child(NsA, "miter").Exists ? OfficeStrokeLineJoin.Miter : null;
        string? capType = outline.Attribute("cap");
        OfficeStrokeLineCap? cap = capType == "rnd" ? OfficeStrokeLineCap.Round :
            capType == "sq" ? OfficeStrokeLineCap.Square : null;
        if (properties.Child(NsA, "gradFill") is { IsNone: false } gradient && ReadGradient(gradient, scheme) is { } paint)
            return OfficeChartPointStyle.CreateGradient(paint.Stops, paint.Degrees, line, width, showOutline, join,
                IsScaled(gradient)).WithOutlineCap(cap);
        if (OfficeOpenXmlChartFills.Read(properties, scheme) is { } drawn)
            return OfficeChartPointStyle.CreateFilled(drawn, line, width, showOutline, join).WithOutlineCap(cap);
        if (!fill.HasValue && !noFill && !line.HasValue && !width.HasValue && !showOutline.HasValue && !join.HasValue &&
            !cap.HasValue) return null;

        return new OfficeChartPointStyle(fill, noFill, outlineColor: line, outlineWidth: width, showOutline: showOutline, outlineJoin: join).WithOutlineCap(cap);
    }

    internal static void ApplySeries(OfficeXmlNode series, OfficeSeries data, OfficeTheme? theme = null) {
        if (data.SeriesStyle != null) {
            OfficeXmlNode properties = series.Child(NsC, "spPr");
            bool created = properties.IsNone;
            if (created) properties = series.CreateElement(NsC, "spPr");
            ApplySeriesPaint(properties, data.SeriesStyle, theme);
            if (created) SetOrdered(series, properties, SeriesOrder(series));
        }
        if (data.PointStyles == null) return;
        ApplyPoints(series, data.PointStyles, data.PointColors, data.Values.Count, theme);
    }

    internal static void ApplyPoints(OfficeXmlNode series,
        IReadOnlyList<OfficeChartPointStyle?>? styles, IReadOnlyList<OfficeColor?>? colors, int count, OfficeTheme? theme = null) {
        if (styles == null && colors == null) return;
        var existing = new Dictionary<uint, OfficeXmlNode>();
        foreach (OfficeXmlNode point in GetBoundedPoints(series)) {
            if (point.Child(NsC, "idx").UIntVal() is uint index && !existing.ContainsKey(index))
                existing.Add(index, point);
        }
        OfficeXmlNode anchor = FindPointAnchor(series);
        for (int index = 0; index < count; index++) {
            OfficeChartPointStyle? style = styles?[index];
            OfficeColor? color = colors?[index];
            existing.TryGetValue((uint)index, out OfficeXmlNode point);
            if (point.IsNone && style == null && !color.HasValue) continue;
            ApplyPointCore(series, (uint)index, style, color, point, anchor, theme);
        }
    }

    internal static void ApplyPoint(OfficeXmlNode series, uint index, OfficeChartPointStyle? style, OfficeColor? legacyColor = null) {
        if (style?.OutlineWidth > OfficeLength.Points(1584)) throw new ArgumentOutOfRangeException(nameof(style), "Native chart outlines cannot exceed 1584 points.");
        if (!SupportsDataPoints(series))
            throw new NotSupportedException("Point styles are not supported by this native chart series.");
        OfficeXmlNode point = OfficeXmlNode.None;
        foreach (OfficeXmlNode item in GetBoundedPoints(series)) {
            if (item.Child(NsC, "idx").UIntVal() == index) {
                point = item;
                break;
            }
        }
        if (point.IsNone && style == null && !legacyColor.HasValue) return;
        ApplyPointCore(series, index, style, legacyColor, point, FindPointAnchor(series));
    }

    private static OfficeXmlNode FindPointAnchor(OfficeXmlNode series) {
        foreach (OfficeXmlNode child in series.Children()) {
            if (child.NamespaceId == NsC && child.LocalName is "dLbls" or "trendline" or "errBars" or "cat" or "val" or
                "xVal" or "yVal" or "bubbleSize" or "smooth" or "extLst") return child;
        }
        return OfficeXmlNode.None;
    }

    private static bool SupportsDataPoints(OfficeXmlNode series) =>
        series.Is(NsC, "ser") && series.Parent.NamespaceId == NsC && series.Parent.LocalName is
            "barChart" or "bar3DChart" or "lineChart" or "line3DChart" or "stockChart" or
            "areaChart" or "area3DChart" or "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart" or
            "scatterChart" or "radarChart" or "bubbleChart";

    private static bool IsPieSeries(OfficeXmlNode series) =>
        series.Is(NsC, "ser") && series.Parent.NamespaceId == NsC &&
        series.Parent.LocalName is "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart";

    /// <summary>The schema order of a <c>c:ser</c>'s children, which depends on the chart group that holds it.</summary>
    internal static OfficeXmlChildOrder SeriesOrder(OfficeXmlNode series) => series.Parent.LocalName switch {
        "barChart" or "bar3DChart" => CBarSerView.Order,
        "lineChart" or "line3DChart" or "stockChart" => CLineSerView.Order,
        "areaChart" or "area3DChart" => CAreaSerView.Order,
        "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart" => CPieSerView.Order,
        "scatterChart" => CScatterSerView.Order,
        "radarChart" => CRadarSerView.Order,
        "bubbleChart" => CBubbleSerView.Order,
        "surfaceChart" or "surface3DChart" => CSurfaceSerView.Order,
        _ => throw new InvalidOperationException("The series has no chart group that defines its content.")
    };

    /// <summary>Lets a new data point follow its bar series: without a flag of its own, Office inverts a negative point.</summary>
    internal static void KeepNegativeFill(OfficeXmlNode point, OfficeXmlNode series) {
        if (series.Parent.NamespaceId == NsC && series.Parent.LocalName is "barChart" or "bar3DChart" &&
            !OfficeOpenXmlChartPlotDetails.InvertsNegativeValues(series)) point.AppendVal(NsC, "invertIfNegative", Text(false));
    }

    private static void ApplyPointCore(OfficeXmlNode series, uint index,
        OfficeChartPointStyle? style, OfficeColor? legacyColor, OfficeXmlNode point, OfficeXmlNode anchor, OfficeTheme? theme = null) {
        if (style?.OutlineWidth > OfficeLength.Points(1584)) throw new ArgumentOutOfRangeException(nameof(style), "Native chart outlines cannot exceed 1584 points.");
        if (point.IsNone) {
            point = series.CreateElement(NsC, "dPt");
            point.AppendVal(NsC, "idx", Text(index));
            KeepNegativeFill(point, series);
            point = series.InsertBefore(point, anchor);
        }
        ApplyPointStyle(point, style, legacyColor, theme);
    }

    private static void ApplyPointStyle(OfficeXmlNode point, OfficeChartPointStyle? style, OfficeColor? legacyColor, OfficeTheme? theme) {
        OfficeXmlNode pointMarker = point.Child(NsC, "marker");
        bool ownerIsMarker = pointMarker.Child(NsC, "spPr").Exists;
        OfficeXmlNode styleOwner = ownerIsMarker ? pointMarker : point;
        OfficeXmlNode properties = styleOwner.Child(NsC, "spPr");
        bool created = properties.IsNone;
        if (created) properties = styleOwner.CreateElement(NsC, "spPr");
        OfficeXmlNode competing = !ownerIsMarker
            ? pointMarker.Child(NsC, "spPr")
            : point.Child(NsC, "spPr");
        if (competing.Exists) {
            ClearPointAppearance(competing);
            if (!competing.HasChildElements() && !competing.HasAttributes) competing.Remove();
        }
        ApplyPaint(properties, style, legacyColor, theme);
        bool hasContent = properties.HasChildElements() || properties.HasAttributes;
        if (created && hasContent) SetOrdered(styleOwner, properties, ownerIsMarker ? CMarkerView.Order : CDPtView.Order);
        else if (!hasContent && !created) properties.Remove();
    }

    internal static void ApplySeriesPaint(OfficeXmlNode properties, OfficeChartPointStyle style, OfficeTheme? theme = null) {
        // A detached copy to build the requested paint in, emptied first; only its children are used.
        OfficeXmlNode replacement = properties.Clone();
        replacement.RemoveAllChildElements();
        ApplyPaint(replacement, style, null, theme);
        if (style.NoFill || style.FillColor.HasValue || style.Hatch.HasValue) {
            RemoveFills(properties);
            foreach (OfficeXmlNode child in replacement.Children().ToList()) {
                if (child.Is(NsA, "ln")) continue;
                child.Remove();
                SetOrdered(properties, child, DmlShapePropertiesView.Order);
            }
        }
        OfficeXmlNode requested = replacement.Child(NsA, "ln");
        if (requested.Exists) {
            OfficeXmlNode outline = properties.Child(NsA, "ln");
            bool created = outline.IsNone;
            if (created) outline = properties.CreateElement(NsA, "ln");
            if (requested.Attribute("w") is string width) outline.SetAttribute("w", width);
            if (requested.Attribute("cap") is string cap) outline.SetAttribute("cap", cap);
            if (style.ShowOutline == false || style.OutlineColor.HasValue) {
                RemoveFills(outline);
            } else if (style.ShowOutline == true) outline.RemoveChildren(NsA, "noFill");
            if (style.OutlineJoin.HasValue) {
                outline.RemoveChildren(NsA, "round");
                outline.RemoveChildren(NsA, "bevel");
                outline.RemoveChildren(NsA, "miter");
            }
            foreach (OfficeXmlNode child in requested.Children().ToList()) {
                child.Remove();
                SetOrdered(outline, child, DmlLinePropertiesView.Order);
            }
            if (created) SetOrdered(properties, outline, DmlShapePropertiesView.Order);
        }
    }

    // The fill choices of a:spPr and a:ln.
    private static void RemoveFills(OfficeXmlNode element) {
        element.RemoveChildren(NsA, "solidFill");
        element.RemoveChildren(NsA, "noFill");
        element.RemoveChildren(NsA, "pattFill");
        element.RemoveChildren(NsA, "gradFill");
        element.RemoveChildren(NsA, "blipFill");
        element.RemoveChildren(NsA, "grpFill");
    }

    private static void ApplyPaint(OfficeXmlNode properties, OfficeChartPointStyle? style, OfficeColor? legacyColor, OfficeTheme? theme) {
        ClearPointAppearance(properties);
        if (style?.NoFill == true) SetOrdered(properties, properties.CreateElement(NsA, "noFill"), DmlShapePropertiesView.Order);
        else if (style?.Fill is OfficeChartPatternFill drawn) {
            OfficeXmlNode pattern = properties.CreateElement(NsA, "pattFill");
            pattern.SetAttribute("prst", OfficePresetPatterns.ToToken(drawn.Pattern));
            AppendColor(pattern.AppendNew(NsA, "fgClr"), drawn.Foreground, theme);
            AppendColor(pattern.AppendNew(NsA, "bgClr"), drawn.Background, theme);
            SetOrdered(properties, pattern, DmlShapePropertiesView.Order);
        } else if (style?.Fill is OfficeChartPathFill path) {
            OfficeXmlNode fade = CreateStops(path.Stops);
            OfficeXmlNode spread = fade.AppendNew(NsA, "path");
            spread.SetAttribute("path", path.Path switch { OfficeChartGradientPath.Circle => "circle", OfficeChartGradientPath.Rectangle => "rect", _ => "shape" });
            SetInsets(spread.AppendNew(NsA, "fillToRect"), path.Focus);
            SetInsets(fade.AppendNew(NsA, "tileRect"), path.Tile);
            SetOrdered(properties, fade, DmlShapePropertiesView.Order);
        } else if (style?.FillGradient is OfficeLinearGradient gradient) {
            OfficeXmlNode fade = CreateStops(gradient.Stops);
            OfficeXmlNode direction = fade.AppendNew(NsA, "lin");
            direction.SetAttribute("ang", Text((int)Math.Round(style.FillGradientAngle * 60000D)));
            direction.SetAttribute("scaled", style.FillGradientScaled ? "1" : "0");
            SetOrdered(properties, fade, DmlShapePropertiesView.Order);
        } else if ((style?.FillColor ?? legacyColor) is OfficeColor fill) {
            OfficeXmlNode solid = properties.CreateElement(NsA, "solidFill");
            AppendColor(solid, fill, theme);
            SetOrdered(properties, solid, DmlShapePropertiesView.Order);
        }
        if (style?.ShowOutline == false) {
            OfficeXmlNode hidden = properties.CreateElement(NsA, "ln");
            hidden.AppendNew(NsA, "noFill");
            SetOrdered(properties, hidden, DmlShapePropertiesView.Order);
        } else if (style?.OutlineColor != null || style?.OutlineWidth != null || style?.ShowOutline == true || style?.OutlineJoin != null ||
            style?.OutlineCap != null) {
            OfficeXmlNode outline = properties.CreateElement(NsA, "ln");
            if (style.OutlineWidth.HasValue) outline.SetAttribute("w", Text(checked((int)style.OutlineWidth.Value.ToEmus())));
            if (style.OutlineCap is OfficeStrokeLineCap cap)
                outline.SetAttribute("cap", cap == OfficeStrokeLineCap.Round ? "rnd" :
                    cap == OfficeStrokeLineCap.Square ? "sq" : "flat");
            if (style.OutlineColor is OfficeColor line) AppendColor(outline.AppendNew(NsA, "solidFill"), line, theme);
            if (style.OutlineJoin is OfficeStrokeLineJoin join) outline.AppendNew(NsA, join switch {
                OfficeStrokeLineJoin.Round => "round",
                OfficeStrokeLineJoin.Bevel => "bevel",
                _ => "miter"
            });
            SetOrdered(properties, outline, DmlShapePropertiesView.Order);
        }

        OfficeXmlNode CreateStops(IReadOnlyList<OfficeGradientStop> source) {
            OfficeXmlNode fade = properties.CreateElement(NsA, "gradFill");
            fade.SetAttribute("rotWithShape", "1");
            OfficeXmlNode stops = fade.AppendNew(NsA, "gsLst");
            foreach (OfficeGradientStop stop in source) {
                OfficeXmlNode entry = stops.AppendNew(NsA, "gs");
                entry.SetAttribute("pos", Text((int)Math.Round(stop.Offset * 100000D)));
                AppendColor(entry, stop.Color, theme);
            }
            return fade;
        }
    }

    private static void SetInsets(OfficeXmlNode rectangle, OfficeChartInsets insets) {
        foreach ((string name, double inset) in new[] { ("l", insets.Left), ("t", insets.Top), ("r", insets.Right), ("b", insets.Bottom) })
            if (inset != 0D) rectangle.SetAttribute(name, Text((int)Math.Round(inset * 100000D)));
    }

    private static void ClearPointAppearance(OfficeXmlNode properties) {
        RemoveFills(properties);
        properties.RemoveChildren(NsA, "ln");
    }

    // Appends the colour as a:srgbClr, with its alpha when it is not opaque.
    private static void AppendColor(OfficeXmlNode parent, OfficeColor color, OfficeTheme? theme) {
        color = color.Resolve(theme ?? OfficeTheme.Default);
        OfficeXmlNode value = parent.AppendVal(NsA, "srgbClr", color.ToRgbHex());
        if (color.A != 255) value.AppendVal(NsA, "alpha", Text((int)Math.Round(color.A * 100000D / 255)));
    }
}
