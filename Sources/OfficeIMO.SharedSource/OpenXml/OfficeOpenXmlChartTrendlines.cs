using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Writes and reads native series trendlines and line dash presets into the shared chart contract.</summary>
internal static class OfficeOpenXmlChartTrendlines {
    /// <summary>The largest moving-average period DrawingML allows.</summary>
    internal const int MaximumPeriod = 255;

    /// <summary>Reads the first trendline of a series, reporting what the shared renderer leaves out.</summary>
    internal static OfficeChartTrendline? Read(OfficeXmlNode series, OfficeXmlNode scheme, string seriesName) {
        OfficeXmlNode trendline = series.Child(NsC, "trendline");
        if (trendline.IsNone) return null;
        if (trendline.NextSiblingNamed(NsC, "trendline").Exists)
            OfficeOpenXmlChartFidelityScope.Approximate("Additional trendlines on a series cannot be projected.",
                "Only the first trendline of each series is drawn.");
        OfficeChartTrendlineType? type = trendline.ChildVal(NsC, "trendlineType") switch {
            "exp" => OfficeChartTrendlineType.Exponential,
            "linear" => OfficeChartTrendlineType.Linear,
            "log" => OfficeChartTrendlineType.Logarithmic,
            "movingAvg" => OfficeChartTrendlineType.MovingAverage,
            "poly" => OfficeChartTrendlineType.Polynomial,
            "power" => OfficeChartTrendlineType.Power,
            _ => null
        };
        int? order = trendline.Child(NsC, "order").ByteVal() is byte polynomialOrder ? polynomialOrder : null;
        int? period = trendline.Child(NsC, "period").UIntVal() is uint averagePeriod && averagePeriod <= int.MaxValue ? (int)averagePeriod : null;
        if (type == null || type == OfficeChartTrendlineType.Polynomial && order is null or < 2 or > 6 ||
            type == OfficeChartTrendlineType.MovingAverage && period is null or < 2 or > MaximumPeriod) {
            OfficeOpenXmlChartFidelityScope.Approximate("The native trendline type cannot be projected.",
                "A trendline the renderer cannot fit is left out.");
            return null;
        }
        OfficeXmlNode label = trendline.Child(NsC, "trendlineLbl");
        if (label.Exists &&
            (label.Child(NsC, "tx").Exists || label.Child(NsC, "layout").Child(NsC, "manualLayout").Exists))
            OfficeOpenXmlChartFidelityScope.Approximate("Custom trendline labels cannot be projected.",
                "A trendline label with its own text or position is drawn in the standard place.");
        OfficeXmlNode outline = trendline.Child(NsC, "spPr").Child(NsA, "ln");
        OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), scheme) ?? ReadAutomaticColor(series, scheme);
        OfficeLength? width = outline.IntAttr("w") is int emus && emus > 0 && emus / 12700D <= OfficeChartStyleBounds.MaximumLineWidthPoints
            ? OfficeLength.Emus(emus) : OfficeLength.Points(OfficeOpenXmlChartAutomaticFrame.LineWidth);
        double? intercept = trendline.Child(NsC, "intercept").DoubleVal() is double fixedIntercept &&
            !double.IsNaN(fixedIntercept) && !double.IsInfinity(fixedIntercept) ? fixedIntercept : null;
        bool hidden = HidesLine(outline);
        var result = new OfficeChartTrendline(type.Value, order, period,
            displayEquation: ShowsLabel(trendline, "dispEq"),
            displayRSquared: ShowsLabel(trendline, "dispRSqr"),
            color: color, width: width, intercept: intercept)
            .WithNativeDetails(trendline.Child(NsC, "forward").DoubleVal() ?? 0D, trendline.Child(NsC, "backward").DoubleVal() ?? 0D,
                ReadLegendName(series, trendline, type.Value, order, period, seriesName));
        return hidden ? result.WithHiddenLine() : result.WithDashStyle(ReadDashOrApproximate(outline));
    }

    /// <summary>Rejects a line width or moving-average period that a chart file cannot hold.</summary>
    internal static void Validate(OfficeChartTrendline? trendline, string parameterName) {
        OfficeChartStyleBounds.ValidateLineWidth(trendline?.Width, parameterName);
        if (trendline?.Period > MaximumPeriod)
            throw new ArgumentOutOfRangeException(parameterName, "Moving-average trendlines need a period of at most 255.");
    }

    /// <summary>Writes the trendline of a series whose data names one. One that is already there and says the same keeps its label and other formatting.</summary>
    internal static void Apply(OfficeXmlNode series, OfficeChartTrendline? trendline, OfficeTheme? theme, OfficeXmlNode scheme = default) {
        if (trendline == null || !TakesTrendline(series.Parent)) return;
        if (series.Child(NsC, "trendline").Exists) {
            // Comparing draws nothing, so details the renderer can't show are no reason to refuse the chart.
            using OfficeOpenXmlChartFidelityScope scope = OfficeOpenXmlChartFidelityScope.Enter(OfficeChartFidelity.BestEffort);
            if (Read(series, scheme, string.Empty) is { } current && IsSame(series, current, trendline, theme ?? OfficeTheme.Default, scheme)) return;
        }
        Write(series, trendline, theme);
    }

    /// <summary>Replaces the trendlines of a series.</summary>
    internal static void Write(OfficeXmlNode series, OfficeChartTrendline trendline, OfficeTheme? theme = null) {
        Validate(trendline, nameof(trendline));
        // Built detached, so a value that fails partway leaves the series as it was.
        OfficeXmlNode element = series.CreateElement(NsC, "trendline");
        if (trendline.Color != null || trendline.Width != null || trendline.DashStyle != null || trendline.HidesLine) {
            OfficeXmlNode outline = element.AppendNew(NsC, "spPr").AppendNew(NsA, "ln");
            if (trendline.Width is OfficeLength width) outline.SetAttribute("w", Text(width.ToEmus()));
            if (trendline.HidesLine) outline.AppendNew(NsA, "noFill");
            else if (trendline.Color is OfficeColor color) outline.Append(OfficeOpenXmlChartDataLabels.SolidFill(outline, color, theme));
            if (trendline.DashStyle is OfficeStrokeDashStyle dash) outline.AppendVal(NsA, "prstDash", DashToken(dash));
        }
        element.AppendVal(NsC, "trendlineType", TypeToken(trendline.Type));
        if (trendline.Order is int order) element.AppendVal(NsC, "order", Text(order));
        if (trendline.Period is int period) element.AppendVal(NsC, "period", Text(period));
        if (trendline.Forward > 0D) element.AppendVal(NsC, "forward", Text(trendline.Forward));
        if (trendline.Backward > 0D) element.AppendVal(NsC, "backward", Text(trendline.Backward));
        if (trendline.Intercept is double intercept) element.AppendVal(NsC, "intercept", Text(intercept));
        // Office shows both when they are left out.
        element.AppendVal(NsC, "dispRSqr", Text(trendline.DisplayRSquared));
        element.AppendVal(NsC, "dispEq", Text(trendline.DisplayEquation));

        series.RemoveChildren(NsC, "trendline");
        OfficeXmlNode following = default;
        foreach (string name in ChildrenAfterTrendline) {
            following = series.Child(NsC, name);
            if (following.Exists) break;
        }
        series.InsertBefore(element, following);
    }

    /// <summary>Whether a trendline shows its equation (<c>dispEq</c>) or R squared (<c>dispRSqr</c>). Office shows them unless they are switched off.</summary>
    internal static bool ShowsLabel(OfficeXmlNode trendline, string name) => trendline.Child(NsC, name).BoolVal() != false;

    private static readonly string[] ChildrenAfterTrendline = { "errBars", "cat", "val", "xVal", "yVal", "bubbleSize", "smooth", "shape", "extLst" };

    // Office fits no trendline to stacked, 3-D, radar, pie, stock and surface series.
    private static bool TakesTrendline(OfficeXmlNode layer) =>
        layer.Is(NsC, "scatterChart") || layer.Is(NsC, "bubbleChart") ||
        (layer.Is(NsC, "barChart") || layer.Is(NsC, "lineChart") || layer.Is(NsC, "areaChart")) &&
        layer.ChildVal(NsC, "grouping") is not ("stacked" or "percentStacked");

    private static bool IsSame(OfficeXmlNode series, OfficeChartTrendline current, OfficeChartTrendline wanted, OfficeTheme theme, OfficeXmlNode scheme) =>
        current.Type == wanted.Type && current.Order == wanted.Order && current.Period == wanted.Period &&
        current.Forward == wanted.Forward && current.Backward == wanted.Backward && current.Intercept == wanted.Intercept &&
        current.DisplayEquation == wanted.DisplayEquation && current.DisplayRSquared == wanted.DisplayRSquared &&
        (wanted.Color is not { } color || IsSameColor(series, current, color, theme, scheme)) &&
        (wanted.Width == null || current.Width == wanted.Width) &&
        (wanted.DashStyle == null || current.DashStyle == wanted.DashStyle) &&
        (wanted.HidesLine ? current.HidesLine : !current.HidesLine || wanted.Color == null);

    // A color of the theme is stored by its name, which needs no reading to be compared.
    private static bool IsSameColor(OfficeXmlNode series, OfficeChartTrendline current, OfficeColor wanted, OfficeTheme theme, OfficeXmlNode scheme) {
        OfficeXmlNode stored = series.Child(NsC, "trendline").Child(NsC, "spPr").Child(NsA, "ln").Child(NsA, "solidFill").Child(NsA, "schemeClr");
        if (stored.Exists && wanted.IsThemeRole)
            return stored.FirstChild.IsNone && OfficeOpenXmlChartDataLabels.SolidFill(series, wanted, theme).ChildVal(NsA, "schemeClr") == stored.Val();
        // Without the colors of the document there is no telling, and the trendline stays.
        return stored.Exists && scheme.IsNone || current.Color == wanted.Resolve(theme);
    }

    private static string TypeToken(OfficeChartTrendlineType type) => type switch {
        OfficeChartTrendlineType.Exponential => "exp",
        OfficeChartTrendlineType.Logarithmic => "log",
        OfficeChartTrendlineType.MovingAverage => "movingAvg",
        OfficeChartTrendlineType.Polynomial => "poly",
        OfficeChartTrendlineType.Power => "power",
        _ => "linear"
    };

    private static string DashToken(OfficeStrokeDashStyle dash) => dash switch {
        OfficeStrokeDashStyle.Dash => "dash",
        OfficeStrokeDashStyle.Dot => "dot",
        OfficeStrokeDashStyle.DashDot => "dashDot",
        OfficeStrokeDashStyle.DashDotDot => "lgDashDotDot",
        _ => "solid"
    };

    /// <summary>The colour of a trendline without a stored one: that of the chart text.</summary>
    internal static OfficeColor ReadAutomaticColor(OfficeXmlNode series, OfficeXmlNode scheme) =>
        OfficeOpenXmlChartAutomaticColors.ReadStyle(series.Ancestor(NsC, "chartSpace")) > 40
            ? OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "lt1") ?? OfficeColor.White
            : OfficeOpenXmlChartPlotDetails.ReadDarkColor(scheme);

    /// <summary>True when the trendline's outline has no fill, so only its labels show.</summary>
    internal static bool HidesLine(OfficeXmlNode outline) => outline.Child(NsA, "noFill").Exists;

    // Office lists each trendline in the legend after every series, unless that entry is deleted. Only the chart
    // groups and their series are visited, never the cached points.
    private static bool HasLegendEntry(OfficeXmlNode series) {
        OfficeXmlNode chart = series.Ancestor(NsC, "chart");
        OfficeXmlNode legend = chart.Child(NsC, "legend");
        OfficeXmlNode plotArea = chart.Child(NsC, "plotArea");
        if (legend.IsNone || plotArea.IsNone) return false;
        int seriesCount = 0, ordinal = 0;
        bool found = false;
        foreach (OfficeXmlNode layer in plotArea.Children()) {
            if (!layer.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            foreach (OfficeXmlNode item in layer.Children()) {
                if (item.LocalName != "ser") continue;
                seriesCount++;
                if (item == series) found = true;
                else if (!found && item.Child(NsC, "trendline").Exists) ordinal++;
            }
        }
        uint entry = (uint)(seriesCount + ordinal);
        foreach (OfficeXmlNode item in legend.Children(NsC, "legendEntry")) {
            if (item.Child(NsC, "idx").UIntVal() != entry) continue;
            OfficeXmlNode deleted = item.Child(NsC, "delete");
            if (deleted.Exists && deleted.BoolVal() != false) return false;
        }
        return true;
    }

    /// <summary>Reads the trendline dash, reporting a preset the renderer cannot draw.</summary>
    internal static OfficeStrokeDashStyle? ReadDashOrApproximate(OfficeXmlNode outline) {
        OfficeStrokeDashStyle? dash = ReadDash(outline);
        if ((outline.Child(NsA, "prstDash").Exists || outline.Child(NsA, "custDash").Exists) && !dash.HasValue)
            OfficeOpenXmlChartFidelityScope.Approximate("The trendline dash pattern cannot be projected.",
                "A trendline dash pattern the renderer cannot draw is drawn solid.");
        return dash;
    }

    // Office lists each trendline in the legend after the series, under its own name or an automatic one,
    // unless that legend entry is deleted.
    internal static string? ReadLegendName(OfficeXmlNode series, OfficeXmlNode trendline, OfficeChartTrendlineType type,
        int? order, int? period, string seriesName) {
        if (!HasLegendEntry(series)) return null;
        string? own = trendline.ChildText(NsC, "name");
        return string.IsNullOrWhiteSpace(own)
            ? OfficeChartDrawingRenderer.GetTrendlineLegendName(new OfficeChartTrendline(type, order, period), seriesName)
            : own;
    }

    /// <summary>
    /// Maps a DrawingML preset dash to the shared pattern. The <c>sys</c> and long presets differ from their
    /// base pattern only in segment length relative to the line width; best-effort projections draw them with
    /// the nearest pattern and report it.
    /// </summary>
    internal static OfficeStrokeDashStyle? ReadDash(OfficeXmlNode outline) {
        string? preset = outline.ChildVal(NsA, "prstDash");
        switch (preset) {
            case null: return null;
            case "solid": return OfficeStrokeDashStyle.Solid;
            case "dash": return OfficeStrokeDashStyle.Dash;
            case "dot": return OfficeStrokeDashStyle.Dot;
            case "dashDot": return OfficeStrokeDashStyle.DashDot;
            case "lgDashDotDot": return OfficeStrokeDashStyle.DashDotDot;
        }
        OfficeStrokeDashStyle? nearest = preset switch {
            "sysDash" or "lgDash" => OfficeStrokeDashStyle.Dash,
            "sysDot" => OfficeStrokeDashStyle.Dot,
            "sysDashDot" or "lgDashDot" => OfficeStrokeDashStyle.DashDot,
            "sysDashDotDot" => OfficeStrokeDashStyle.DashDotDot,
            _ => null
        };
        if (!nearest.HasValue || !OfficeOpenXmlChartFidelityScope.AllowsApproximation) return null;
        OfficeOpenXmlChartFidelityScope.Record("The '" + preset + "' dash pattern is drawn with the nearest shared dash pattern.");
        return nearest;
    }
}
