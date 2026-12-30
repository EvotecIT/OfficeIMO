using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// Writes <see cref="OfficeChartDataLabelTemplate"/> settings into native <c>c:dLbls</c> and <c>c:dLbl</c> elements.
/// Template members left null keep the current setting.
/// </summary>
internal static class OfficeOpenXmlChartDataLabels {
    // Elements that follow c:dLbls in a series, in the order the insertion point is looked up.
    private static readonly string[] SeriesChildrenAfterLabels = {
        "trendline", "errBars", "cat", "val", "xVal", "yVal", "bubbleSize", "smooth", "extLst"
    };

    // Elements that follow c:dLbls in a chart group, in the order the insertion point is looked up.
    private static readonly string[] GroupChildrenAfterLabels = {
        "gapWidth", "gapDepth", "overlap", "bubble3D", "bubbleScale", "showNegBubbles", "sizeRepresents", "firstSliceAng",
        "holeSize", "splitType", "splitPos", "custSplit", "secondPieSize", "serLines", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "shape", "axId", "extLst"
    };

    /// <summary>Rejects templates that cannot be written: empty number formats, invalid text, shape or leader-line settings.</summary>
    /// <param name="template">The template.</param>
    /// <param name="singlePoint">Whether the template targets one point, which cannot carry leader lines.</param>
    internal static void Validate(OfficeChartDataLabelTemplate template, bool singlePoint) {
        if (template is null) throw new ArgumentNullException(nameof(template));
        if (template.NumberFormat != null && string.IsNullOrWhiteSpace(template.NumberFormat))
            throw new ArgumentException("Number format cannot be empty.", nameof(template));
        if (template.FontSize is OfficeLength size) {
            if (size <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(template), "Font size must be greater than zero.");
            _ = NativeFontSize(size);
        }
        if (template.FontFamily != null && string.IsNullOrWhiteSpace(template.FontFamily))
            throw new ArgumentException("Font name cannot be empty.", nameof(template));
        OfficeChartStyleBounds.ValidateLineWidth(template.LineWidth, nameof(template));
        if (template.NoFill && template.FillColor != null)
            throw new ArgumentException("Cannot set both a fill color and no fill.", nameof(template));
        if (template.NoLine && (template.LineColor != null || template.LineWidth != null))
            throw new ArgumentException("Cannot set a line color or width with no line.", nameof(template));
        bool leaderLines = template.ShowLeaderLines != null || template.LeaderLineColor != null || template.LeaderLineWidth != null;
        if (leaderLines && singlePoint)
            throw new ArgumentException("Leader lines are set for a whole series or chart, not for one point.", nameof(template));
        OfficeChartStyleBounds.ValidateLineWidth(template.LeaderLineWidth, nameof(template));
    }

    /// <summary>The <c>c:dLbls</c> of a chart group or series, added in its schema position when missing.</summary>
    internal static OfficeXmlNode EnsureLabels(OfficeXmlNode owner) {
        OfficeXmlNode labels = owner.Child(NsC, "dLbls");
        if (!labels.IsNone) return labels;
        labels = owner.CreateElement(NsC, "dLbls");
        if (owner.Is(NsC, "ser")) CopySettings(owner.Parent.Child(NsC, "dLbls"), labels);
        string[] following = owner.Is(NsC, "ser") ? SeriesChildrenAfterLabels : GroupChildrenAfterLabels;
        foreach (OfficeXmlNode child in owner.Children()) {
            if (child.NamespaceId == NsC && Array.IndexOf(following, child.LocalName) >= 0) return owner.InsertBefore(labels, child);
        }
        return owner.Append(labels);
    }

    private static readonly string[] ContentFlags = { "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize" };

    /// <summary>The <c>c:dLbls</c> of a series that a label or leader line of one point needs. New ones leave the other points as they were.</summary>
    internal static OfficeXmlNode EnsureLabelsForPoint(OfficeXmlNode series) {
        bool exists = series.Child(NsC, "dLbls").Exists;
        OfficeXmlNode labels = EnsureLabels(series);
        return exists ? labels : WriteFlags(labels);
    }

    // Office shows every kind of content whose flag is left out, so new labels start with the content of the labels
    // around them, which is none in a series or chart without labels.
    private static OfficeXmlNode WriteFlags(OfficeXmlNode labels) {
        OfficeXmlChildOrder order = labels.Is(NsC, "dLbl") ? CDLblView.Order : CDLblsView.Order;
        foreach (string flag in ContentFlags) SetFlag(labels, flag, null, order);
        return labels;
    }

    /// <summary>
    /// Changes the labels of a chart group and of the series that follow it: those whose own labels show the same content
    /// as the group before the change. Such a series has labels of its own after a label for one point, or because Office
    /// wrote them, and Office reads nothing from the group for it. Settings in which it differs from the group stay.
    /// </summary>
    internal static void ApplyToGroup(OfficeXmlNode group, Action<OfficeXmlNode> change) => ApplyToGroup(group, FollowingSeries(group), change);

    /// <summary>
    /// Changes the labels of a chart group as <see cref="ApplyToGroup(OfficeXmlNode, Action{OfficeXmlNode})"/> does and draws them as
    /// callouts, or turns those back. The series that follow are chosen once, before the content of the labels changes.
    /// </summary>
    internal static void ApplyCalloutToGroup(OfficeXmlNode group, Action<OfficeXmlNode> change, bool enabled, OfficeColor? lineColor, OfficeLength? lineWidth) {
        string? line = LineMarkup(group.Child(NsC, "dLbls"));
        List<OfficeXmlNode> following = FollowingSeries(group);
        bool[] sameLine = following.Select(labels => FollowsLine(labels, line)).ToArray();
        ApplyToGroup(group, following, change);
        ApplyCallout(group.Child(NsC, "dLbls"), enabled, lineColor, lineWidth);
        if (!enabled) return;
        // Office takes no shape from the labels of the group, so the series get it too.
        for (int i = 0; i < following.Count; i++) ApplyCallout(following[i], true, sameLine[i] ? lineColor : null, sameLine[i] ? lineWidth : null);
    }

    private static void ApplyToGroup(OfficeXmlNode group, List<OfficeXmlNode> following, Action<OfficeXmlNode> change) {
        OfficeXmlNode existing = group.Child(NsC, "dLbls");
        var before = FollowedSettings.ToDictionary(name => name, name => Markup(existing, name));
        OfficeXmlNode groupLabels = EnsureLabels(group);
        change(groupLabels);
        foreach (OfficeXmlNode labels in following) {
            foreach (string name in FollowedSettings) {
                string? own = Markup(labels, name);
                if (Markup(groupLabels, name) == before[name] || own != null && own != before[name]) continue;
                OfficeXmlNode setting = groupLabels.Child(NsC, name);
                if (setting.Exists) SetOrdered(labels, setting.Clone(), CDLblsView.Order);
                else labels.RemoveChildren(NsC, name);
            }
            foreach (string flag in ContentFlags) SetFlag(labels, flag, Shows(groupLabels, flag), CDLblsView.Order);
        }
    }

    /// <summary>Removes the labels of a chart group and of the series that follow it. The labels of single points stay.</summary>
    internal static void ClearGroup(OfficeXmlNode group) {
        OfficeXmlNode groupLabels = group.Child(NsC, "dLbls");
        foreach (OfficeXmlNode labels in FollowingSeries(group)) {
            foreach (string name in FollowedSettings)
                if (Markup(labels, name) == Markup(groupLabels, name)) labels.RemoveChildren(NsC, name);
            if (IsCallout(FindShape(groupLabels))) RemoveCallout(labels);
            // Labels with settings or points of their own stay and show nothing.
            if (ContentFlags.Any(flag => Shows(labels, flag)) && labels.Children().ToList().All(child => ContentFlags.Contains(child.LocalName))) {
                labels.Remove();
                continue;
            }
            foreach (string flag in ContentFlags) SetFlag(labels, flag, false, CDLblsView.Order);
        }
        group.RemoveChildren(NsC, "dLbls");
    }

    // The c:dLbls of the series whose content is the same as the content of the group's labels. Labels from cells are a
    // choice of the series, although all of its flags can be off.
    private static List<OfficeXmlNode> FollowingSeries(OfficeXmlNode group) {
        OfficeXmlNode groupLabels = group.Child(NsC, "dLbls");
        return group.Children(NsC, "ser").ToList().Select(series => series.Child(NsC, "dLbls")).Where(labels =>
            labels.Exists && !ShowsCells(labels) && ContentFlags.All(flag => labels.Child(NsC, flag).Exists && Shows(labels, flag) == Shows(groupLabels, flag))).ToList();
    }

    private static bool Shows(OfficeXmlNode labels, string flag) => labels.Child(NsC, flag) is { IsNone: false } value && value.BoolVal() != false;

    private static bool ShowsCells(OfficeXmlNode labels) => labels.Child(NsC, "extLst").Children(NsC, "ext").ToList()
        .Any(extension => extension.Children().ToList().Any(child => child.LocalName == "showDataLabelsRange" && child.NamespaceUri == C15Uri && child.BoolVal() != false));

    private static string? Markup(OfficeXmlNode labels, string name) => Markup(labels, NsC, name);

    private static string? Markup(OfficeXmlNode parent, int ns, string name) => parent.Child(ns, name) is { IsNone: false } setting ? setting.OuterXmlText() : null;

    /// <summary>The <c>c:dLbl</c> override for one point of a series, added after the existing overrides when missing.</summary>
    internal static OfficeXmlNode EnsureLabel(OfficeXmlNode series, int pointIndex) {
        OfficeXmlNode labels = EnsureLabelsForPoint(series);
        uint index = checked((uint)pointIndex);
        OfficeXmlNode insertBefore = default;
        foreach (OfficeXmlNode child in labels.Children()) {
            if (!child.Is(NsC, "dLbl")) {
                insertBefore = child;
                break;
            }
            if (child.Child(NsC, "idx").UIntVal() == index) return child;
        }
        OfficeXmlNode label = labels.CreateElement(NsC, "dLbl");
        label.AppendVal(NsC, "idx", Text(index));
        CopySettings(labels, label);
        return WriteFlags(insertBefore.IsNone ? labels.Append(label) : labels.InsertBefore(label, insertBefore));
    }

    // Office takes nothing from the series for a point with its own label, so the label starts as a copy of the look the
    // series has.
    private static void CopySettings(OfficeXmlNode source, OfficeXmlNode target) {
        foreach (string name in CopiedSettings) {
            OfficeXmlNode setting = source.Child(NsC, name);
            if (setting.Exists) target.Append(setting.Clone());
        }
        if (IsCallout(FindShape(source))) SetCalloutShape(target);
    }

    private static readonly string[] CopiedSettings = { "numFmt", "spPr", "txPr", "dLblPos", "separator" };

    private static readonly string[] FollowedSettings = CopiedSettings.Concat(new[] { "showLeaderLines", "leaderLines" }).ToArray();

    private const string LayoutExtensionUri = "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}";

    /// <summary>Draws the labels as speech bubbles that point at their data, or turns them back into plain labels.</summary>
    internal static void ApplyCallout(OfficeXmlNode labels, bool enabled, OfficeColor? lineColor, OfficeLength? lineWidth, OfficeTheme? theme = null) {
        if (!enabled) {
            if (!RemoveCallout(labels)) return;
            // The labels of the series and points below started with a copy of this shape.
            foreach (OfficeXmlNode label in labels.Children(NsC, "dLbl")) ApplyCallout(label, false, null, null);
            if (!labels.Parent.Is(NsC, "ser")) {
                foreach (OfficeXmlNode series in labels.Parent.Children(NsC, "ser")) ApplyCallout(series.Child(NsC, "dLbls"), false, null, null);
            }
            return;
        }
        // A point with an outline that differs from the outline of its series keeps it.
        string? line = LineMarkup(labels);
        var points = labels.Children(NsC, "dLbl").ToList().Where(label => label.Child(NsC, "delete").IsNone)
            .Select(label => (Label: label, SameLine: FollowsLine(label, line))).ToList();
        OfficeXmlChildOrder order = labels.Is(NsC, "dLbl") ? CDLblView.Order : CDLblsView.Order;
        bool styled = labels.Child(NsC, "spPr").Exists;
        OfficeXmlNode properties = ChildOrAdd(labels, NsC, "spPr", order);
        if (!styled) {
            // The background and text colors of the theme, so the text stays readable on a dark slide.
            OfficeXmlNode fill = properties.CreateElement(NsA, "solidFill");
            fill.AppendVal(NsA, "schemeClr", "bg1");
            SetOrdered(properties, fill, DmlShapePropertiesView.Order);
            OfficeXmlNode outline = ChildOrAdd(properties, NsA, "ln", DmlShapePropertiesView.Order);
            OfficeXmlNode lineFill = outline.CreateElement(NsA, "solidFill");
            OfficeXmlNode gray = lineFill.AppendVal(NsA, "schemeClr", "tx1");
            gray.AppendVal(NsA, "lumMod", "25000");
            gray.AppendVal(NsA, "lumOff", "75000");
            SetOrdered(outline, lineFill, DmlLinePropertiesView.Order);
        }
        if (lineColor != null || lineWidth != null)
            ApplyLine(ChildOrAdd(properties, NsA, "ln", DmlShapePropertiesView.Order), lineColor, lineWidth, theme);
        SetCalloutShape(labels);
        // Office takes no shape from the labels above, so the points of a series get it too.
        foreach ((OfficeXmlNode label, bool sameLine) in points) ApplyCallout(label, true, sameLine ? lineColor : null, sameLine ? lineWidth : null, theme);
    }

    // Labels without an outline of their own take a new one, as they take the other settings.
    private static bool FollowsLine(OfficeXmlNode labels, string? line) => LineMarkup(labels) is not { } own || own == line;

    private static string? LineMarkup(OfficeXmlNode labels) => Markup(labels.Child(NsC, "spPr"), NsA, "ln");

    private static bool RemoveCallout(OfficeXmlNode labels) {
        OfficeXmlNode callout = FindShape(labels);
        if (!IsCallout(callout)) return false;
        // The extension can hold other settings of the label, such as its text from cells.
        OfficeXmlNode extension = callout.Parent, extensions = extension.Parent;
        callout.Remove();
        if (!extension.FirstChild.Exists) extension.Remove();
        if (!extensions.FirstChild.Exists) extensions.Remove();
        return true;
    }

    private static bool IsCallout(OfficeXmlNode shape) =>
        shape.Child(NsA, "prstGeom").Attribute("prst")?.IndexOf("Callout", StringComparison.Ordinal) >= 0;

    // The c15:spPr that gives the labels a shape other than a rectangle.
    private static OfficeXmlNode FindShape(OfficeXmlNode labels) {
        foreach (OfficeXmlNode extension in labels.Child(NsC, "extLst").Children(NsC, "ext")) {
            foreach (OfficeXmlNode child in extension.Children()) {
                if (child.LocalName == "spPr" && child.NamespaceUri == C15Uri) return child;
            }
        }
        return default;
    }

    // Gives the labels the shape of a speech bubble unless they have one, and keeps the other settings of their shape.
    private static void SetCalloutShape(OfficeXmlNode labels) {
        OfficeXmlNode shape = FindShape(labels);
        if (IsCallout(shape)) return;
        OfficeXmlNode extensions = labels.Child(NsC, "extLst");
        if (extensions.IsNone) extensions = labels.AppendNew(NsC, "extLst");
        OfficeXmlNode extension = extensions.Children(NsC, "ext").ToList()
            .FirstOrDefault(item => string.Equals(item.Attribute("uri"), LayoutExtensionUri, StringComparison.OrdinalIgnoreCase));
        if (extension.IsNone) {
            extension = extensions.AppendNew(NsC, "ext");
            extension.SetAttribute("uri", LayoutExtensionUri);
        }
        if (shape.IsNone) shape = extension.InsertBefore(extension.CreateElement(C15Uri, "spPr", "c15"), extension.FirstChild);
        shape.RemoveChildren(NsA, "custGeom");
        OfficeXmlNode geometry = shape.CreateElement(NsA, "prstGeom");
        geometry.SetAttribute("prst", "wedgeRectCallout");
        geometry.AppendNew(NsA, "avLst");
        SetOrdered(shape, geometry, DmlShapePropertiesView.Order);
    }

    /// <summary>Writes the template into a <c>c:dLbls</c> container or a point's <c>c:dLbl</c>.</summary>
    /// <param name="labels">The container or point label.</param>
    /// <param name="template">The validated template.</param>
    /// <param name="theme">The theme theme-slot colors resolve against when they cannot be written as scheme colors.</param>
    internal static void Apply(OfficeXmlNode labels, OfficeChartDataLabelTemplate template, OfficeTheme? theme = null) {
        bool point = labels.Is(NsC, "dLbl");
        OfficeXmlChildOrder order = point ? CDLblView.Order : CDLblsView.Order;
        // c:delete and the label settings are the two branches of one choice; setting anything leaves the settings branch.
        labels.RemoveChildren(NsC, "delete");

        if (template.NumberFormat != null) {
            OfficeXmlNode format = labels.CreateElement(NsC, "numFmt");
            format.SetAttribute("formatCode", template.NumberFormat);
            format.SetAttribute("sourceLinked", Text(template.SourceLinked));
            SetOrdered(labels, format, order);
        }

        if (template.NoFill || template.NoLine || template.FillColor != null || template.LineColor != null || template.LineWidth != null) {
            OfficeXmlNode properties = ChildOrAdd(labels, NsC, "spPr", order);
            if (template.NoFill) SetOrdered(properties, properties.CreateElement(NsA, "noFill"), DmlShapePropertiesView.Order);
            else if (template.FillColor is OfficeColor fill) SetOrdered(properties, SolidFill(properties, fill, theme), DmlShapePropertiesView.Order);
            if (template.NoLine) {
                OfficeXmlNode outline = ChildOrAdd(properties, NsA, "ln", DmlShapePropertiesView.Order);
                SetOrdered(outline, outline.CreateElement(NsA, "noFill"), DmlLinePropertiesView.Order);
            } else if (template.LineColor != null || template.LineWidth != null) {
                ApplyLine(ChildOrAdd(properties, NsA, "ln", DmlShapePropertiesView.Order), template.LineColor, template.LineWidth, theme);
            }
        }

        if (template.FontSize != null || template.Bold != null || template.Italic != null || template.TextColor != null || template.FontFamily != null) {
            OfficeXmlNode run = TextRunProperties(labels, order);
            if (template.FontSize is OfficeLength size) run.SetAttribute("sz", Text(NativeFontSize(size)));
            if (template.Bold is bool bold) run.SetAttribute("b", Text(bold));
            if (template.Italic is bool italic) run.SetAttribute("i", Text(italic));
            if (template.TextColor is OfficeColor color) SetOrdered(run, SolidFill(run, color, theme), DmlTextCharacterPropertiesView.Order);
            if (template.FontFamily is string family) {
                OfficeXmlNode latin = run.CreateElement(NsA, "latin");
                latin.SetAttribute("typeface", family);
                SetOrdered(run, latin, DmlTextCharacterPropertiesView.Order);
            }
        }

        if (template.Position is OfficeChartDataLabelPosition position) {
            labels.RemoveChildren(NsC, "dLblPos");
            if (NormalizePosition(labels, position) is OfficeChartDataLabelPosition written)
                SetOrdered(labels, labels.CreateVal(NsC, "dLblPos", PositionToken(written)), order);
        }

        SetFlag(labels, "showLegendKey", template.ShowLegendKey, order);
        SetFlag(labels, "showVal", template.ShowValue, order);
        SetFlag(labels, "showCatName", template.ShowCategoryName, order);
        SetFlag(labels, "showSerName", template.ShowSeriesName, order);
        SetFlag(labels, "showPercent", template.ShowPercent, order);
        SetFlag(labels, "showBubbleSize", template.ShowBubbleSize, order);

        if (template.Separator != null) {
            OfficeXmlNode separator = labels.CreateElement(NsC, "separator");
            separator.SetInnerText(template.Separator);
            SetOrdered(labels, separator, order);
        }

        if (!point && (template.ShowLeaderLines != null || template.LeaderLineColor != null || template.LeaderLineWidth != null)) {
            bool show = template.ShowLeaderLines ?? true;
            SetOrdered(labels, labels.CreateVal(NsC, "showLeaderLines", Text(show)), order);
            if (template.LeaderLineColor != null || template.LeaderLineWidth != null) {
                OfficeXmlNode leaderLines = ChildOrAdd(labels, NsC, "leaderLines", order);
                OfficeXmlNode properties = ChildOrAdd(leaderLines, NsC, "spPr", CChartLinesView.Order);
                ApplyLine(ChildOrAdd(properties, NsA, "ln", DmlShapePropertiesView.Order), template.LeaderLineColor, template.LeaderLineWidth, theme);
            }
        }
    }

    // Office expects every content flag in the settings branch. Materialize the nearest inherited value
    // so applying formatting alone preserves the point, series and chart group settings.
    private static void SetFlag(OfficeXmlNode labels, string name, bool? value, OfficeXmlChildOrder order) {
        if (value is bool flag) {
            SetOrdered(labels, labels.CreateVal(NsC, name, Text(flag)), order);
        } else if (labels.Child(NsC, name).IsNone) {
            bool inherited = InheritedFlag(labels, name);
            SetOrdered(labels, labels.CreateVal(NsC, name, Text(inherited)), order);
        }
    }

    private static bool InheritedFlag(OfficeXmlNode labels, string name) {
        if (labels.Is(NsC, "dLbl")) {
            labels = labels.Parent;
            OfficeXmlNode seriesFlag = labels.Child(NsC, name);
            if (!seriesFlag.IsNone) return seriesFlag.BoolVal() != false;
        }

        OfficeXmlNode owner = labels.Parent;
        if (!owner.Is(NsC, "ser")) return false;
        OfficeXmlNode groupFlag = owner.Parent.Child(NsC, "dLbls").Child(NsC, name);
        return !groupFlag.IsNone && groupFlag.BoolVal() != false;
    }

    private static OfficeXmlNode ChildOrAdd(OfficeXmlNode parent, int namespaceId, string localName, OfficeXmlChildOrder order) {
        OfficeXmlNode child = parent.Child(namespaceId, localName);
        return child.IsNone ? parent.InsertOrdered(parent.CreateElement(namespaceId, localName), order) : child;
    }

    // The a:defRPr of the label text, adding c:txPr with its required body and paragraph when missing.
    private static OfficeXmlNode TextRunProperties(OfficeXmlNode labels, OfficeXmlChildOrder order) {
        OfficeXmlNode text = labels.Child(NsC, "txPr");
        if (text.IsNone) {
            text = labels.CreateElement(NsC, "txPr");
            text.AppendNew(NsA, "bodyPr");
            text.AppendNew(NsA, "lstStyle");
            text.AppendNew(NsA, "p").AppendNew(NsA, "pPr").AppendNew(NsA, "defRPr");
            text.Child(NsA, "p").AppendNew(NsA, "endParaRPr");
            text = labels.InsertOrdered(text, order);
        }
        OfficeXmlNode paragraph = text.Child(NsA, "p");
        if (paragraph.IsNone) paragraph = text.AppendNew(NsA, "p");
        OfficeXmlNode paragraphProperties = paragraph.Child(NsA, "pPr");
        if (paragraphProperties.IsNone) paragraphProperties = paragraph.InsertBefore(paragraph.CreateElement(NsA, "pPr"), paragraph.FirstChild);
        OfficeXmlNode run = paragraphProperties.Child(NsA, "defRPr");
        return run.IsNone ? paragraphProperties.InsertOrdered(paragraphProperties.CreateElement(NsA, "defRPr"), DmlTextParagraphPropertiesView.Order) : run;
    }

    private static void ApplyLine(OfficeXmlNode outline, OfficeColor? color, OfficeLength? width, OfficeTheme? theme) {
        if (width is OfficeLength lineWidth) outline.SetAttribute("w", Text(lineWidth.ToEmus()));
        if (color is OfficeColor lineColor) SetOrdered(outline, SolidFill(outline, lineColor, theme), DmlLinePropertiesView.Order);
    }

    // A detached a:solidFill: a scheme color for a theme slot, otherwise RGB with its alpha when not opaque.
    internal static OfficeXmlNode SolidFill(OfficeXmlNode context, OfficeColor color, OfficeTheme? theme) {
        OfficeXmlNode fill = context.CreateElement(NsA, "solidFill");
        if (color.ThemeSlot is string slot) {
            // Text and background go through the color map of the document, which a dark design turns around.
            fill.AppendVal(NsA, "schemeClr", slot switch { "dk1" => "tx1", "lt1" => "bg1", "dk2" => "tx2", "lt2" => "bg2", _ => slot });
            return fill;
        }
        color = color.Resolve(theme ?? OfficeTheme.Default);
        OfficeXmlNode rgb = fill.AppendVal(NsA, "srgbClr", color.ToRgbHex());
        if (color.A < 255) rgb.AppendVal(NsA, "alpha", Text((int)Math.Round(color.A * 100000D / 255D)));
        return fill;
    }

    // DrawingML text sizes are hundredths of a point.
    private static int NativeFontSize(OfficeLength size) {
        int value = checked((int)Math.Round(size.ToPoints() * 100D, MidpointRounding.AwayFromZero));
        if (value <= 0) throw new ArgumentOutOfRangeException(nameof(size), "Font size must remain positive at DrawingML precision.");
        return value;
    }

    // Positions the chart group cannot take are mapped to the nearest it can, or left out (null) for doughnut best fit.
    private static OfficeChartDataLabelPosition? NormalizePosition(OfficeXmlNode labels, OfficeChartDataLabelPosition position) {
        for (OfficeXmlNode current = labels; !current.IsNone; current = current.Parent) {
            if (current.Is(NsC, "doughnutChart")) return position == OfficeChartDataLabelPosition.BestFit ? null : position;
            if (position == OfficeChartDataLabelPosition.OutsideEnd && (current.Is(NsC, "lineChart") || current.Is(NsC, "line3DChart")))
                return OfficeChartDataLabelPosition.Top;
            if (position == OfficeChartDataLabelPosition.OutsideEnd && current.Is(NsC, "barChart")) {
                string? grouping = current.ChildVal(NsC, "grouping");
                if (grouping is "stacked" or "percentStacked") return OfficeChartDataLabelPosition.Center;
            }
        }
        return position;
    }

    private static string PositionToken(OfficeChartDataLabelPosition position) => position switch {
        OfficeChartDataLabelPosition.BestFit => "bestFit",
        OfficeChartDataLabelPosition.Bottom => "b",
        OfficeChartDataLabelPosition.Center => "ctr",
        OfficeChartDataLabelPosition.InsideBase => "inBase",
        OfficeChartDataLabelPosition.InsideEnd => "inEnd",
        OfficeChartDataLabelPosition.Left => "l",
        OfficeChartDataLabelPosition.OutsideEnd => "outEnd",
        OfficeChartDataLabelPosition.Right => "r",
        OfficeChartDataLabelPosition.Top => "t",
        _ => throw new ArgumentOutOfRangeException(nameof(position))
    };
}
