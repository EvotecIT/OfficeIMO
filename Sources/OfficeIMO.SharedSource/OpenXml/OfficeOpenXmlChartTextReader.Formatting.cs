using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

internal sealed partial class OfficeOpenXmlChartTextReader {
    internal readonly struct NativeText {
        internal NativeText(double? size, OfficeFontStyle? style, OfficeColor? color, string? family) { Size = size; Style = style; Color = color; Family = family; }
        internal double? Size { get; }
        internal OfficeFontStyle? Style { get; }
        internal OfficeColor? Color { get; }
        internal string? Family { get; }
        internal bool SameAs(NativeText other) => Size == other.Size && Style == other.Style && Nullable.Equals(Color, other.Color) &&
            string.Equals(Family, other.Family, StringComparison.OrdinalIgnoreCase);
    }

    // Chart parts of OfficeIMO's own trees, registered by the host that holds them.
    private static readonly ConditionalWeakTable<OfficeXmlTree, IOfficeChartPart> TreeChartParts = new();

    /// <summary>
    /// Records the chart part a tree holds, so text read from a chart element in that tree resolves its color map and
    /// chart style through that part.
    /// </summary>
    internal static void AttachChartPart(OfficeXmlTree tree, IOfficeChartPart part) {
        TreeChartParts.Remove(tree);
        TreeChartParts.Add(tree, part);
    }

    /// <summary>
    /// The chart part whose <c>c:chartSpace</c> root holds <paramref name="chart"/>, or null when the chart's parent is
    /// not a part's chart space root.
    /// </summary>
    internal static IOfficeChartPart? ChartPartOf(OfficeXmlNode chart) => ChartPartOfSpace(chart.Parent);

    /// <summary>The chart part whose root is <paramref name="space"/>, or null when it is not a part's chart space root.</summary>
    internal static IOfficeChartPart? ChartPartOfSpace(OfficeXmlNode space) {
        if (!space.Is(NsC, "chartSpace") || !space.Parent.IsNone) return null;
        if (space.Tree is { } tree && space.Node == tree.Root && TreeChartParts.TryGetValue(tree, out IOfficeChartPart? held)) return held;
        return null;
    }

    internal static NativeText ReadNativeText(OfficeXmlNode chart, OfficeXmlNode owner, OfficeXmlNode scheme, bool allowMultiline = false) {
        if (owner.IsNone) return default;
        if (owner.Is(NsC, "title")) return ReadTitleText(chart, owner, scheme, allowMultiline);
        IOfficeChartPart? chartPart = ChartPartOf(chart);
        OfficeXmlNode colorMap = chartPart != null
            ? OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart) : default;
        NativeText inherited = ReadTextPropertyDefaults(default, chart.Parent.Child(NsC, "txPr"), scheme, colorMap);
        return ReadNativeText(owner, scheme, colorMap, inherited, allowMultiline);
    }

    /// <summary>
    /// Reads the text of a chart or axis title with every setting Office fills in. A title typed into the chart is
    /// 18-point regular Arial unless its paragraph has defaults. One that has them, one that comes from a cell and one
    /// that shows the name of the only series (no title element) follow the chart text in bold, a fifth larger for the chart title.
    /// </summary>
    internal static NativeText ReadTitleText(OfficeXmlNode chart, OfficeXmlNode title, OfficeXmlNode scheme, bool allowMultiline = false) {
        IOfficeChartPart? chartPart = ChartPartOf(chart);
        OfficeXmlNode colorMap = chartPart != null
            ? OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart) : default;
        OfficeOpenXmlChartAutomaticFrame automatic = OfficeOpenXmlChartAutomaticFrame.Read(chart.Parent, scheme, colorMap);
        NativeText inherited;
        if (IsPlainTitle(title)) {
            // PowerPoint draws it black on every slide, whatever the colours of the theme.
            bool presentation = chartPart?.HostColorMap is { IsNone: false } map && !map.Is(OfficeXmlNamespaces.WordprocessingML, "clrSchemeMapping");
            inherited = new NativeText(OfficeOpenXmlChartAutomaticFrame.PlainTitleSize, OfficeFontStyle.Regular,
                presentation ? OfficeColor.Black : automatic.PlainTitle, OfficeOpenXmlChartAutomaticFrame.PlainTitleFont);
        } else {
            NativeText text = ReadTextPropertyDefaults(new NativeText(null, OfficeFontStyle.Bold, automatic.Text, null),
                chart.Parent.Child(NsC, "txPr"), scheme, colorMap);
            bool axisTitle = !title.IsNone && title.Parent != chart;
            double size = text.Size is not double stored ? OfficeOpenXmlChartAutomaticFrame.TextSize :
                axisTitle ? stored : Math.Round(1.2D * stored, MidpointRounding.AwayFromZero);
            // Resolved here so that it compares equal to a title that names the same font.
            inherited = new NativeText(size, text.Style, text.Color, text.Family ?? SchemeTypeface(scheme.Parent.Child(NsA, "fontScheme"), "minorFont"));
        }
        if (title.IsNone) return inherited;
        try {
            return ReadNativeText(title, scheme, colorMap, inherited, allowMultiline);
        } catch (NotSupportedException) {
            // Runs that agree once they follow the chart text only differ in what Office fills in. Other reasons throw again.
            NativeText stored = ReadNativeText(title, scheme, colorMap,
                ReadTextPropertyDefaults(default, chart.Parent.Child(NsC, "txPr"), scheme, colorMap), allowMultiline);
            OfficeOpenXmlChartFidelityScope.Record("A title whose parts store different formatting is drawn in one format.");
            return new NativeText(stored.Size ?? inherited.Size, stored.Style ?? inherited.Style, stored.Color ?? inherited.Color, stored.Family ?? inherited.Family);
        }
    }

    /// <summary>Whether a title is typed into the chart without defaults for its paragraph.</summary>
    internal static bool IsPlainTitle(OfficeXmlNode title) {
        OfficeXmlNode rich = title.Child(NsC, "tx").Child(NsC, "rich");
        return !rich.IsNone && rich.Children(NsA, "p").ToList().All(paragraph => paragraph.Child(NsA, "pPr").Child(NsA, "defRPr").IsNone);
    }

    /// <summary>Reads the format of each run and field typed into one data label, which follow the settings of the labels around it.</summary>
    internal static IReadOnlyList<(OfficeXmlNode Run, NativeText Text)> ReadLabelRuns(OfficeXmlNode label, OfficeXmlNode scheme, OfficeXmlNode colorMap, NativeText inherited) {
        var runs = new List<(OfficeXmlNode, NativeText)>();
        ReadRuns(label.Child(NsC, "tx").Child(NsC, "rich"), scheme, colorMap,
            ReadTextPropertyDefaults(inherited, label.Child(NsC, "txPr"), scheme, colorMap), allowMultiline: true, (run, text) => runs.Add((run, text)), emptyFields: true);
        return runs;
    }

    private static NativeText ReadNativeText(OfficeXmlNode owner, OfficeXmlNode scheme,
        OfficeXmlNode colorMap, NativeText inherited, bool allowMultiline = false) {
        inherited = ReadTextPropertyDefaults(inherited, owner.Child(NsC, "txPr"), scheme, colorMap);
        OfficeXmlNode rich = owner.Child(NsC, "tx").Child(NsC, "rich");
        if (rich.IsNone) return inherited;
        NativeText? selected = null;
        ReadRuns(rich, scheme, colorMap, inherited, allowMultiline, (_, current) => {
            if (selected.HasValue && !selected.Value.SameAs(current))
                throw new NotSupportedException("Mixed chart text formatting cannot be projected.");
            selected = current;
        });
        return selected ?? inherited;
    }

    private static void ReadRuns(OfficeXmlNode rich, OfficeXmlNode scheme, OfficeXmlNode colorMap, NativeText inherited, bool allowMultiline,
        Action<OfficeXmlNode, NativeText> found, bool emptyFields = false) {
        QualifyTextLayout(rich, allowMultiline);
        Dictionary<string, OfficeXmlNode> listLevels = ReadListLevels(rich);
        foreach (OfficeXmlNode paragraph in rich.Children(NsA, "p")) {
            OfficeXmlNode paragraphProperties = paragraph.Child(NsA, "pPr");
            int level = paragraphProperties.IntAttr("lvl") ?? 0;
            listLevels.TryGetValue($"lvl{level + 1}pPr", out OfficeXmlNode list);
            NativeText paragraphText = ApplyNativeText(inherited, list.Child(NsA, "defRPr"), scheme, colorMap);
            paragraphText = ApplyNativeText(paragraphText, paragraphProperties.Child(NsA, "defRPr"), scheme, colorMap);
            foreach (OfficeXmlNode run in paragraph.Children()) {
                if (!(run.NamespaceId == NsA && run.LocalName is "r" or "fld")) continue;
                if (string.IsNullOrEmpty(run.Child(NsA, "t").InnerText) && !(emptyFields && run.LocalName == "fld")) continue;
                found(run, ApplyNativeText(paragraphText, run.Child(NsA, "rPr"), scheme, colorMap));
            }
        }
    }

    internal static NativeText ReadTextPropertyDefaults(NativeText inherited, OfficeXmlNode properties, OfficeXmlNode scheme, OfficeXmlNode colorMap) {
        if (properties.IsNone) return inherited;
        QualifyTextLayout(properties);
        Dictionary<string, OfficeXmlNode> listLevels = ReadListLevels(properties);
        NativeText? selected = null;
        foreach (OfficeXmlNode paragraph in properties.Children(NsA, "p")) {
            OfficeXmlNode paragraphProperties = paragraph.Child(NsA, "pPr");
            int level = paragraphProperties.IntAttr("lvl") ?? 0;
            listLevels.TryGetValue($"lvl{level + 1}pPr", out OfficeXmlNode list);
            NativeText current = ApplyNativeText(inherited, list.Child(NsA, "defRPr"), scheme, colorMap);
            current = ApplyNativeText(current, paragraphProperties.Child(NsA, "defRPr"), scheme, colorMap);
            var explicitRuns = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode run in paragraph.Children(NsA, "r"))
                if (!string.IsNullOrEmpty(run.Child(NsA, "t").InnerText)) explicitRuns.Add(run);
            if (explicitRuns.Count == 0) current = ApplyNativeText(current, paragraph.Child(NsA, "endParaRPr"), scheme, colorMap);
            foreach (OfficeXmlNode run in explicitRuns) {
                NativeText runText = ApplyNativeText(current, run.Child(NsA, "rPr"), scheme, colorMap);
                if (selected.HasValue && !selected.Value.SameAs(runText)) throw new NotSupportedException("Mixed chart text defaults cannot be projected.");
                selected = runText;
            }
            if (explicitRuns.Count == 0) {
                if (selected.HasValue && !selected.Value.SameAs(current)) throw new NotSupportedException("Mixed chart text defaults cannot be projected.");
                selected = current;
            }
        }
        return selected ?? inherited;
    }

    private static Dictionary<string, OfficeXmlNode> ReadListLevels(OfficeXmlNode text) {
        var levels = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
        foreach (OfficeXmlNode child in text.Child(NsA, "lstStyle").Children()) {
            if (levels.ContainsKey(child.LocalName))
                throw new NotSupportedException("Duplicate chart text list levels cannot be projected.");
            levels.Add(child.LocalName, child);
        }
        return levels;
    }

    internal static NativeText ReadUniformNativeText(OfficeXmlNode chart, IEnumerable<OfficeXmlNode> owners, OfficeXmlNode scheme, bool allowMultiline = false) {
        IOfficeChartPart? chartPart = ChartPartOf(chart);
        OfficeXmlNode colorMap = chartPart != null
            ? OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart) : default;
        NativeText inherited = ReadTextPropertyDefaults(default, chart.Parent.Child(NsC, "txPr"), scheme, colorMap);
        NativeText? selected = null;
        OfficeXmlNode first = default;
        foreach (OfficeXmlNode owner in owners) {
            NativeText current = owner.Is(NsC, "title") ? ReadTitleText(chart, owner, scheme, allowMultiline) :
                ReadNativeText(owner, scheme, colorMap, inherited, allowMultiline);
            if (!selected.HasValue) {
                selected = current;
                first = owner;
            } else if (!selected.Value.SameAs(current)) {
                // Titles that store the same formatting can still look different, because Office fills in the rest by how they were made.
                if (!owner.Is(NsC, "title") || !ReadNativeText(first, scheme, colorMap, inherited, allowMultiline)
                        .SameAs(ReadNativeText(owner, scheme, colorMap, inherited, allowMultiline)))
                    throw new NotSupportedException("Independent chart text formatting cannot be projected by the shared text role.");
                OfficeOpenXmlChartFidelityScope.Record("All axis titles use the automatic font, size and weight of the first one.");
            }
        }
        return selected ?? default;
    }

    /// <summary>Reads the text of a data table, for which Office uses the first paragraph and ignores the list style.</summary>
    internal static NativeText ReadTableText(OfficeXmlNode table, OfficeXmlNode scheme) {
        OfficeXmlNode text = table.Child(NsC, "txPr");
        if (text.IsNone) return default;
        QualifyTextLayout(text, ignoreListStyle: true);
        IOfficeChartPart? chartPart = ChartPartOf(table.Parent.Parent);
        return ApplyNativeText(default, text.Child(NsA, "p").Child(NsA, "pPr").Child(NsA, "defRPr"), scheme,
            chartPart != null ? OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart) : default);
    }

    private static void QualifyTextLayout(OfficeXmlNode text, bool allowMultiline = false, bool ignoreListStyle = false) {
        if (!allowMultiline && text.Is(NsC, "rich") && (text.Children(NsA, "p").Count > 1 || !text.FirstDescendant(NsA, "br").IsNone))
            throw new NotSupportedException("Multiline native chart text cannot be projected.");
        OfficeXmlNode body = text.Child(NsA, "bodyPr");
        if (!body.IsNone && (body.Attributes().Any(attribute => !IsNeutralTextBodyAttribute(attribute, text)) ||
                body.Children().ToList().Any(child => !(child.NamespaceId == NsA && child.LocalName is "noAutofit" or "spAutoFit"))))
            throw new NotSupportedException("The native chart text body layout cannot be projected.");
        foreach (OfficeXmlNode paragraphProperties in text.DescendantsWhere(element => element.Is(NsA, "pPr") ||
            !ignoreListStyle && element.Parent.Is(NsA, "lstStyle"))) {
            if (paragraphProperties.Attributes().Any(attribute => attribute.LocalName != "lvl") ||
                paragraphProperties.Children().ToList().Any(child => !child.Is(NsA, "defRPr")))
                throw new NotSupportedException("The native chart paragraph layout cannot be projected.");
        }
    }

    // Office writes these body settings on every chart title and label. For single-line,
    // centred, unrotated text they leave the shared layout unchanged. Office writes the
    // -60000000 sentinel for automatic axis-label rotation and a quarter turn on the title of a
    // vertical axis, which is how the shared renderer draws both.
    private static bool IsNeutralTextBodyAttribute(OfficeXmlAttribute attribute, OfficeXmlNode text) => attribute.LocalName switch {
        // The unit of an axis is turned as it says, which its reader looks up.
        "rot" or "vert" when !text.Ancestor(NsC, "dispUnitsLbl").IsNone => true,
        "rot" => attribute.Value is "0" or "-60000000" || attribute.Value == "-5400000" && IsVerticalAxisTitle(text),
        "vert" => attribute.Value == "horz",
        "wrap" => attribute.Value == "square" || attribute.Value == "none",
        "anchor" => attribute.Value == "ctr",
        "anchorCtr" or "spcFirstLastPara" or "vertOverflow" or "horzOverflow" => true,
        "lIns" or "tIns" or "rIns" or "bIns" => int.TryParse(attribute.Value, System.Globalization.NumberStyles.Integer,
            System.Globalization.CultureInfo.InvariantCulture, out int inset) && inset >= 0 && inset <= 91440,
        _ => false
    };

    private static bool IsVerticalAxisTitle(OfficeXmlNode text) {
        OfficeXmlNode axis = text.Ancestor(NsC, "title").Parent;
        string? position = axis.ChildVal(NsC, "axPos");
        return axis.NamespaceId == NsC && (axis.LocalName == "serAx" || axis.LocalName is "valAx" or "catAx" or "dateAx" &&
            (position == "l" || position == "r"));
    }

    private static NativeText ApplyNativeText(NativeText inherited, OfficeXmlNode properties, OfficeXmlNode scheme, OfficeXmlNode colorMap) {
        if (properties.IsNone) return inherited;
        double? size = inherited.Size;
        OfficeFontStyle? style = inherited.Style;
        OfficeColor? color = inherited.Color;
        string? family = inherited.Family;
        string? latinTypeface = properties.Child(NsA, "latin").Attribute("typeface");
        if (latinTypeface != null) {
            family = ResolveNativeTypeface(latinTypeface, scheme);
        }
        foreach (OfficeXmlAttribute attribute in properties.Attributes()) {
            if (attribute.LocalName == "sz") {
                if (!int.TryParse(attribute.Value, out int hundredths) || hundredths <= 0)
                    throw new NotSupportedException("The chart text size cannot be projected.");
                size = hundredths / 100d;
            } else if (attribute.LocalName is "b" or "i") {
                OfficeFontStyle flag = attribute.LocalName == "b" ? OfficeFontStyle.Bold : OfficeFontStyle.Italic;
                style = attribute.Value is "1" or "true" ? (style ?? OfficeFontStyle.Regular) | flag : (style ?? OfficeFontStyle.Regular) & ~flag;
            } else if (attribute.LocalName == "u") {
                if (attribute.Value is not "none" and not "sng") throw new NotSupportedException("The chart text underline cannot be projected.");
                style = attribute.Value == "sng" ? (style ?? OfficeFontStyle.Regular) | OfficeFontStyle.Underline : (style ?? OfficeFontStyle.Regular) & ~OfficeFontStyle.Underline;
            } else if (attribute.LocalName == "strike") {
                if (attribute.Value is not "noStrike" and not "sngStrike") throw new NotSupportedException("The chart text strike cannot be projected.");
                style = attribute.Value == "sngStrike" ? (style ?? OfficeFontStyle.Regular) | OfficeFontStyle.Strikethrough : (style ?? OfficeFontStyle.Regular) & ~OfficeFontStyle.Strikethrough;
            } else if (attribute.LocalName == "spc" && attribute.Value is "-1" or "0") {
                // Some producers serialize this visually negligible default on every chart run.
            } else if (attribute.LocalName == "baseline" && attribute.Value == "0" ||
                attribute.LocalName == "kern" && int.TryParse(attribute.Value, out int kerning) && kerning >= 0) {
                // Office writes no superscript and its kerning threshold on every chart run.
            } else if (attribute.LocalName is not "lang" and not "altLang" and not "dirty" and not "smtClean" and not "smtId" and not "err") {
                throw new NotSupportedException("The chart text attributes cannot be projected.");
            }
        }
        foreach (OfficeXmlNode child in properties.Children()) {
            bool drawing = child.NamespaceId == NsA;
            if (drawing && child.LocalName == "solidFill") {
                if (OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(child))
                    throw new NotSupportedException("The chart text colour transforms cannot be projected.");
                color = OfficeOpenXmlThemeColorResolver.ResolveColor(child, scheme, colorMap: colorMap) ?? throw new NotSupportedException("The chart text colour cannot be resolved.");
            } else if (drawing && child.LocalName is "uFill" or "uFillTx" or "uLn" or "uLnTx" && !ReadTextUse(properties).Underline) {
                // The paint of an underline that no text has.
            } else if (drawing && child.LocalName is "ea" or "cs") {
                string? scriptTypeface = child.Attribute("typeface");
                // Office pairs +mn-lt with +mn-ea and +mn-cs (and +mj-lt with +mj-ea and +mj-cs). The
                // script slots only apply to East Asian and complex-script runs of the same theme group.
                if (IsSameTypeface(latinTypeface, scriptTypeface)) continue;
                // They have no effect on a chart without such text.
                if (latinTypeface != null && !ReadTextUse(properties).Scripts) continue;
                if (string.IsNullOrWhiteSpace(latinTypeface) ||
                    !string.Equals(family, ResolveNativeTypeface(scriptTypeface, scheme), StringComparison.OrdinalIgnoreCase))
                    throw new NotSupportedException("Different chart text script typefaces cannot be projected by one font family.");
            } else if (!(drawing && child.LocalName is "latin" or "ea" or "cs"))
                throw new NotSupportedException("The chart text appearance cannot be projected.");
        }
        return new NativeText(size, style, color, family);
    }

    /// <summary>Whether a run property has no effect: the paint of an underline that no text of the chart has, or the typeface of a
    /// script that no text of the chart uses.</summary>
    internal static bool IsUnusedTextPaint(OfficeXmlNode properties, OfficeXmlNode child) => child.NamespaceId == NsA && child.LocalName switch {
        "uFill" or "uFillTx" or "uLn" or "uLnTx" => !ReadTextUse(properties).Underline,
        "ea" or "cs" => IsSameTypeface(properties.Child(NsA, "latin").Attribute("typeface"), child.Attribute("typeface")) || !ReadTextUse(properties).Scripts,
        _ => false
    };

    // Whether any text of the chart is underlined, and whether it shows characters from the scripts that have typefaces of their own.
    // Runs inherit from each other, so both hold for the whole chart. Every run may ask, so the chart is searched once until it is edited.
    private static (bool Underline, bool Scripts) ReadTextUse(OfficeXmlNode properties) {
        OfficeXmlNode chart = properties.Ancestor(NsC, "chartSpace");
        if (chart.Tree is not { } tree) return (true, true);
        TextUseSearch search = TextUses.GetOrCreateValue(tree);
        if (search.Result is { } known && known.Item1 == tree.Version) return (known.Item2, known.Item3);
        bool underline = chart.DescendantsWhere(node => node.NamespaceId == NsA && node.Attribute("u") is not (null or "none"), limit: 1).Count > 0;
        // Number formats add text of their own to the labels.
        bool scripts = chart.DescendantsWhere(node =>
            (node.Is(NsA, "t") || node.Is(NsC, "v") || node.Is(NsC, "formatCode") || node.Is(NsC, "separator")) && HasScriptCharacter(node.InnerText) ||
            node.Is(NsC, "numFmt") && HasScriptCharacter(node.Attribute("formatCode") ?? string.Empty), limit: 1).Count > 0;
        search.Result = Tuple.Create(tree.Version, underline, scripts);
        return (underline, scripts);
    }

    internal static bool HasScriptCharacter(string text) =>
        text.Any(character => character >= '\u0590' && character is not (>= '\u1E00' and <= '\u218F'));

    private static readonly ConditionalWeakTable<OfficeXmlTree, TextUseSearch> TextUses = new();

    private sealed class TextUseSearch {
        // The version of the tree and the answers, replaced together because charts may be read on several threads.
        internal volatile Tuple<int, bool, bool>? Result;
    }

    internal static bool IsSameTypeface(string? latinTypeface, string? scriptTypeface) =>
        !string.IsNullOrWhiteSpace(latinTypeface) && string.Equals(latinTypeface, scriptTypeface, StringComparison.OrdinalIgnoreCase) ||
        IsSameThemeFontGroup(latinTypeface, scriptTypeface);

    private static bool IsSameThemeFontGroup(string? latinTypeface, string? scriptTypeface) =>
        latinTypeface is "+mn-lt" && scriptTypeface is "+mn-ea" or "+mn-cs" ||
        latinTypeface is "+mj-lt" && scriptTypeface is "+mj-ea" or "+mj-cs";

    private static string ResolveNativeTypeface(string? typeface, OfficeXmlNode scheme) {
        if (string.IsNullOrWhiteSpace(typeface))
            throw new NotSupportedException("The chart text typeface cannot be projected.");
        if (!typeface!.StartsWith("+", StringComparison.Ordinal)) return typeface;
        OfficeXmlNode fonts = scheme.Parent.Child(NsA, "fontScheme");
        string? resolved = typeface switch {
            "+mj-lt" => SchemeTypeface(fonts, "majorFont"),
            "+mn-lt" => SchemeTypeface(fonts, "minorFont"),
            _ => null
        };
        return !string.IsNullOrWhiteSpace(resolved) ? resolved! :
            throw new NotSupportedException("The chart text typeface cannot be projected without a resolved font scheme.");
    }
}
