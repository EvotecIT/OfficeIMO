using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Resolves chart typefaces through the native text inheritance and owner theme.</summary>
internal sealed partial class OfficeOpenXmlChartTextReader {
    private readonly OfficeXmlNode _scheme;
    internal OfficeOpenXmlChartTextReader(OfficeXmlNode scheme) => _scheme = scheme;

    internal static bool HasUncachedFormulaTitle(OfficeXmlNode chart) =>
        chart.ContentDescendants(NsC, "title").Any(title => title.Child(NsC, "tx").Child(NsC, "strRef") is { IsNone: false } reference &&
            !reference.Child(NsC, "f").IsNone && string.IsNullOrWhiteSpace(reference.Child(NsC, "strCache").InnerText));

        internal bool TryReadSharedTextStyle(OfficeXmlNode chart,
            out OfficeChartStyle? style) {
            string? chartDefaultTypeface = ReadChartDefaultTypeface(chart);
            List<OfficeXmlNode> bodyTextAreas = chart.DescendantsWhere(IsRelevantBodyTextArea);
            // The labels of the value axes have a font of their own.
            OfficeXmlNode secondary = OfficeOpenXmlChartSecondaryAxis.Resolve(chart.Child(NsC, "plotArea"));
            OfficeXmlNode value = OfficeOpenXmlChartSecondaryAxis.ResolveOwnText(chart.Child(NsC, "plotArea"));
            // A deleted axis shows no text.
            bodyTextAreas.RemoveAll(area => !secondary.IsNone && area == secondary || !value.IsNone && area == value || IsAxis(area) && OfficeOpenXmlChartSecondaryAxis.IsDeleted(area));
            string?[] bodyFonts = bodyTextAreas
                .Select(textArea => ReadBodyTypeface(textArea,
                    chartDefaultTypeface))
                .ToArray();
            if (bodyFonts.Length > 0
                && (bodyFonts.Any(string.IsNullOrWhiteSpace)
                    || bodyFonts.Distinct(StringComparer.OrdinalIgnoreCase)
                        .Count() != 1)) {
                style = null;
                return false;
            }
            string? bodyFont = bodyFonts.Length == 0
                ? null
                : bodyFonts[0];
            OfficeXmlNode title = chart.Child(NsC, "title");
            string? titleFont = ReadTitleTypeface(title,
                chartDefaultTypeface);
            if (!title.IsNone
                && HasText(title)
                && string.IsNullOrWhiteSpace(titleFont)) {
                style = null;
                return false;
            }
            if (!TryReadAxisTitleTypeface(chart, chartDefaultTypeface,
                    out _)) {
                style = null;
                return false;
            }
            style = bodyFont == null && titleFont == null
                ? null
                : new OfficeChartStyle() {
                    FontFamily = bodyFont,
                    TitleFontFamily = titleFont
                };
            return true;
        }

        internal static string? ReadChartDefaultTypeface(OfficeXmlNode chart) =>
            chart.Parent.Child(NsC, "txPr")
                .ContentDescendants(NsA, "latin")
                .Select(font => font.Attribute("typeface"))
                .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));

        internal bool TryReadAxisTitleTypeface(OfficeXmlNode chart,
            string? chartDefaultTypeface, out string? axisTitleFont) {
            OfficeXmlNode plotArea = chart.Child(NsC, "plotArea");
            var titles = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode axis in plotArea.Children()) {
                if (!IsAxis(axis) || axis.LocalName == "serAx" && OfficeOpenXmlChartSecondaryAxis.IsDeleted(axis)) continue;
                OfficeXmlNode title = axis.Child(NsC, "title");
                if (title.IsNone) continue;
                if (HasText(title) ||
                    title.Child(NsC, "tx").Child(NsC, "strRef").Child(NsC, "strCache")
                        .ContentDescendants(NsC, "pt").Any(point => !string.IsNullOrEmpty(point.Child(NsC, "v").InnerText)))
                    titles.Add(title);
            }
            string?[] fonts = titles.Select(title =>
                    ReadTitleTypeface(title, chartDefaultTypeface))
                .ToArray();
            if (fonts.Any(string.IsNullOrWhiteSpace)) {
                axisTitleFont = null;
                return false;
            }
            string[] distinct = fonts.Select(font => font!)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            // Titles that only differ in the font of parts that name none share the one of the first.
            bool shared = distinct.Length <= 1 || SubstituteTypefaces(chartDefaultTypeface).Any(substitute =>
                titles.Select(title => ReadTitleTypeface(title, chartDefaultTypeface, substitute)).ToArray() is { } substituted &&
                !string.IsNullOrWhiteSpace(substituted[0]) && substituted.Distinct(StringComparer.OrdinalIgnoreCase).Count() == 1);
            axisTitleFont = shared ? distinct.FirstOrDefault() : null;
            return shared;
        }

        private static bool IsAxis(OfficeXmlNode element) =>
            element.NamespaceId == NsC && element.LocalName is "catAx" or "dateAx" or "valAx" or "serAx";

        // Whether any a:t below the element holds text.
        private static bool HasText(OfficeXmlNode element) =>
            element.ContentDescendants(NsA, "t").Any(text => !string.IsNullOrEmpty(text.InnerText));

        private string? ReadBodyTypeface(
            OfficeXmlNode textArea, string? chartDefaultTypeface) {
            string?[] typefaces = textArea.ContentDescendants(NsC, "txPr")
                .Where(properties => properties.Ancestor(NsC, "title").IsNone)
                .SelectMany(properties => properties.ContentDescendants(NsA, "latin"))
                .Select(font => font.Attribute("typeface"))
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .ToArray();
            if (typefaces.Length == 0) {
                return ResolveChartTypeface(chartDefaultTypeface);
            }
            string?[] resolved = typefaces.Select(value =>
                    ResolveChartTypeface(value))
                .ToArray();
            if (resolved.Any(string.IsNullOrWhiteSpace)) return null;
            string[] explicitFonts = resolved.Select(value => value!)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            return explicitFonts.Length == 1 ? explicitFonts[0] : null;
        }

        // The fonts that parts of a title without one are compared with when Office's own choice makes the parts differ:
        // that of the chart, or else the two of the theme. The text reader reports the difference.
        private static string[] SubstituteTypefaces(string? chartDefaultTypeface) =>
            string.IsNullOrWhiteSpace(chartDefaultTypeface) ? new[] { "+mn-lt", "+mj-lt" } : new[] { chartDefaultTypeface! };

        private string? ReadTitleTypeface(OfficeXmlNode title,
            string? chartDefaultTypeface, string? substitute = null) {
            if (title.IsNone) return null;
            // A typed title without paragraph defaults follows its own text properties, but not those of the chart.
            string? defaultTypeface = title.Children(NsC, "txPr").ToList()
                .SelectMany(properties => properties.ContentDescendants(NsA, "latin"))
                .Select(font => font.Attribute("typeface"))
                .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value))
                ?? substitute ?? (IsPlainTitle(title) ? OfficeOpenXmlChartAutomaticFrame.PlainTitleFont : chartDefaultTypeface);
            OfficeXmlNode[] textRuns = title.ContentDescendants(NsC, "rich")
                .SelectMany(richText => richText.DescendantsWhere(element =>
                    element.NamespaceId == NsA && element.LocalName is "r" or "fld"))
                .Where(run => !string.IsNullOrEmpty(run.Child(NsA, "t").InnerText))
                .ToArray();
            if (textRuns.Length == 0) {
                return ResolveChartTypeface(defaultTypeface);
            }

            string?[] resolvedFonts = textRuns.Select(run =>
                    ResolveChartTypeface(ReadTitleRunTypeface(run)
                            ?? defaultTypeface))
                .ToArray();
            if (resolvedFonts.Any(string.IsNullOrWhiteSpace)) {
                return null;
            }
            string[] explicitFonts = resolvedFonts.Select(value => value!)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (explicitFonts.Length == 1) return explicitFonts[0];
            return substitute != null ? null : SubstituteTypefaces(chartDefaultTypeface)
                .Select(font => ReadTitleTypeface(title, chartDefaultTypeface, font)).FirstOrDefault(font => font != null);
        }

        private string? ResolveChartTypeface(string? typeface) {
            if (!string.IsNullOrWhiteSpace(typeface)
                && !IsThemeFontToken(typeface)) {
                return typeface;
            }
            OfficeXmlNode scheme = _scheme;
            if (scheme.IsNone) return null;
            if (string.IsNullOrWhiteSpace(typeface)) {
                return SchemeTypeface(scheme, "minorFont");
            }
            if (typeface!.StartsWith("+mj-", StringComparison.OrdinalIgnoreCase)) {
                return SchemeTypeface(scheme, "majorFont");
            }
            if (typeface.StartsWith("+mn-", StringComparison.OrdinalIgnoreCase)) {
                return SchemeTypeface(scheme, "minorFont");
            }
            return null;
        }

        // The Latin typeface of a font scheme's major or minor font.
        internal static string? SchemeTypeface(OfficeXmlNode fontScheme, string font) =>
            fontScheme.Child(NsA, font).Child(NsA, "latin").Attribute("typeface");

        private static string? ReadTitleRunTypeface(OfficeXmlNode run) {
            string? runTypeface = run.Child(NsA, "rPr")
                .Child(NsA, "latin").Attribute("typeface");
            if (!string.IsNullOrWhiteSpace(runTypeface)) return runTypeface;
            OfficeXmlNode paragraph = run.Ancestor(NsA, "p");
            OfficeXmlNode paragraphProperties = paragraph.Child(NsA, "pPr");
            string? paragraphTypeface = paragraphProperties
                .Child(NsA, "defRPr")
                .Child(NsA, "latin").Attribute("typeface");
            if (!string.IsNullOrWhiteSpace(paragraphTypeface)) {
                return paragraphTypeface;
            }

            int level = paragraphProperties.IntAttr("lvl") ?? 0;
            OfficeXmlNode listStyle = run.Ancestor(NsC, "rich").Child(NsA, "lstStyle");
            string levelName = $"lvl{level + 1}pPr";
            OfficeXmlNode levelProperties = default;
            foreach (OfficeXmlNode element in listStyle.Children()) {
                if (string.Equals(element.LocalName, levelName, StringComparison.Ordinal)) {
                    levelProperties = element;
                    break;
                }
            }
            return levelProperties.Child(NsA, "defRPr")
                .Child(NsA, "latin").Attribute("typeface");
        }

        private static bool IsRelevantBodyTextArea(OfficeXmlNode element) {
            if (element.NamespaceId == NsC && element.LocalName is "legend" or "catAx" or "valAx"
                or "dateAx" or "serAx" or "dispUnitsLbl"
                or "dTable" or "trendlineLbl") {
                return true;
            }
            // Data labels have their own layout font and may legitimately differ
            // from the legend and axes without changing the shared body font.
            return false;
        }

        private static bool IsThemeFontToken(string? typeface) =>
            !string.IsNullOrEmpty(typeface)
            && typeface![0] == '+';
}
