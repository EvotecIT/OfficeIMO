using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private const int DrawingNamespace = OfficeXmlNamespaces.DrawingML;
    private const int PresentationNamespace = OfficeXmlNamespaces.PresentationML;

    // Adapt the table-region cascade to the run-property cascade used by the PDF writer.
    private static IReadOnlyList<OfficeXmlNode> CreateTableTextDefaults(
        PptCore.PowerPointTable table, int row, int column) {
        var defaults = new List<OfficeXmlNode>();
        OfficeXmlNode tableStyle = PptCore.PowerPointSlideImageRenderer.ResolveTableStyleElement(table);
        foreach (OfficeXmlNode style in PptCore.PowerPointSlideImageRenderer.ResolveTableCellTextStyleElements(table, row, column, tableStyle)) {
            OfficeXmlNode properties = OfficeXmlNode.None.CreateElement(DrawingNamespace, "defRPr");
            if (style.Attribute("b") is { Length: > 0 } bold && bold != "def")
                properties.SetBooleanAttribute("b", bold is "on" or "true" or "1");
            if (style.Attribute("i") is { Length: > 0 } italic && italic != "def")
                properties.SetBooleanAttribute("i", italic is "on" or "true" or "1");

            foreach (OfficeXmlNode child in style.Children()) {
                if (child.NamespaceId != DrawingNamespace ||
                    child.LocalName is not ("srgbClr" or "scrgbClr" or "schemeClr" or "sysClr" or "prstClr" or "hslClr")) continue;
                // Appending across trees copies the child into the new properties tree.
                properties.Append(properties.CreateElement(DrawingNamespace, "solidFill")).Append(child);
                break;
            }
            string? index = style.Child(DrawingNamespace, "fontRef").Attribute("idx");
            if (index is "major" or "minor") {
                properties.Append(properties.CreateElement(DrawingNamespace, "latin"))
                    .SetAttribute("typeface", index == "major" ? "+mj-lt" : "+mn-lt");
            } else if (style.Child(DrawingNamespace, "font").Child(DrawingNamespace, "latin") is { Exists: true } latin) {
                properties.Append(latin);
            }
            defaults.Add(properties);
        }
        return defaults;
    }

    private static PdfCore.PdfTextRun CreatePdfTableCellTextRun(
        PptCore.PowerPointTableCell cell,
        OfficeXmlNode paragraph,
        OfficeXmlNode directProperties,
        string text,
        string? fallbackFontFamily,
        int slideNumber,
        PowerPointPdfExportOptions options,
        IReadOnlyList<OfficeXmlNode>? tableDefaults = null,
        double? fallbackFontSize = null,
        bool displayCase = true) {
        IReadOnlyList<OfficeXmlNode> sources = ResolveTableTextPropertySources(cell, paragraph, directProperties, tableDefaults);
        int? characterSpacing = sources.Select(source => source.Int32Attribute("spc")).FirstOrDefault(value => value.HasValue);
        if (!string.IsNullOrEmpty(text) && characterSpacing.GetValueOrDefault() != 0)
            AddWarning(options, slideNumber, "character-spacing-approximation",
                "PDF table text uses default character spacing; explicit spacing is retained in the presentation.");
        string? fontFamily = ReadRunFontName(cell, sources) ?? fallbackFontFamily;
        string? underline = sources.Select(source => source.Attribute("u")).FirstOrDefault(value => value != null);
        string? strike = sources.Select(source => source.Attribute("strike")).FirstOrDefault(value => value != null);
        int? baseline = sources
            .Select(source => source.Int32Attribute("baseline"))
            .FirstOrDefault(value => value.HasValue);
        string? capitalization = sources.Select(source => source.Attribute("cap")).FirstOrDefault(value => value != null);
        string? language = sources
            .Select(source => source.Attribute("lang"))
            .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
        if (displayCase && capitalization is ("all" or "small")) {
            text = ApplyPowerPointDisplayCase(
                text,
                capitalization == "small"
                    ? OfficeCapitalization.SmallCaps
                    : OfficeCapitalization.AllCaps,
                language,
                options,
                slideNumber);
        }

        bool? resolvedBold = sources
            .Select(source => source.BooleanAttribute("b"))
            .FirstOrDefault(value => value.HasValue);
        bool? resolvedItalic = sources
            .Select(source => source.BooleanAttribute("i"))
            .FirstOrDefault(value => value.HasValue);

        Uri? hyperlink = PptCore.PowerPointHyperlinkResolver.Resolve(
            cell.OwnerPartRef, cell.SlidePartRef, directProperties.Child(DrawingNamespace, "hlinkClick"));
        string? destination = ResolveSlideLinkDestination(hyperlink, slideNumber, options, "table text run");

        return new PdfCore.PdfTextRun(
            text,
            bold: resolvedBold ?? false,
            underline: underline is not null and not "none",
            color: ReadRunColor(cell, sources),
            backgroundColor: ReadRunColor(cell, sources, "highlight"),
            italic: resolvedItalic ?? false,
            strikethrough: strike is "sngStrike" or "dblStrike",
            fontSize: ((double?)(ReadRunFontSize(sources) ?? fallbackFontSize) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null),
            standardFont: MapFont(fontFamily),
            linkUri: hyperlink is { IsAbsoluteUri: true } ? hyperlink.AbsoluteUri : null,
            linkDestinationName: destination,
            baseline: MapPowerPointBaseline(baseline.HasValue ? baseline.Value / 1000D : (double?)null, options, slideNumber),
            fontFamily: fontFamily,
            underlineStyle: MapPowerPointUnderline(underline),
            strikethroughStyle: strike == "dblStrike"
                ? OfficeIMO.OfficeTextDecorationStyle.Double
                : strike == "sngStrike"
                    ? OfficeIMO.OfficeTextDecorationStyle.Single
                    : OfficeIMO.OfficeTextDecorationStyle.None);
    }

    private static IReadOnlyList<OfficeXmlNode> ResolveTableTextPropertySources(
        PptCore.PowerPointTableCell cell,
        OfficeXmlNode paragraph,
        OfficeXmlNode directProperties,
        IReadOnlyList<OfficeXmlNode>? tableDefaults = null) {
        var sources = new List<OfficeXmlNode>();
        if (directProperties.Exists) sources.Add(directProperties);

        OfficeXmlNode paragraphProperties = paragraph.Child(DrawingNamespace, "pPr");
        OfficeXmlNode paragraphDefaults = paragraphProperties.Child(DrawingNamespace, "defRPr");
        if (paragraphDefaults.Exists) sources.Add(paragraphDefaults);

        int level = paragraphProperties.Int32Attribute("lvl") ?? 0;
        sources.AddRange(FindDefaultRunProperties(paragraph.Parent.Child(DrawingNamespace, "lstStyle"), level));
        if (tableDefaults != null) sources.AddRange(tableDefaults);

        PptCore.OpenXml.PowerPointPartRef part = cell.SlidePartRef.IsNone ? cell.OwnerPartRef : cell.SlidePartRef;
        PptCore.OpenXml.PowerPointPartRef master = PptCore.PowerPointThemeScope.For(part).Master;
        sources.AddRange(FindDefaultRunProperties(master.Root.Child(PresentationNamespace, "txStyles").Child(PresentationNamespace, "otherStyle"), level));
        OfficeXmlNode presentation = (cell.SlidePartRef.IsNone ? master : cell.SlidePartRef).Document?.PresentationPartRef.Root ?? default;
        sources.AddRange(FindDefaultRunProperties(presentation.Child(PresentationNamespace, "defaultTextStyle"), level));
        return sources;
    }

    private static IEnumerable<OfficeXmlNode> FindDefaultRunProperties(OfficeXmlNode container, int level) {
        if (level is >= 0 and < 9) {
            OfficeXmlNode levelDefaults = container.Child(DrawingNamespace, "lvl" + (level + 1) + "pPr").Child(DrawingNamespace, "defRPr");
            if (levelDefaults.Exists) yield return levelDefaults;
        }
        OfficeXmlNode fallback = container.Child(DrawingNamespace, "defPPr").Child(DrawingNamespace, "defRPr");
        if (fallback.Exists) yield return fallback;
    }

    private static global::OfficeIMO.OfficeColor? ReadRunColor(
        PptCore.PowerPointTableCell cell, IEnumerable<OfficeXmlNode> sources, string element = "solidFill") {
        PptCore.PowerPointThemeScope scope = PptCore.PowerPointThemeScope.For(cell.SlidePartRef.IsNone ? cell.OwnerPartRef : cell.SlidePartRef);
        foreach (OfficeXmlNode source in sources) {
            OfficeXmlNode fill = source.Child(DrawingNamespace, element);
            if (fill.IsNone) continue;
            string? slot = fill.Child(DrawingNamespace, "schemeClr").Attribute("val");
            OfficeXmlNode colorMap = slot is "bg1" or "tx1" or "bg2" or "tx2" or "accent1" or "accent2" or
                "accent3" or "accent4" or "accent5" or "accent6" or "hlink" or "folHlink"
                ? scope.ColorMap : default;
            OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(fill, scope.ColorScheme, colorMap: colorMap);
            return color is { A: > 0 } ? color : null;
        }
        return null;
    }

    private static double? ReadRunFontSize(IEnumerable<OfficeXmlNode> sources) {
        foreach (OfficeXmlNode source in sources) {
            int? size = source.Int32Attribute("sz");
            if (size > 0) return size.Value / 100D;
        }
        return null;
    }

    private static string? ReadRunFontName(
        PptCore.PowerPointTableCell cell,
        IEnumerable<OfficeXmlNode> sources) {
        foreach (OfficeXmlNode source in sources) {
            string? font = ReadRunFontName(source);
            if (string.IsNullOrWhiteSpace(font)) continue;
            if (font!.StartsWith("+mj-", StringComparison.OrdinalIgnoreCase)) {
                return PptCore.PowerPointEffectiveRunStyleResolver.ResolveLatinThemeFontName(cell.SlidePartRef.IsNone ? cell.OwnerPartRef : cell.SlidePartRef, major: true);
            }
            if (font.StartsWith("+mn-", StringComparison.OrdinalIgnoreCase)) {
                return PptCore.PowerPointEffectiveRunStyleResolver.ResolveLatinThemeFontName(cell.SlidePartRef.IsNone ? cell.OwnerPartRef : cell.SlidePartRef);
            }
            return font;
        }
        return null;
    }

    private static string? ResolveTableDefaultFontFamily(PptCore.PowerPointTable table) =>
        PptCore.PowerPointEffectiveRunStyleResolver.ResolveLatinThemeFontName(table.OwnerSlide?.PartRef ?? table.OwnerPartRef);

    private static string? ReadRunFontName(OfficeXmlNode properties) =>
        properties.Child(DrawingNamespace, "latin").Attribute("typeface");
}
