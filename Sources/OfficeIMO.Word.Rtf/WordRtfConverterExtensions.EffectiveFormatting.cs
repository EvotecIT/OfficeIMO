using System.Globalization;

namespace OfficeIMO.Word.Rtf;

/// <content>Writes formatting that Word takes from styles, table styles and document defaults where RTF styles cannot hold it.</content>
public static partial class WordRtfConverterExtensions {
    /// <summary>The first of the property containers, nearest first, that sets this property, or none.</summary>
    private static OfficeXmlNode First(IEnumerable<OfficeXmlNode> sources, string name) {
        foreach (OfficeXmlNode properties in sources) {
            OfficeXmlNode child = properties.ModelChild(name);
            if (child.Exists) return child;
        }
        return default;
    }

    /// <summary>The nearest value of one attribute, such as the space after a paragraph. Later names are equivalents of the first.</summary>
    private static string? FirstAttribute(IEnumerable<OfficeXmlNode> sources, string name, params string[] attributes) {
        foreach (OfficeXmlNode properties in sources) {
            OfficeXmlNode child = properties.ModelChild(name);
            if (child.IsNone) continue;
            foreach (string attribute in attributes) if (child.WAttr(attribute) is { } value) return value;
        }
        return null;
    }

    private static IEnumerable<OfficeXmlNode> StyleProperties(WordDocument document, string? styleId, string kind, string properties) =>
        WordRunFormatting.GetStyleChain(WordRunFormatting.GetStylesRoot(document), styleId, kind)
            .Select(style => style.ModelChild(properties)).Where(node => node.Exists);

    private static void CopyInheritedRunFormatting(WordParagraph source, RtfRun destination, RtfDocument document) {
        WordDocument word = source._document;
        OfficeXmlNode direct = source.ScopedRunPropertiesNode();
        List<OfficeXmlNode> character = string.IsNullOrEmpty(source.CharacterStyleId) ? new() : StyleProperties(word, source.CharacterStyleId, "character", "rPr").ToList();
        List<OfficeXmlNode> paragraph = StyleProperties(word, WordRunFormatting.GetParagraphStyleId(source), "paragraph", "rPr").ToList();
        List<OfficeXmlNode> table = WordRunFormatting.EnumerateTableRunPropertySources(source.ParagraphNode, WordRunFormatting.GetStylesRoot(word)).ToList();
        List<OfficeXmlNode> styles = character.Concat(paragraph).ToList();
        List<OfficeXmlNode> all = new[] { direct }.Concat(styles).Concat(table).Append(WordRunFormatting.GetDocumentDefaultRunProperties(source)).ToList();
        WordEffectiveFormatting? resolved = null;

        // An RTF style has no place for these, so each run states them.
        if (IsInherited("strike") || IsInherited("dstrike")) destination.StrikethroughStyle = Effective().StrikethroughStyle;
        if (IsInherited("caps") || IsInherited("smallCaps")) {
            destination.CapsStyle = Effective().Capitalization switch {
                OfficeCapitalization.AllCaps => RtfCapsStyle.Caps,
                OfficeCapitalization.SmallCaps => RtfCapsStyle.SmallCaps,
                _ => RtfCapsStyle.None
            };
        }
        if (IsInherited("outline")) destination.Outline = First(all, "outline").IsOn();
        if (IsInherited("shadow")) destination.Shadow = First(all, "shadow").IsOn();
        if (IsInherited("emboss")) destination.Emboss = First(all, "emboss").IsOn();
        if (IsInherited("imprint")) destination.Imprint = First(all, "imprint").IsOn();
        if (IsInherited("spacing")) destination.CharacterSpacingTwips = NonZero(ParseInt(First(all, "spacing").WVal()));
        if (IsInherited("position")) destination.CharacterOffsetHalfPoints = NonZero(ParseInt(First(all, "position").WVal()));
        if (IsInherited("w") && ParseInt(First(all, "w").WVal()) is int scale && scale != 100) destination.CharacterScalePercent = scale;
        if (IsInherited("vertAlign")) {
            destination.VerticalPosition = First(all, "vertAlign").WVal() switch {
                "superscript" => RtfVerticalPosition.Superscript,
                "subscript" => RtfVerticalPosition.Subscript,
                _ => RtfVerticalPosition.Baseline
            };
        }
        if (WordRunFormatting.ResolveShadingFillColorHex(First(all, "shd"), word) is { } fill && TryGetColorIndex(document, fill, out int fillIndex)) {
            destination.CharacterBackgroundColorIndex = fillIndex;
        }
        OfficeXmlNode border = First(all, "bdr");
        if (border.Exists && ToRtfBorderStyle(border.WVal()) is var borderStyle and not RtfBorderStyle.None) {
            destination.CharacterBorder.Style = borderStyle;
            destination.CharacterBorder.WidthTwips = ReadBorderWidth(border);
            destination.CharacterBorder.ColorIndex = ReadBorderColor(border, word, document);
        }

        if (!destination.FontId.HasValue && (direct.ModelChild("rFonts").Exists || FromTable("rFonts")) &&
            WordEffectiveFormatting.ResolveFontFamily(all, word) is { } font && !string.IsNullOrWhiteSpace(font)) {
            destination.FontId = document.AddFont(font);
        }

        // Bold or italic in both the character style and the paragraph style cancel out in Word.
        if (NeedsToggle("b")) destination.DirectBold = Effective().Bold;
        if (NeedsToggle("i")) destination.DirectItalic = Effective().Italic;
        if (FromTable("sz") && Effective().FontSize is { } size) destination.FontSize = size;
        if (FromTable("u") && ParseUnderlineToken(First(table, "u").WVal()) is { } underline) destination.DirectUnderlineStyle = ToRtfUnderlineStyle(underline);
        if (FromTable("color")) {
            string? color = WordRunFormatting.ResolveColorHex(First(table, "color"), word);
            if (string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase)) destination.ForegroundColorIndex = 0;
            else if (TryGetColorIndex(document, color, out int colorIndex)) destination.ForegroundColorIndex = colorIndex;
        }

        WordEffectiveFormatting Effective() => resolved ??= source.EffectiveFormatting;
        bool IsInherited(string name) => direct.ModelChild(name).IsNone && all.Any(node => node.ModelChild(name).Exists);
        bool FromTable(string name) => table.Count > 0 && direct.ModelChild(name).IsNone && First(styles, name).IsNone && First(table, name).Exists;
        bool NeedsToggle(string name) => direct.ModelChild(name).IsNone &&
            (First(table, name).Exists || First(character, name).Exists && First(paragraph, name).Exists);
    }

    /// <summary>States paragraph formatting that comes from the table style, and the list indentation that wins over the paragraph style.</summary>
    private static void CopyInheritedParagraphFormatting(WordParagraph source, RtfParagraph destination, RtfDocument document) {
        WordDocument word = source._document;
        OfficeXmlNode direct = source.ParagraphPropertiesNode();
        List<OfficeXmlNode> styles = StyleProperties(word, source.StyleId, "paragraph", "pPr").ToList();
        List<OfficeXmlNode> table = WordRunFormatting.EnumerateTableRunPropertySources(source.ParagraphNode, WordRunFormatting.GetStylesRoot(word), "pPr").ToList();
        if (direct.ModelChild("framePr").Exists) CopyParagraphFrame(new[] { direct }.Concat(styles), destination.Frame);
        if (ReadToggle(direct.ModelChild("suppressOverlap")) is { } separate) destination.Frame.NoOverlap = separate;
        if (table.Count > 0) {
            List<OfficeXmlNode> own = new[] { direct }.Concat(styles).ToList();
            if (FirstAttribute(own, "spacing", "before") == null) destination.SpaceBeforeTwips ??= ParseInt(FirstAttribute(table, "spacing", "before"));
            if (FirstAttribute(own, "spacing", "after") == null) destination.SpaceAfterTwips ??= ParseInt(FirstAttribute(table, "spacing", "after"));
            if (FirstAttribute(own, "spacing", "line") == null && ParseInt(FirstAttribute(table, "spacing", "line")) is int line) {
                string? rule = FirstAttribute(table, "spacing", "lineRule");
                destination.LineSpacingTwips = ToRtfLineSpacingValue(line, rule);
                destination.LineSpacingMultiple = ToRtfLineSpacingMultiple(line, rule);
            }
            if (First(own, "jc").IsNone) destination.DirectAlignment ??= ToRtfTextAlignment(First(table, "jc").WVal());
            if (First(own, "keepNext").IsNone) destination.DirectKeepWithNext ??= ReadToggle(First(table, "keepNext"));
            if (FirstAttribute(own, "ind", "left", "start") == null) destination.LeftIndentTwips ??= ParseInt(FirstAttribute(table, "ind", "left", "start"));
            if (FirstAttribute(own, "ind", "right", "end") == null) destination.RightIndentTwips ??= ParseInt(FirstAttribute(table, "ind", "right", "end"));
        }

        // Word puts the indentation of a list level above that of the paragraph style the list was applied over.
        if (direct.ModelChild("numPr").Exists && destination.ListId is > 0 && First(styles, "ind").Exists &&
            document.ResolveListFormatting(destination)?.Level is { } level) {
            destination.LeftIndentTwips ??= level.LeftIndentTwips;
            destination.FirstLineIndentTwips ??= level.FirstLineIndentTwips;
        }
    }

    /// <summary>
    /// RTF has no cleared tab: a paragraph or style lists every stop it has. The sources run nearest first, and each one adds stops
    /// to those beneath it or clears them.
    /// </summary>
    private static List<RtfTabStop> ReadEffectiveTabStops(IEnumerable<OfficeXmlNode> sources) {
        var stops = new SortedDictionary<int, RtfTabStop>();
        foreach (OfficeXmlNode properties in sources.Reverse()) {
            foreach (OfficeXmlNode tab in properties.ModelChild("tabs").ModelChildren("tab")) {
                // The RTF model has no stops left of the margin; conversion diagnostics report them.
                if (WordXml.ParseInt32(tab.WAttr("pos")) is not int position || position < 0) continue;
                string alignment = tab.WVal() ?? "left";
                if (alignment == "clear") stops.Remove(position);
                else stops[position] = new RtfTabStop(RtfNativeUnits.FromTwips(position), ToRtfTabAlignment(alignment), ToRtfTabLeader(tab.WAttr("leader") ?? "none"));
            }
        }
        return stops.Values.ToList();
    }

    private static void CopyTabStops(WordParagraph source, RtfParagraph destination) {
        OfficeXmlNode direct = source.ParagraphPropertiesNode();
        List<OfficeXmlNode> styles = StyleProperties(source._document, source.StyleId, "paragraph", "pPr").ToList();
        bool hasDirect = direct.ModelChild("tabs").Exists;
        if (!hasDirect && First(styles, "tabs").IsNone) return;
        List<RtfTabStop> stops = ReadEffectiveTabStops(new[] { direct }.Concat(styles));
        if (stops.Count == 0) destination.ClearStyleTabStops = true;
        else if (hasDirect) destination.ReplaceTabStops(stops);
    }

    /// <summary>Writes run shading and the border around characters. A highlight Word has no name for becomes shading of the same colour.</summary>
    private static void ApplyRunPaint(RtfRun source, WordParagraph destination, RtfDocument document) {
        if (destination.RunNode().IsNone) return;
        int? background = source.CharacterBackgroundColorIndex;
        if (background is null or 0 && source.HighlightColorIndex is > 0 &&
            !TryGetWordHighlightColor(document, source.HighlightColorIndex.Value, out _)) background = source.HighlightColorIndex;
        WordShadingPattern? pattern = ToWordShadingPercent(source.CharacterShadingPatternPercent) ?? ToWordShadingPattern(source.CharacterShadingPattern);
        if (background is > 0 || pattern.HasValue) {
            WriteShading(GetOrAddRunProperties(destination), WRPrView.Order, document, background, source.CharacterShadingForegroundColorIndex, pattern);
        }
        if (source.CharacterBorder.Style != RtfBorderStyle.None) {
            WriteBorder(WordXmlEdits.ReplaceChild(GetOrAddRunProperties(destination), "bdr", WRPrView.Order),
                source.CharacterBorder.Style, source.CharacterBorder.WidthTwips, source.CharacterBorder.ColorIndex, document);
        }
    }

    private static void WriteShading(OfficeXmlNode properties, OfficeIMO.Core.Internal.OpenXml.OfficeXmlChildOrder order, RtfDocument document, int? backgroundIndex, int? foregroundIndex, WordShadingPattern? pattern) {
        string? fill = backgroundIndex.HasValue ? GetColorHex(document, backgroundIndex.Value) : null;
        if (fill == null && !pattern.HasValue) return;
        OfficeXmlNode shading = properties.GetOrAddChild(WordXml.W, "shd", order);
        shading.SetAttribute(WordXml.W, "val", pattern?.ToOpenXmlToken() ?? "clear");
        shading.SetAttribute(WordXml.W, "color", (foregroundIndex.HasValue ? GetColorHex(document, foregroundIndex.Value) : null) ?? "auto");
        shading.SetAttribute(WordXml.W, "fill", fill ?? "auto");
    }

    private static void WriteBorder(OfficeXmlNode border, RtfBorderStyle style, int? widthTwips, int? colorIndex, RtfDocument document) {
        border.SetAttribute(WordXml.W, "val", ToWordBorderStyle(style)!.Value.ToOpenXmlToken());
        if (widthTwips >= 0) border.SetAttribute(WordXml.W, "sz", ToWordBorderSize(widthTwips.Value).ToString(CultureInfo.InvariantCulture));
        border.SetAttribute(WordXml.W, "space", "0");
        border.SetAttribute(WordXml.W, "color", (colorIndex.HasValue ? GetColorHex(document, colorIndex.Value) : null) ?? "auto");
    }

    private static int? NonZero(int? value) => value == 0 ? null : value;

    private static bool TryGetColorIndex(RtfDocument document, string? hex, out int index) {
        index = 0;
        if (hex == null || !TryParseHexColor(hex, out byte red, out byte green, out byte blue)) return false;
        index = GetOrAddColor(document, red, green, blue);
        return true;
    }

    private static int? ReadBorderWidth(OfficeXmlNode border) =>
        WordXml.ParseUInt32(border.WAttr("sz")) is uint size ? ToRtfBorderWidth(size) : null;

    private static int? ReadBorderColor(OfficeXmlNode border, WordDocument word, RtfDocument document) =>
        TryGetColorIndex(document, WordRunFormatting.ResolveBorderColorHex(border, word), out int index) ? index : null;

    /// <summary>The nearest of the four RTF line patterns, so an ornamental Word border still shows as a line.</summary>
    private static RtfBorderStyle ToRtfBorderStyle(string? token) => token switch {
        null or "" or "nil" or "none" => RtfBorderStyle.None,
        "double" or "triple" or "doubleWave" => RtfBorderStyle.Double,
        "dotted" => RtfBorderStyle.Dotted,
        "dashed" or "dashSmallGap" or "dotDash" or "dotDotDash" or "dashDotStroked" => RtfBorderStyle.Dashed,
        _ when token.StartsWith("thinThick", StringComparison.Ordinal) || token.StartsWith("thickThin", StringComparison.Ordinal) => RtfBorderStyle.Double,
        _ => RtfBorderStyle.Single
    };
}
