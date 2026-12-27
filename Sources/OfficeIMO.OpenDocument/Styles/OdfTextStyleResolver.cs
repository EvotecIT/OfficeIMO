namespace OfficeIMO.OpenDocument;

/// <summary>Resolves native inline, paragraph and enclosing graphic text defaults.</summary>
internal static class OdfTextStyleResolver {
    /// <summary>Resolves percentage font sizes against the first absolute base in the original style cascade.</summary>
    internal static double ResolveFontSize(IEnumerable<OdfStyle> styles, HashSet<string>? losses = null, XName? sizeAttribute = null) {
        var basis = ResolveFontSizeBasis(styles, losses, sizeAttribute);
        double size = (basis.Points ?? 12) * basis.Factor;
        if (size <= 0 || double.IsNaN(size) || double.IsInfinity(size)) throw new NotSupportedException("Text font size must be finite and positive.");
        return size;
    }

    /// <summary>Compiles a size cascade while retaining a relative-only result for contextual leader formatting.</summary>
    internal static (double? Points, double Factor) ResolveFontSizeBasis(IEnumerable<OdfStyle> styles, HashSet<string>? losses = null, XName? sizeAttribute = null) {
        XName attribute = sizeAttribute ?? OdfNamespaces.Fo + "font-size";
        double factor = 1; double? size = null;
        foreach (OdfStyle style in styles) {
            string? relative = (string?)style.TextProperties?.Attribute(OdfNamespaces.Style + "font-size-rel");
            if (relative != null && (!OdfLength.Parse(relative).TryToPoints(out double change) || change != 0)) losses?.Add("relative-font-size");
            string? lexical = (string?)style.TextProperties?.Attribute(attribute);
            if (lexical == null) continue;
            lexical = OdfLength.Parse(lexical).ToString();
            double value;
            if (lexical.EndsWith("%", StringComparison.Ordinal) && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(lexical.Substring(0, lexical.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent)) {
                value = percent / 100D; factor *= value;
            } else { value = OdfLength.Parse(lexical).ToPoints(); size = value; }
            if (value <= 0 || double.IsNaN(value) || double.IsInfinity(value)) throw new NotSupportedException("Text size and line spacing must be finite positive lengths.");
            if (!lexical.EndsWith("%", StringComparison.Ordinal)) break;
        }
        if (factor <= 0 || double.IsNaN(factor) || double.IsInfinity(factor)) throw new NotSupportedException("Text size multiplier must be finite and positive.");
        return (size, factor);
    }

    /// <summary>Whether the nearest style that says anything about the color leaves it to the program, which picks one that stands out.</summary>
    internal static bool HasAutomaticColor(IEnumerable<OdfStyle> styles) {
        foreach (XElement? properties in styles.Select(static style => style.TextProperties)) {
            string? stated = (string?)properties?.Attribute(OdfNamespaces.Style + "use-window-font-color");
            if (stated is "true" or "1") return true;
            if (stated is "false" or "0") return false;
            if (properties?.Attribute(OdfNamespaces.Fo + "color") != null) return false;
        }
        return true;
    }

    internal static IEnumerable<OdfStyle> Resolve(OdfStyleRepository styles, XElement element, XElement graphic, string part = "content.xml") {
        bool hasTextStyle = false;
        foreach (OdfStyle style in OdfInlineStyleResolver.InlineStyles(styles, element, part)) { hasTextStyle = true; yield return style; }
        XElement? paragraph = element.AncestorsAndSelf().TakeWhile(e => !ReferenceEquals(e, graphic)).FirstOrDefault(OdfTextTraversal.IsParagraph);
        if (paragraph != null) foreach (OdfStyle style in Referenced(styles, paragraph, OdfNamespaces.Text + "style-name", OdfStyleFamily.Paragraph, part)) yield return style;
        foreach (OdfStyle style in ResolveShape(styles, element, graphic, part)) yield return style;
        if (hasTextStyle && styles.FindDefault(OdfStyleFamily.Text) is { } textDefault) yield return textDefault;
        if (styles.FindDefault(OdfStyleFamily.Paragraph) is { } paragraphDefault) yield return paragraphDefault;
        OdfStyle? graphicDefault = styles.FindDefault(OdfStyleFamily.Graphic);
        if (graphicDefault != null) yield return graphicDefault;
    }

    /// <summary>The styles a shape or table cell gives the text inside it, nearest first and without the defaults.</summary>
    internal static IEnumerable<OdfStyle> ResolveShape(OdfStyleRepository styles, XElement text, XElement owner, string part) {
        if (owner.Name == OdfNamespaces.Table + "table-cell") return OdfPresentationTableStyles.Resolve(styles, owner, part);
        IEnumerable<OdfStyle> result = Referenced(styles, owner, OdfNamespaces.Draw + "text-style-name", OdfStyleFamily.Paragraph, part);
        // A presentation style that is missing leaves the look to the drawing style, as for the shape itself.
        if ((string?)owner.Attribute(OdfNamespaces.Presentation + "style-name") is not { } name || styles.FindInPart(OdfStyleFamily.Presentation, name, part) == null) return result.Concat(Referenced(styles, owner, OdfNamespaces.Draw + "style-name", OdfStyleFamily.Graphic, part));
        int level = (string?)owner.Attribute(OdfNamespaces.Presentation + "class") == "outline"
            ? text.Ancestors(OdfNamespaces.Text + "list").Count(list => list.Ancestors().Contains(owner)) : 0;
        // A level that inherits the first one names its styles twice. A relative size counts once.
        var seen = new HashSet<XElement>();
        return result.Concat(Referenced(styles, owner, OdfNamespaces.Presentation + "style-name", OdfStyleFamily.Presentation, part)
            .SelectMany(style => OutlineLevel(styles, style, level)).Where(style => seen.Add(style.Element)));
    }

    /// <summary>The levels of an outline have presentation styles of their own, named after the one for its first level.</summary>
    private static IEnumerable<OdfStyle> OutlineLevel(OdfStyleRepository styles, OdfStyle style, int level) {
        if (level > 1 && !style.IsAutomatic && style.Name.EndsWith("outline1", StringComparison.Ordinal) &&
            styles.Find(OdfStyleFamily.Presentation, style.Name.Substring(0, style.Name.Length - 1) + level.ToString(CultureInfo.InvariantCulture)) is { } own)
            foreach (OdfStyle inherited in styles.Resolve(own)) yield return inherited;
        yield return style;
    }

    private static IEnumerable<OdfStyle> Referenced(OdfStyleRepository styles, XElement element, XName attribute, OdfStyleFamily family, string part) {
        string? name = (string?)element.Attribute(attribute);
        OdfStyle? style = name == null ? null : styles.FindInPart(family, name, part);
        return style == null ? Array.Empty<OdfStyle>() : styles.Resolve(style);
    }
}
