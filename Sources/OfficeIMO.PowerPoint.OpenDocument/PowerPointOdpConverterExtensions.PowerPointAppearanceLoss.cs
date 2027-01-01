using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private const int Presentation = OfficeXmlNamespaces.PresentationML;
    private const int Drawing = OfficeXmlNamespaces.DrawingML;
    private const string NotesSlideRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesSlide";

    private static int CountUnmappedPowerPointShapeClicks(IReadOnlyList<PowerPointPartRef> slides) =>
        CountPowerPointShapeLinks(slides, "hlinkClick");

    private static int CountUnmappedPowerPointShapeHover(IReadOnlyList<PowerPointPartRef> slides) =>
        CountPowerPointShapeLinks(slides, "hlinkHover");

    private static int CountPowerPointShapeLinks(IReadOnlyList<PowerPointPartRef> slides, string name) =>
        slides.Sum(slide => slide.Root.ContentDescendants(Presentation, "cNvPr")
            .Count(properties => properties.Child(Drawing, name) is { Exists: true } link
                // The click that plays a sound or video comes with the media.
                && (name != "hlinkClick" || link.Attribute("action") != "ppaction://media")));

    private static int CountUnmappedPowerPointShapeAppearance(IReadOnlyList<PowerPointPartRef> slides) {
        int count = 0;
        foreach (PowerPointPartRef slide in slides) {
            OfficeXmlNode root = slide.Root;
            count += root.ContentDescendants(Presentation, "spPr").Count(HasUnmappedPowerPointShapeAppearance);
            count += root.ContentDescendants(Presentation, "style").Count;
            foreach (OfficeXmlNode shape in root.ContentDescendants(Presentation, "sp")) {
                if (shape.BooleanAttribute("useBgFill") == true) count++;
                if (HasProperties(shape.Child(Presentation, "txBody").Child(Drawing, "bodyPr"))) count++;
            }
            count += root.ContentDescendants(Presentation, "pic").Count(HasUnmappedPictureBlipAppearance);
        }
        return count;
    }

    private static int CountUnmappedPowerPointNonTextPlaceholders(IReadOnlyList<PowerPointPartRef> slides) {
        int count = 0;
        foreach (PowerPointPartRef slide in slides) {
            OfficeXmlNode root = slide.Root;
            count += root.ContentDescendants(Presentation, "pic").Count(shape => Placeholder(shape, "nvPicPr").Exists);
            count += root.ContentDescendants(Presentation, "graphicFrame").Count(shape => Placeholder(shape, "nvGraphicFramePr").Exists);
            count += root.ContentDescendants(Presentation, "cxnSp").Count(shape => Placeholder(shape, "nvCxnSpPr").Exists);
            count += root.ContentDescendants(Presentation, "sp").Count(shape =>
                shape.Child(Presentation, "txBody").IsNone && Placeholder(shape, "nvSpPr").Exists);
        }
        return count;
    }

    private static int CountUnmappedPowerPointTextPlaceholderMetadata(IReadOnlyList<PowerPointPartRef> slides) =>
        slides.Sum(slide => slide.Root.ContentDescendants(Presentation, "sp").Count(shape => {
            if (shape.Child(Presentation, "txBody").IsNone) return false;
            OfficeXmlNode placeholder = Placeholder(shape, "nvSpPr");
            return placeholder.FirstChild.Exists || placeholder.HasAttribute("idx") || placeholder.HasAttribute("sz")
                || placeholder.HasAttribute("orient") || placeholder.HasAttribute("hasCustomPrompt");
        }));

    private static OfficeXmlNode Placeholder(OfficeXmlNode shape, string container) =>
        shape.Child(Presentation, container).Child(Presentation, "nvPr").Child(Presentation, "ph");

    private static int CountUnmappedPowerPointTextColors(IReadOnlyList<PowerPointPartRef> slides) =>
        CountInSlidesAndNotes(slides, root =>
            root.ContentDescendants(Drawing, "rPr").Count(HasUnmappedPowerPointTextColor) +
            root.ContentDescendants(Drawing, "defRPr").Count(HasUnmappedPowerPointDefaultTextColor) +
            root.ContentDescendants(Drawing, "endParaRPr").Count(HasUnmappedPowerPointDefaultTextColor));

    private static int CountUnmappedPowerPointTextTypography(IReadOnlyList<PowerPointPartRef> slides) =>
        CountInSlidesAndNotes(slides, root =>
            root.ContentDescendants(Drawing, "rPr").Count(HasUnmappedPowerPointTextTypography) +
            root.ContentDescendants(Drawing, "defRPr").Count(properties => IsListStyleOfTextBox(properties.Parent.Parent, root)
                ? HasUnmappedPowerPointTextBoxDefaults(properties) : HasUnmappedPowerPointInheritedRunFormatting(properties)) +
            root.ContentDescendants(Drawing, "endParaRPr").Count(HasUnmappedPowerPointInheritedRunFormatting));

    private static int CountInSlidesAndNotes(IReadOnlyList<PowerPointPartRef> slides, Func<OfficeXmlNode, int> countIn) {
        int count = 0;
        foreach (PowerPointPartRef slide in slides) {
            count += countIn(slide.Root);
            OfficeXmlNode notes = slide.RelatedPart(NotesSlideRelationship).Root;
            if (notes.Exists) count += countIn(notes);
        }
        return count;
    }

    private static bool HasUnmappedPowerPointTextTypography(OfficeXmlNode properties) =>
        properties.Attributes().Any(attribute =>
            attribute.LocalName is not ("b" or "i" or "sz" or "u" or "strike" or "cap") &&
            (attribute.LocalName != "baseline" || attribute.Value != "0")) ||
        properties.Children().ToList().Any(child => !IsMappedPowerPointRunChild(child));

    private static bool IsMappedPowerPointRunChild(OfficeXmlNode child) {
        if (child.Is(Drawing, "latin")) {
            return child.FirstChild.IsNone && child.Attributes() is { Count: 1 } attributes
                && attributes[0].LocalName == "typeface" && !string.IsNullOrWhiteSpace(child.Attribute("typeface"));
        }
        if (child.Is(Drawing, "hlinkClick")) {
            return child.FirstChild.IsNone && child.Attributes().All(attribute => attribute.LocalName is "id" or "action" or "tooltip");
        }
        return child.Is(Drawing, "highlight") || IsFillElement(child);
    }

    private static bool HasUnmappedPowerPointInheritedRunFormatting(OfficeXmlNode properties) =>
        properties.FirstChild.Exists || properties.Attributes().Any(attribute => attribute.LocalName is
            "b" or "i" or "sz" or "u" or "strike" or "baseline" or "cap" or "spc" or "kern" or "lang" or "altLang" or "noProof");

    /// <summary>Whether a list style belongs to a text box of a slide. Its text is written with what the style says; cells and notes are not.</summary>
    private static bool IsListStyleOfTextBox(OfficeXmlNode style, OfficeXmlNode root) =>
        root.LocalName == "sld" && style.Is(Drawing, "lstStyle") && style.Parent.Is(Presentation, "txBody");

    private static bool HasUnmappedPowerPointTextBoxDefaults(OfficeXmlNode properties) =>
        properties.Attributes().Any(attribute => attribute.LocalName is
            "u" or "strike" or "baseline" or "spc" or "kern" or "lang" or "altLang" or "noProof") ||
        properties.Children().ToList().Any(child => !IsMappedPowerPointRunChild(child));

    private static bool HasUnmappedPowerPointTextColor(OfficeXmlNode properties) {
        OfficeXmlNode[] fills = properties.Children().ToList().Where(IsFillElement).ToArray();
        if (fills.Length > 1 || fills.Length == 1 && !IsDirectRgbFill(fills[0])) return true;
        foreach (OfficeXmlNode highlight in properties.Children(Drawing, "highlight")) {
            if (highlight.Children().Count != 1 || !IsUntransformedRgb(highlight.FirstChild)) return true;
        }
        return false;
    }

    private static bool HasUnmappedPowerPointDefaultTextColor(OfficeXmlNode properties) =>
        properties.Children().ToList().Any(child => IsFillElement(child) || child.Is(Drawing, "highlight"));

    private static int CountUnmappedPowerPointShapeAccessibility(IReadOnlyList<PowerPointPartRef> slides) =>
        CountInSlidesAndNotes(slides, root => root.ContentDescendants(Presentation, "cNvPr").Count(properties =>
            HasUnmappedDrawingMetadata(properties, describedInOdp: root.LocalName == "sld")));

    private static bool HasUnmappedDrawingMetadata(OfficeXmlNode properties, bool describedInOdp) {
        if (!describedInOdp && (properties.HasAttribute("title") || properties.HasAttribute("descr"))) return true;
        const string decorative = "http://schemas.microsoft.com/office/drawing/2017/decorative";
        OfficeXmlNode extensions = properties.Child(Drawing, "extLst");
        foreach (OfficeXmlNode extension in extensions.Children(Drawing, "ext")) {
            if (extension.Child(decorative, "decorative").Exists) return true;
        }
        return false;
    }

    private static bool HasUnmappedPowerPointShapeAppearance(OfficeXmlNode properties) {
        if (properties.HasAttributes) return true;
        OfficeXmlNode[] fills = properties.Children().ToList().Where(IsFillElement).ToArray();
        if (fills.Length > 1 || fills.Length == 1 && !IsDirectShapeFill(fills[0]) && !fills[0].Is(Drawing, "noFill") && !IsMappedPowerPointGradient(fills[0]) && !IsMappedPowerPointPictureFill(fills[0])) return true;
        OfficeXmlNode outline = properties.Child(Drawing, "ln");
        if (outline.Exists && !IsDirectRgbOutline(outline)) return true;
        return properties.Children().ToList().Any(child => child.LocalName is "effectLst" or "effectDag" or "scene3d" or "sp3d");
    }

    private static bool IsFillElement(OfficeXmlNode element) => element.NamespaceId == Drawing &&
        element.LocalName is "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" or "noFill";

    private static bool IsDirectRgbFill(OfficeXmlNode element) => element.Is(Drawing, "solidFill") &&
        element.Children().Count == 1 && IsUntransformedRgb(element.FirstChild);

    // Shapes keep the opacity of a color.
    private static bool IsDirectShapeFill(OfficeXmlNode element) => element.Is(Drawing, "solidFill") && element.Children().Count == 1 &&
        element.FirstChild.Is(Drawing, "srgbClr") && element.FirstChild.Children().ToList().All(static transform => transform.Is(Drawing, "alpha"));

    private static bool IsUntransformedRgb(OfficeXmlNode element) => element.Is(Drawing, "srgbClr") && element.FirstChild.IsNone;

    private static bool IsDirectRgbOutline(OfficeXmlNode outline) =>
        outline.Attributes().All(static attribute => attribute.LocalName is "w" or "cap" || (attribute.LocalName, attribute.Value) is ("cmpd", "sng") or ("algn", "ctr")) &&
        outline.Children().ToList() is { Count: > 0 } parts && (IsDirectShapeFill(parts[0]) || parts[0].Is(Drawing, "noFill")) &&
        parts.Skip(1).All(static part => part.LocalName is "prstDash" or "round" or "bevel" or "miter" or "headEnd" or "tailEnd");

    private static bool HasUnmappedPictureBlipAppearance(OfficeXmlNode picture) {
        OfficeXmlNode fill = picture.Child(Presentation, "blipFill");
        return fill.Child(Drawing, "blip").FirstChild.Exists ||
            fill.Children().ToList().Any(child => child.NamespaceId != Drawing || child.LocalName is not ("blip" or "srcRect" or "stretch")) ||
            fill.ContentDescendants(Drawing, "fillRect").Any(rectangle => rectangle.HasAttributes);
    }

    private static int CountUnmappedPowerPointShapeLocks(IReadOnlyList<PowerPointPartRef> slides) =>
        slides.Sum(slide => CountShapeLocks(slide.Root, "spLocks") + CountShapeLocks(slide.Root, "picLocks")
            + CountShapeLocks(slide.Root, "cxnSpLocks") + CountShapeLocks(slide.Root, "graphicFrameLocks"));

    private static int CountShapeLocks(OfficeXmlNode slide, string localName) =>
        slide.ContentDescendants(Drawing, localName).Count(element =>
            element.Attributes().Any(attribute => !IsStockPowerPointShapeLock(localName, attribute.LocalName) &&
                (attribute.Value == "1" || string.Equals(attribute.Value, "true", StringComparison.OrdinalIgnoreCase))));

    private static bool IsStockPowerPointShapeLock(string element, string attribute) =>
        element == "spLocks" && attribute == "noGrp" ||
        (element is "picLocks" or "graphicFrameLocks") && attribute == "noChangeAspect";

    private static int CountUnmappedPowerPointTextGeometry(IReadOnlyList<PowerPointPartRef> slides) =>
        slides.Sum(slide => slide.Root.ContentDescendants(Presentation, "sp").Count(shape => {
            if (shape.Child(Presentation, "txBody").IsNone) return false;
            OfficeXmlNode properties = shape.Child(Presentation, "spPr");
            OfficeXmlNode preset = properties.Child(Drawing, "prstGeom");
            // Only frames can be placeholders, so these become rectangles. Other shapes keep their outline around the text.
            if (Placeholder(shape, "nvSpPr").IsNone) return false;
            return properties.Child(Drawing, "custGeom").Exists ||
                preset.Exists && (preset.Attribute("prst") != "rect" || preset.Child(Drawing, "avLst").FirstChild.Exists);
        }));

    private static int CountUnmappedPowerPointParagraphLayout(IReadOnlyList<PowerPointPartRef> slides) =>
        CountInSlidesAndNotes(slides, root =>
            root.ContentDescendants(Drawing, "pPr").Count(properties =>
                HasUnmappedAttributes(properties)) +
            root.ContentDescendants(Drawing, "lstStyle").Sum(style => style.Children().ToList().Count(level =>
                level.LocalName.StartsWith("lvl", StringComparison.Ordinal) &&
                level.LocalName.EndsWith("pPr", StringComparison.Ordinal) && (!IsListStyleOfTextBox(style, root) ? HasProperties(level) :
                    HasUnmappedAttributes(level) || level.BooleanAttribute("rtl") == true || level.Children().ToList().Any(static child =>
                        child.LocalName == "extLst" || child.LocalName == "defRPr" && HasUnmappedPowerPointTextBoxDefaults(child))))));

    private static bool HasUnmappedAttributes(OfficeXmlNode paragraph) =>
        paragraph.Attributes().Any(static attribute => attribute.LocalName is not ("algn" or "rtl" or "lvl" or "marL" or "marR" or "indent" or "defTabSz") &&
            // PowerPoint states its own defaults on many paragraphs.
            (attribute.LocalName, attribute.Value) is not (("eaLnBrk", "1" or "true") or ("latinLnBrk", "0" or "false") or ("hangingPunct", _) or ("fontAlgn", "auto" or "base")));

    private static bool HasPowerPointDynamicSlideBackground(PowerPointPartRef slide) {
        OfficeXmlNode background = slide.Root.Child(Presentation, "cSld").Child(Presentation, "bg");
        return background.Child(Presentation, "bgRef").Exists ||
            background.Child(Presentation, "bgPr").BooleanAttribute("shadeToTitle") == true ||
            background.ContentDescendants(Drawing, "schemeClr").Count != 0 ||
            background.ContentDescendants(Drawing, "sysClr").Count != 0 ||
            background.ContentDescendants(Drawing, "effectLst").Count != 0 ||
            background.ContentDescendants(Drawing, "effectDag").Count != 0;
    }

    private static int CountUnmappedPowerPointTableAppearance(IReadOnlyList<PowerPointPartRef> slides) =>
        slides.Sum(slide => slide.Root.ContentDescendants(Drawing, "tbl").Count(HasUnmappedPowerPointTableAppearance));

    private static bool HasUnmappedPowerPointTableAppearance(OfficeXmlNode table) {
        if (HasProperties(table.Child(Drawing, "tblPr"))) return true;
        if (table.Descendants(Drawing, "extLst").Any(extension =>
            extension.Parent == table || !IsWithinExtension(extension.Parent, table))) return true;
        long[] widths = table.Child(Drawing, "tblGrid").Children(Drawing, "gridCol").ToList()
            .Select(column => column.Int64Attribute("w") ?? 0L).ToArray();
        long[] heights = table.Children(Drawing, "tr").ToList().Select(row => row.Int64Attribute("h") ?? 0L).ToArray();
        if (widths.Distinct().Skip(1).Any() || heights.Distinct().Skip(1).Any()) return true;
        OfficeXmlNode extents = table.AncestorOrSelf(Presentation, "graphicFrame").Child(Presentation, "xfrm").Child(Drawing, "ext");
        if (extents.Exists && (widths.Sum() != extents.Int64Attribute("cx") || heights.Sum() != extents.Int64Attribute("cy"))) return true;
        return table.ContentDescendants(Drawing, "tcPr").Any(HasProperties) ||
            table.ContentDescendants(Drawing, "bodyPr").Any(HasProperties);
    }

    private static bool IsWithinExtension(OfficeXmlNode element, OfficeXmlNode root) {
        for (OfficeXmlNode parent = element; parent.Exists && parent != root; parent = parent.Parent) {
            if (parent.IsExtensionMarkup()) return true;
        }
        return false;
    }

    private static bool HasProperties(OfficeXmlNode element) => element.FirstChild.Exists || element.HasAttributes;
}
