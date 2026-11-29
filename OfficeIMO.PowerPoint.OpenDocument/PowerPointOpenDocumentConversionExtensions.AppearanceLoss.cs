using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOpenDocumentConversionExtensions {
    private static int CountUnmappedOdpTextLayout(OdpPresentation source) {
        XDocument content = source.Package.GetXml("content.xml");
        var paragraphStyles = new Dictionary<string, bool>(StringComparer.Ordinal);
        var inlineStyles = new Dictionary<string, bool>(StringComparer.Ordinal);
        int paragraphs = content.Descendants().Count(paragraph =>
            (paragraph.Name == OdfNamespaces.Text + "p" || paragraph.Name == OdfNamespaces.Text + "h") &&
            HasUnmappedParagraphStyle((string?)paragraph.Attribute(OdfNamespaces.Text + "style-name")));
        int unsupportedInlineStyles = content.Descendants().Count(element =>
            (element.Name == OdfNamespaces.Text + "span" || element.Name == OdfNamespaces.Text + "a") &&
            HasUnmappedInlineStyle((string?)element.Attribute(OdfNamespaces.Text + "style-name")));
        return paragraphs + unsupportedInlineStyles;

        bool HasUnmappedParagraphStyle(string? styleName) {
            string key = styleName ?? string.Empty;
            if (!paragraphStyles.TryGetValue(key, out bool unsupported)) {
                unsupported = HasUnmappedOdpTextLayout(source, styleName);
                paragraphStyles.Add(key, unsupported);
            }
            return unsupported;
        }

        bool HasUnmappedInlineStyle(string? styleName) {
            string key = styleName ?? string.Empty;
            if (!inlineStyles.TryGetValue(key, out bool unsupported)) {
                unsupported = HasUnmappedOdpCharacterSpacing(source, OdfStyleFamily.Text, styleName);
                inlineStyles.Add(key, unsupported);
            }
            return unsupported;
        }
    }

    private static bool HasUnmappedOdpTextLayout(OdpPresentation source, string? styleName) {
        XElement? paragraph = EffectiveOdfStyleProperties(source, OdfStyleFamily.Paragraph, styleName,
            OdfNamespaces.Style + "paragraph-properties");
        XElement? authored = EffectiveOdfStyleProperties(source, OdfStyleFamily.Paragraph, styleName,
            OdfNamespaces.Style + "paragraph-properties", includeDefault: false);
        if (paragraph?.Attributes().Any(attribute => authored?.Attribute(attribute.Name) == null) == true)
            return true;
        if (paragraph != null && (paragraph.HasElements || paragraph.Attributes().Any(attribute =>
            attribute.Name != OdfNamespaces.Fo + "text-align" &&
            attribute.Name != OdfNamespaces.Fo + "line-height" &&
            attribute.Name != OdfNamespaces.Style + "writing-mode"))) return true;
        return HasUnmappedOdpCharacterSpacing(source, OdfStyleFamily.Paragraph, styleName);
    }

    private static bool HasUnmappedOdpCharacterSpacing(OdpPresentation source, OdfStyleFamily family,
        string? styleName) {
        XElement? text = EffectiveOdfStyleProperties(source, family, styleName,
            OdfNamespaces.Style + "text-properties");
        return text?.Attributes().Any(attribute =>
            attribute.Name == OdfNamespaces.Fo + "letter-spacing" ||
            attribute.Name == OdfNamespaces.Fo + "word-spacing" ||
            attribute.Name == OdfNamespaces.Fo + "text-shadow" ||
            attribute.Name == OdfNamespaces.Style + "text-rotation-angle") == true;
    }

    private static int CountUnmappedOdpTextEffects(OdpPresentation source) {
        XDocument content = source.Package.GetXml("content.xml");
        return content.Descendants().Count(element => {
            OdfStyleFamily family;
            if (element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h")
                family = OdfStyleFamily.Paragraph;
            else if (element.Name == OdfNamespaces.Text + "span" || element.Name == OdfNamespaces.Text + "a")
                family = OdfStyleFamily.Text;
            else return false;
            XElement? properties = EffectiveOdfStyleProperties(source, family,
                (string?)element.Attribute(OdfNamespaces.Text + "style-name"),
                OdfNamespaces.Style + "text-properties");
            XElement? authored = EffectiveOdfStyleProperties(source, family,
                (string?)element.Attribute(OdfNamespaces.Text + "style-name"),
                OdfNamespaces.Style + "text-properties", includeDefault: false);
            if (properties?.Attributes().Any(attribute =>
                authored?.Attribute(attribute.Name) == null && !IsEquivalentOdpDefaultTextProperty(attribute)) == true)
                return true;
            return properties != null && (properties.HasElements ||
                properties.Attributes().Any(attribute => !IsMappedOdpTextProperty(attribute)));
        });
    }

    private static int CountUnmappedOdpTextBoxChains(OdpPresentation source) =>
        source.Slides.Sum(slide => slide.Shapes.Count(shape =>
            shape.Element.DescendantsAndSelf().Any(element =>
                element.Name == OdfNamespaces.Draw + "text-box" &&
                element.Attribute(OdfNamespaces.Draw + "chain-next-name") != null)));

    private static int CountUnmappedOdpTextBoxLayout(OdpPresentation source) =>
        source.Slides.Sum(slide => slide.Shapes.Count(shape =>
            shape is OdpTextBox && shape.Element.Attributes().Any(attribute =>
                attribute.Name == OdfNamespaces.Style + "rel-width" ||
                attribute.Name == OdfNamespaces.Style + "rel-height" ||
                attribute.Name == OdfNamespaces.Fo + "min-width" ||
                attribute.Name == OdfNamespaces.Fo + "max-width" ||
                attribute.Name == OdfNamespaces.Fo + "min-height" ||
                attribute.Name == OdfNamespaces.Fo + "max-height") ||
            shape.Element.DescendantsAndSelf().Any(element =>
                element.Name == OdfNamespaces.Draw + "text-box" &&
                element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != OdfNamespaces.Draw + "chain-next-name"))));

    private static int CountUnmappedOdpHeaderFooterDeclarations(OdpPresentation source) {
        XElement? presentation = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Office + "presentation").FirstOrDefault();
        if (presentation == null) return 0;
        int declarations = presentation.Elements().Count(element => element.Name == OdfNamespaces.Presentation + "header-decl" ||
            element.Name == OdfNamespaces.Presentation + "footer-decl" ||
            element.Name == OdfNamespaces.Presentation + "date-time-decl");
        int selected = presentation.Elements(OdfNamespaces.Draw + "page").Sum(page => page.Attributes().Count(attribute =>
            attribute.Name == OdfNamespaces.Presentation + "use-header-name" ||
            attribute.Name == OdfNamespaces.Presentation + "use-footer-name" ||
            attribute.Name == OdfNamespaces.Presentation + "use-date-time-name"));
        return declarations + selected;
    }

    private static int CountUnmappedOdpHeadings(OdpPresentation source) =>
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "h")
            .Count(heading => heading.Ancestors(OdfNamespaces.Draw + "page").Any() &&
                !heading.Ancestors(OdfNamespaces.Presentation + "notes").Any());

    private static bool IsEquivalentOdpDefaultTextProperty(XAttribute attribute) =>
        (attribute.Name == OdfNamespaces.Fo + "font-weight" ||
         attribute.Name == OdfNamespaces.Fo + "font-style") &&
        attribute.Value == "normal";

    private static bool IsMappedOdpTextProperty(XAttribute attribute) {
        if (attribute.IsNamespaceDeclaration) return true;
        XName name = attribute.Name;
        if (name == OdfNamespaces.Style + "text-position")
            return !attribute.Value.Contains('%');
        if (name == OdfNamespaces.Fo + "text-transform")
            return attribute.Value is "uppercase" or "none";
        if (name == OdfNamespaces.Fo + "font-weight")
            return attribute.Value is "bold" or "normal";
        if (name == OdfNamespaces.Fo + "font-style")
            return attribute.Value is "italic" or "normal";
        return name == OdfNamespaces.Fo + "font-size" ||
            name == OdfNamespaces.Fo + "font-family" ||
            name == OdfNamespaces.Style + "font-name" ||
            name == OdfNamespaces.Fo + "color" ||
            name == OdfNamespaces.Fo + "background-color" ||
            name == OdfNamespaces.Style + "text-underline-style" ||
            name == OdfNamespaces.Style + "text-underline-type" ||
            name == OdfNamespaces.Style + "text-line-through-style" ||
            name == OdfNamespaces.Style + "text-line-through-type" ||
            name == OdfNamespaces.Fo + "font-variant" ||
            // These have their own paragraph-layout loss count.
            name == OdfNamespaces.Fo + "letter-spacing" ||
            name == OdfNamespaces.Fo + "word-spacing" ||
            name == OdfNamespaces.Fo + "text-shadow" ||
            name == OdfNamespaces.Style + "text-rotation-angle";
    }

    private static int CountUnmappedOdpTableProtection(OdpPresentation source) {
        int count = 0;
        foreach (OdpSlide slide in source.Slides) {
            foreach (OdpTable table in slide.Shapes.OfType<OdpTable>()) {
                if (table.Element.DescendantsAndSelf().Any(element => element.Attributes().Any(attribute =>
                    attribute.Name.Namespace == OdfNamespaces.Table &&
                    ((attribute.Name.LocalName == "protected" && (attribute.Value is "true" or "1")) ||
                     attribute.Name.LocalName.StartsWith("protection-", StringComparison.Ordinal)))))
                    count++;
            }
        }
        return count;
    }

    private static int CountUnmappedOdpShapeLayers(OdpPresentation source) =>
        source.Slides.Sum(slide => slide.Element.Descendants().Count(element =>
            element.Attribute(OdfNamespaces.Draw + "layer") != null));

    private static int CountUnmappedOdpNavigationOrder(OdpPresentation source) =>
        source.Slides.Count(slide => slide.Element.Attribute(OdfNamespaces.Draw + "nav-order") != null);

    private static int CountUnwrappedOdpDrawingElements(OdpSlide slide) {
        var wrapped = new HashSet<XElement>(slide.Shapes.Select(shape => shape.Element));
        return slide.Element.Elements().Count(element =>
            element.Name.Namespace == OdfNamespaces.Draw &&
            element.Name != OdfNamespaces.Draw + "page-thumbnail" && !wrapped.Contains(element));
    }

    private static bool HasUnmappedOdpShapeAppearance(OdpPresentation source, OdpShape shape) {
        if (shape.Element.Attribute(OdfNamespaces.Presentation + "style-name") != null ||
            HasUnmappedOdpDirectShapeGeometry(shape)) return true;
        string? styleName = (string?)shape.Element.Attribute(OdfNamespaces.Draw + "style-name");
        XElement? properties = EffectiveOdfStyleProperties(source, OdfStyleFamily.Graphic, styleName,
            OdfNamespaces.Style + "graphic-properties");
        if (properties == null) return false;
        string? fill = (string?)properties.Attribute(OdfNamespaces.Draw + "fill");
        string? stroke = (string?)properties.Attribute(OdfNamespaces.Draw + "stroke");
        if (fill != null && fill != "solid" && !(shape is OdpLine && fill == "none") ||
            stroke != null && stroke != "solid") return true;
        if (fill == "solid" && !OdfColor.TryParse((string?)properties.Attribute(OdfNamespaces.Draw + "fill-color"), out _)) return true;
        if (stroke == "solid" && !OdfColor.TryParse((string?)properties.Attribute(OdfNamespaces.Svg + "stroke-color"), out _)) return true;
        // Image clips, including malformed imported values, are handled by the crop mapper.
        bool mappedImageClip = shape is OdpImage;
        return properties.HasElements || properties.Attributes().Any(attribute =>
            attribute.Name != OdfNamespaces.Draw + "fill" && attribute.Name != OdfNamespaces.Draw + "fill-color" &&
            attribute.Name != OdfNamespaces.Draw + "stroke" && attribute.Name != OdfNamespaces.Svg + "stroke-color" &&
            attribute.Name != OdfNamespaces.Svg + "stroke-width" &&
            (attribute.Name != OdfNamespaces.Fo + "clip" || !mappedImageClip));
    }

    private static bool HasUnmappedOdpDirectShapeGeometry(OdpShape shape) {
        if (shape.Element.Descendants(OdfNamespaces.Draw + "glue-point").Any()) return true;
        if (shape is not OdpRectangle and not OdpEllipse and not OdpLine) return false;
        return shape.Element.Attributes().Any(attribute =>
            !attribute.IsNamespaceDeclaration &&
            attribute.Name != OdfNamespaces.Draw + "name" &&
            attribute.Name != OdfNamespaces.Draw + "style-name" &&
            attribute.Name != OdfNamespaces.Draw + "transform" &&
            attribute.Name != OdfNamespaces.Presentation + "visibility" &&
            attribute.Name != OdfNamespaces.Presentation + "class" &&
            attribute.Name != XNamespace.Xml + "id" &&
            attribute.Name != OdfNamespaces.Svg + "x" &&
            attribute.Name != OdfNamespaces.Svg + "y" &&
            attribute.Name != OdfNamespaces.Svg + "width" &&
            attribute.Name != OdfNamespaces.Svg + "height" &&
            attribute.Name != OdfNamespaces.Svg + "x1" &&
            attribute.Name != OdfNamespaces.Svg + "y1" &&
            attribute.Name != OdfNamespaces.Svg + "x2" &&
            attribute.Name != OdfNamespaces.Svg + "y2");
    }

    private static bool HasUnmappedOdpNoteContent(OdpPresentation source, OdpSlide slide) {
        XElement? notes = slide.Element.Element(OdfNamespaces.Presentation + "notes");
        if (notes == null) return false;
        bool defaultFrameAppearance = notes.Descendants(OdfNamespaces.Draw + "frame").Any() &&
            source.Package.GetXml("styles.xml").Descendants(OdfNamespaces.Style + "default-style")
                .Any(candidate => (string?)candidate.Attribute(OdfNamespaces.Style + "family") == "graphic" &&
                    candidate.Element(OdfNamespaces.Style + "graphic-properties") is XElement properties &&
                    (properties.HasAttributes || properties.HasElements));
        return notes.HasAttributes || defaultFrameAppearance || notes.Descendants().Any(element =>
            element.Name == OdfNamespaces.Text + "h" ||
            element.Name == OdfNamespaces.Text + "list" ||
            element.Name.Namespace == OdfNamespaces.Table ||
            element.Name.Namespace == OdfNamespaces.Draw &&
            element.Name != OdfNamespaces.Draw + "frame" &&
            element.Name != OdfNamespaces.Draw + "text-box" &&
            element.Name != OdfNamespaces.Draw + "page-thumbnail" ||
            element.Name == OdfNamespaces.Draw + "frame" && element.Attributes().Any(attribute =>
                attribute.Name != OdfNamespaces.Draw + "name" &&
                (attribute.Name != OdfNamespaces.Presentation + "class" || attribute.Value != "notes")) ||
            element.Name == OdfNamespaces.Draw + "text-box" && element.HasAttributes);
    }

    private static bool HasUnmappedOdpTransitionTiming(OdpPresentation source, OdpSlide slide) {
        string? styleName = (string?)slide.Element.Attribute(OdfNamespaces.Draw + "style-name");
        XElement? properties = EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage, styleName,
            OdfNamespaces.Style + "drawing-page-properties");
        return properties?.Element(OdfNamespaces.Presentation + "sound") != null ||
            slide.Element.Element(OdfNamespaces.Presentation + "sound") != null ||
            properties?.Attribute(OdfNamespaces.Presentation + "transition-change") != null ||
            properties?.Attribute(OdfNamespaces.Presentation + "duration") != null ||
            slide.Element.Attribute(OdfNamespaces.Presentation + "transition-change") != null ||
            slide.Element.Attribute(OdfNamespaces.Presentation + "duration") != null;
    }

    private static bool HasUnmappedOdpTableAppearance(OdpTable table) =>
        table.Element.Descendants(OdfNamespaces.Table + "table-row-group").Any() ||
        table.Element.DescendantsAndSelf().Any(element => element.Attributes().Any(attribute =>
            attribute.Name == OdfNamespaces.Table + "style-name" ||
                attribute.Name == OdfNamespaces.Table + "default-cell-style-name" ||
                attribute.Name == OdfNamespaces.Table + "template-name" ||
                attribute.Name.Namespace == OdfNamespaces.Table &&
                attribute.Name.LocalName.StartsWith("use-", StringComparison.Ordinal) &&
                attribute.Name.LocalName.EndsWith("-styles", StringComparison.Ordinal) &&
                attribute.Value is "true" or "1"));

    private static bool HasUnmappedOdpShapeAccessibility(OdpShape shape) =>
        shape.Element.DescendantsAndSelf().Any(element =>
            element.Name == OdfNamespaces.Svg + "title" || element.Name == OdfNamespaces.Svg + "desc");

    private static int ReadOdpDeclaredTableColumns(OdpTable table, int maximum) {
        XElement root = table.Element.Element(OdfNamespaces.Table + "table")!;
        int count = 0;
        foreach (XElement column in root.Descendants(OdfNamespaces.Table + "table-column")
            .Where(column => column.Ancestors(OdfNamespaces.Table + "table").First() == root)) {
            string? raw = (string?)column.Attribute(OdfNamespaces.Table + "number-columns-repeated");
            long repeat = 1;
            if (raw != null && (!long.TryParse(raw, System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out repeat) || repeat < 1))
                throw new InvalidDataException("ODP table column repeat must be a positive integer.");
            if (repeat > maximum - count)
                throw new InvalidDataException($"ODP table columns ({(decimal)count + repeat}) exceed the configured conversion limit ({maximum}).");
            count += (int)repeat;
        }
        return count;
    }

    private static bool HasUnmappedOdpTableVisibility(OdpTable table) =>
        table.Element.Descendants().Any(element =>
            (element.Name == OdfNamespaces.Table + "table-row" ||
             element.Name == OdfNamespaces.Table + "table-column") &&
            (string?)element.Attribute(OdfNamespaces.Table + "visibility") is "collapse" or "filter");

    private static bool HasUnmappedOdpTableLists(OdpTable table) =>
        table.Element.Descendants(OdfNamespaces.Table + "table-cell").Any(cell =>
            cell.Descendants(OdfNamespaces.Text + "list").Any());

    private static int CountUnmappedOdpEmbeddedFonts(OdpPresentation source) =>
        new[] { "content.xml", "styles.xml" }.Sum(part => source.Package.GetXml(part)
            .Descendants(OdfNamespaces.Style + "font-face")
            .Count(face => face.Descendants(OdfNamespaces.Svg + "font-face-src").Any() ||
                           face.Descendants(OdfNamespaces.Svg + "font-face-uri").Any()));

    private static bool HasUnmappedOdpTableValues(OdpTable table) =>
        table.Element.Descendants(OdfNamespaces.Table + "table-cell").Any(cell =>
            cell.Attributes().Any(attribute => attribute.Name.Namespace == OdfNamespaces.Office &&
                attribute.Name.LocalName is "value-type" or "value" or "date-value" or "time-value" or
                    "boolean-value" or "string-value" or "currency"));

    private static int CountUnmappedOdpCustomShows(OdpPresentation source) =>
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Presentation + "show").Count();

    private static int CountUnmappedOdpSlideShowSettings(OdpPresentation source) =>
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Presentation + "settings")
            .Count(settings => settings.HasAttributes || settings.Elements()
                .Any(element => element.Name != OdfNamespaces.Presentation + "show"));

    private static (bool Override, bool Loss, OdfColor? Color, bool SuppressesMasterBackground) ReadOdpSlideBackground(
        OdpPresentation source, OdpSlide slide) {
        string? styleName = (string?)slide.Element.Attribute(OdfNamespaces.Draw + "style-name");
        XElement? authoredProperties = EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage, styleName,
            OdfNamespaces.Style + "drawing-page-properties", includeDefault: false);
        XElement? properties = EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage, styleName,
            OdfNamespaces.Style + "drawing-page-properties");
        bool suppressesMasterBackground = string.Equals(
            (string?)slide.Element.Attribute(OdfNamespaces.Presentation + "background-visible"),
            "false", StringComparison.OrdinalIgnoreCase) || string.Equals(
            (string?)properties?.Attribute(OdfNamespaces.Presentation + "background-visible"),
            "false", StringComparison.OrdinalIgnoreCase);
        if (properties == null) return (false, false, null, suppressesMasterBackground);
        string? fill = (string?)properties.Attribute(OdfNamespaces.Draw + "fill");
        if (fill == "none" && authoredProperties?.Attribute(OdfNamespaces.Draw + "fill") == null)
            fill = null;
        if (fill == null) {
            bool unsupportedInheritedProperties = properties.Attributes().Any(attribute =>
                attribute.Name.Namespace == OdfNamespaces.Draw &&
                attribute.Name != OdfNamespaces.Draw + "fill" &&
                attribute.Name != OdfNamespaces.Draw + "fill-color");
            return (false, unsupportedInheritedProperties, null, suppressesMasterBackground);
        }
        OdfColor? color = fill == "solid" &&
            OdfColor.TryParse((string?)properties.Attribute(OdfNamespaces.Draw + "fill-color"), out OdfColor parsed)
            ? parsed : (OdfColor?)null;
        bool loss = fill != "none" && !color.HasValue || properties.Attributes().Any(attribute =>
            attribute.Name.Namespace == OdfNamespaces.Draw &&
            attribute.Name != OdfNamespaces.Draw + "fill" && attribute.Name != OdfNamespaces.Draw + "fill-color");
        return (true, loss, color, suppressesMasterBackground);
    }

    private static XElement? EffectiveOdfStyleProperties(OdpPresentation source, OdfStyleFamily family,
        string? styleName, XName propertiesName, string partPath = "content.xml", bool includeDefault = true) {
        var effective = new XElement(propertiesName);
        OdfStyle? style = string.IsNullOrWhiteSpace(styleName) ? null :
            source.Styles.FindInPart(family, styleName!, partPath);
        foreach (OdfStyle candidate in style == null ? Array.Empty<OdfStyle>() : source.Styles.Resolve(style)) {
            XElement? properties = candidate.Element.Element(propertiesName);
            if (properties == null) continue;
            foreach (XAttribute attribute in properties.Attributes()) {
                if (effective.Attribute(attribute.Name) == null)
                    effective.SetAttributeValue(attribute.Name, attribute.Value);
            }
            foreach (XElement child in properties.Elements()) effective.Add(new XElement(child));
        }
        XElement? defaultProperties = includeDefault
            ? source.Styles.FindDefaultProperties(family, propertiesName) : null;
        if (defaultProperties != null) {
            foreach (XAttribute attribute in defaultProperties.Attributes()) {
                if (effective.Attribute(attribute.Name) == null)
                    effective.SetAttributeValue(attribute.Name, attribute.Value);
            }
            foreach (XElement child in defaultProperties.Elements()) {
                if (!effective.Elements(child.Name).Any()) effective.Add(new XElement(child));
            }
        }
        if ((string?)effective.Attribute(OdfNamespaces.Draw + "fill") == "solid") {
            effective.SetAttributeValue(OdfNamespaces.Draw + "fill-gradient-name", null);
            effective.SetAttributeValue(OdfNamespaces.Draw + "fill-image-name", null);
            effective.SetAttributeValue(OdfNamespaces.Draw + "fill-hatch-name", null);
        }
        return effective.HasAttributes || effective.HasElements ? effective : null;
    }
}
