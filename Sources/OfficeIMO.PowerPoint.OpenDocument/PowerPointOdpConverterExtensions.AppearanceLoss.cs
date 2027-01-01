using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static int CountUnmappedOdpTextLayout(OdpDocument source) {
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

    private static bool HasUnmappedOdpTextLayout(OdpDocument source, string? styleName) {
        XElement? paragraph = EffectiveOdfStyleProperties(source, OdfStyleFamily.Paragraph, styleName,
            OdfNamespaces.Style + "paragraph-properties");
        XElement? authored = EffectiveOdfStyleProperties(source, OdfStyleFamily.Paragraph, styleName,
            OdfNamespaces.Style + "paragraph-properties", includeDefault: false);
        if (paragraph != null && (paragraph.Elements().Any(static child => child.Name != OdfNamespaces.Style + "tab-stops" ? child.HasAttributes || child.HasElements : !IsMappedOdpTabStops(child)) ||
            paragraph.Attributes().Any(attribute => !IsMappedOdpParagraphProperty(attribute, authored?.Attribute(attribute.Name) == null)))) return true;
        return HasUnmappedOdpCharacterSpacing(source, OdfStyleFamily.Paragraph, styleName);
    }

    private static bool IsMappedOdpParagraphProperty(XAttribute attribute, bool isDefault) {
        XName name = attribute.Name;
        if (name == OdfNamespaces.Fo + "text-align" || name == OdfNamespaces.Fo + "line-height" || name == OdfNamespaces.Style + "writing-mode") return !isDefault;
        if (name == OdfNamespaces.Fo + "text-indent") return OdfLength.ParseOfficeLength(attribute.Value) != null;
        if (name == OdfNamespaces.Fo + "margin" || name == OdfNamespaces.Fo + "margin-left" || name == OdfNamespaces.Fo + "margin-right" ||
            name == OdfNamespaces.Fo + "margin-top" || name == OdfNamespaces.Fo + "margin-bottom" ||
            name == OdfNamespaces.Style + "tab-stop-distance") return OdfLength.ParseOfficeLength(attribute.Value)?.ToPoints() is >= 0D;
        // What these say is what PowerPoint does anyway.
        return name == OdfNamespaces.Text + "relative-tab-stop-position" || name == OdfNamespaces.Text + "enable-numbering" ||
            name == OdfNamespaces.Style + "vertical-align" && attribute.Value is "auto" or "baseline" || name == OdfNamespaces.Style + "line-break" && attribute.Value is "strict" ||
            name == OdfNamespaces.Style + "punctuation-wrap" || name == OdfNamespaces.Style + "text-autospace" ||
            name == OdfNamespaces.Style + "font-independent-line-spacing" && attribute.Value is "false" or "0" ||
            name == OdfNamespaces.Style + "auto-text-indent" && attribute.Value is "false" or "0" ||
            name == OdfNamespaces.Fo + "hyphenation-ladder-count" && attribute.Value == "no-limit";
    }

    private static bool HasUnmappedOdpCharacterSpacing(OdpDocument source, OdfStyleFamily family,
        string? styleName) {
        XElement? text = EffectiveOdfStyleProperties(source, family, styleName,
            OdfNamespaces.Style + "text-properties");
        return text?.Attributes().Any(attribute =>
            attribute.Name == OdfNamespaces.Fo + "letter-spacing" ||
            attribute.Name == OdfNamespaces.Fo + "word-spacing" ||
            attribute.Name == OdfNamespaces.Fo + "text-shadow" ||
            attribute.Name == OdfNamespaces.Style + "text-rotation-angle") == true;
    }

    private static int CountUnmappedOdpTextEffects(OdpDocument source) {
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

    private static int CountUnmappedOdpTextBoxChains(OdpDocument source) =>
        source.Slides.Sum(slide => slide.Shapes.Count(shape =>
            shape.Element.DescendantsAndSelf().Any(element =>
                element.Name == OdfNamespaces.Draw + "text-box" &&
                element.Attribute(OdfNamespaces.Draw + "chain-next-name") != null)));

    private static int CountUnmappedOdpTextBoxLayout(OdpDocument source) =>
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

    private static int CountUnmappedOdpHeadings(OdpDocument source) =>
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
            name == OdfNamespaces.Style + "text-underline-color" ||
            name == OdfNamespaces.Style + "text-line-through-style" ||
            name == OdfNamespaces.Style + "text-line-through-type" ||
            name == OdfNamespaces.Fo + "font-variant" ||
            // These have their own paragraph-layout loss count.
            name == OdfNamespaces.Fo + "letter-spacing" ||
            name == OdfNamespaces.Fo + "word-spacing" ||
            name == OdfNamespaces.Fo + "text-shadow" ||
            name == OdfNamespaces.Style + "text-rotation-angle";
    }

    private static int CountUnmappedOdpTableProtection(OdpDocument source) {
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

    private static int CountUnmappedOdpShapeLayers(OdpDocument source) =>
        source.Slides.Sum(slide => slide.Element.Descendants().Count(element =>
            element.Attribute(OdfNamespaces.Draw + "layer") != null));

    private static int CountUnmappedOdpNavigationOrder(OdpDocument source) =>
        source.Slides.Count(slide => slide.Element.Attribute(OdfNamespaces.Draw + "nav-order") != null);

    private static bool HasUnmappedOdpShapeAppearance(OdpDocument source, OdpShape shape) {
        if (HasUnmappedOdpDirectShapeGeometry(shape)) return true;
        if (OdgPage.ReadDrawnShape(source, shape.Element) is { } drawn && (drawn.HasLosses || HasCrossingOdpOutlines(drawn))) return true;
        // Shapes of a master page have their styles in another part.
        string part = source.GetPartPath(shape.Element);
        string? styleName = (string?)shape.Element.Attribute(OdfNamespaces.Draw + "style-name");
        XElement? properties = (string?)shape.Element.Attribute(OdfNamespaces.Presentation + "style-name") is { } presentation
            ? EffectiveOdfStyleProperties(source, OdfStyleFamily.Presentation, presentation, OdfNamespaces.Style + "graphic-properties", part)
            : EffectiveOdfStyleProperties(source, OdfStyleFamily.Graphic, styleName, OdfNamespaces.Style + "graphic-properties", part);
        if (properties == null) return false;
        string? fill = (string?)properties.Attribute(OdfNamespaces.Draw + "fill");
        string? stroke = (string?)properties.Attribute(OdfNamespaces.Draw + "stroke");
        if (fill is not (null or "solid" or "none" or "gradient" or "bitmap") || stroke is not (null or "solid" or "none" or "dash")) return true;
        if (fill == "solid" && !OdfColor.TryParse((string?)properties.Attribute(OdfNamespaces.Draw + "fill-color"), out _)) return true;
        if (stroke == "solid" && !OdfColor.TryParse((string?)properties.Attribute(OdfNamespaces.Svg + "stroke-color"), out _)) return true;
        // Image clips, including malformed imported values, are handled by the crop mapper.
        bool mappedImageClip = shape is OdpImage;
        // The list styles of a placeholder are read with its paragraphs.
        return properties.Elements().Any(static element => element.Name != OdfNamespaces.Text + "list-style") || properties.Attributes().Any(attribute =>
            !IsMappedOdpGraphicProperty(attribute) && !IsMappedOdpTextPlacement(attribute) &&
            (attribute.Name != OdfNamespaces.Fo + "clip" || !mappedImageClip));
    }

    private static bool IsMappedOdpGraphicProperty(XAttribute attribute) =>
        attribute.Name.Namespace == OdfNamespaces.Draw && attribute.Name.LocalName is "fill" or "fill-color" or "fill-gradient-name" or "fill-image-name" or "gradient-step-count" or "opacity" or
            "stroke" or "stroke-dash" or "stroke-linejoin" or "marker-start" or "marker-end" or "marker-start-width" or "marker-end-width" or "marker-start-center" or "marker-end-center" or
            "auto-grow-height" or "auto-grow-width" or "fit-to-size" ||
        attribute.Name.Namespace == OdfNamespaces.Draw && attribute.Name.LocalName is "shadow" or "textarea-horizontal-align" && attribute.Value is "hidden" or "justify" ||
        attribute.Name.Namespace == OdfNamespaces.Svg && attribute.Name.LocalName is "stroke-color" or "stroke-width" or "stroke-opacity" or "stroke-linecap" or "fill-rule" ||
        attribute.Name.Namespace == OdfNamespaces.Style && attribute.Name.LocalName is "repeat" or "shrink-to-fit" ||
        attribute.Name.Namespace == OdfNamespaces.Fo && attribute.Name.LocalName is "wrap-option" or "min-height" or "min-width";

    private static bool HasUnmappedOdpDirectShapeGeometry(OdpShape shape) {
        if (shape.Element.Descendants(OdfNamespaces.Draw + "glue-point").Any()) return true;
        if (shape is not OdpRectangle and not OdpEllipse and not OdpLine) return false;
        return shape.Element.Attributes().Any(attribute =>
            !attribute.IsNamespaceDeclaration &&
            attribute.Name != OdfNamespaces.Draw + "name" &&
            attribute.Name != OdfNamespaces.Draw + "style-name" &&
            attribute.Name != OdfNamespaces.Draw + "transform" &&
            attribute.Name != OdfNamespaces.Presentation + "visibility" &&
            (attribute.Name != OdfNamespaces.Presentation + "style-name" || shape.Element.Attribute(OdfNamespaces.Draw + "style-name") != null) &&
            attribute.Name != OdfNamespaces.Presentation + "class" &&
            attribute.Name != XNamespace.Xml + "id" &&
            attribute.Name != OdfNamespaces.Draw + "id" &&
            attribute.Name != OdfNamespaces.Svg + "x" &&
            attribute.Name != OdfNamespaces.Svg + "y" &&
            attribute.Name != OdfNamespaces.Svg + "width" &&
            attribute.Name != OdfNamespaces.Svg + "height" &&
            attribute.Name != OdfNamespaces.Svg + "x1" &&
            attribute.Name != OdfNamespaces.Svg + "y1" &&
            attribute.Name != OdfNamespaces.Svg + "x2" &&
            attribute.Name != OdfNamespaces.Svg + "y2");
    }

    private static bool HasUnmappedOdpNoteContent(OdpDocument source, OdpSlide slide) {
        XElement? notes = slide.Element.Element(OdfNamespaces.Presentation + "notes");
        if (notes == null) return false;
        bool defaultFrameAppearance = notes.Descendants(OdfNamespaces.Draw + "frame").Any() &&
            source.Package.GetXml("styles.xml").Descendants(OdfNamespaces.Style + "default-style")
                .Any(candidate => (string?)candidate.Attribute(OdfNamespaces.Style + "family") == "graphic" &&
                    candidate.Element(OdfNamespaces.Style + "graphic-properties") is XElement properties &&
                    (properties.HasAttributes || properties.HasElements));
        return notes.HasAttributes || defaultFrameAppearance || notes.Descendants().Any(element =>
            element.Name == OdfNamespaces.Text + "h" ||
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

    private static bool HasUnmappedOdpTransitionTiming(OdpDocument source, OdpSlide slide) {
        string? styleName = (string?)slide.Element.Attribute(OdfNamespaces.Draw + "style-name");
        XElement? properties = EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage, styleName,
            OdfNamespaces.Style + "drawing-page-properties");
        return properties?.Element(OdfNamespaces.Presentation + "sound") != null ||
            slide.Element.Element(OdfNamespaces.Presentation + "sound") != null ||
            properties?.Attribute(OdfNamespaces.Presentation + "transition-change") != null ||
            slide.Element.Attribute(OdfNamespaces.Presentation + "transition-change") != null;
    }

    private static bool HasUnmappedOdpTableAppearance(OdpTable table) {
        return table.Element.Descendants(OdfNamespaces.Table + "table-row-group").Any() ||
        table.Element.DescendantsAndSelf().Any(element => element.Attributes().Any(attribute =>
            attribute.Name == OdfNamespaces.Table + "style-name" && element.Name != OdfNamespaces.Table + "table-cell" && !IsMappedOdpTableStyle(table, element, attribute.Value))) ||
        // Cells take their style from themselves, their row and the template, not from their column.
        table.Element.Descendants(OdfNamespaces.Table + "table-column").Any(static column => column.Attribute(OdfNamespaces.Table + "default-cell-style-name") != null) ||
        table.Element.Descendants().Any(element => IsMissing((string?)element.Attribute(OdfNamespaces.Table + "default-cell-style-name")) ||
            element.Name == OdfNamespaces.Table + "table-cell" && IsMissing((string?)element.Attribute(OdfNamespaces.Table + "style-name")) ||
            element.Name == OdfNamespaces.Table + "table" && (string?)element.Attribute(OdfNamespaces.Table + "template-name") is { } template &&
                table.Presentation.Styles.FindTableTemplate(template) == null) ||
        table.Element.Descendants(OdfNamespaces.Table + "table-cell").Any(cell =>
            OdfPresentationTableStyles.Resolve(table.Presentation.Styles, cell).Any(static style => !OdpTableCell.IsReadableStyle(style.Element)) ||
            OdfPresentationTableStyles.TemplateStyleNames(table.Presentation.Styles, cell).Any(IsUnreadableTemplateStyle));

        bool IsUnreadableTemplateStyle(string name) => table.Presentation.Styles.FindInPart(OdfStyleFamily.TableCell, name, "content.xml") is not { } style ||
            table.Presentation.Styles.Resolve(style).Any(static part => !OdpTableCell.IsReadableStyle(part.Element));

        bool IsMissing(string? name) => name != null && table.Presentation.Styles.FindInPart(OdfStyleFamily.TableCell, name, "content.xml") == null;
    }

    /// <summary>Whether a column or row style holds nothing but a size.</summary>
    private static bool IsMappedOdpTableStyle(OdpTable table, XElement element, string styleName) {
        bool column = element.Name == OdfNamespaces.Table + "table-column";
        if (!column && element.Name != OdfNamespaces.Table + "table-row") return false;
        XElement? style = table.Presentation.Styles.Find(column ? OdfStyleFamily.TableColumn : OdfStyleFamily.TableRow, styleName)?.Element;
        return style != null && style.Attribute(OdfNamespaces.Style + "parent-style-name") == null && style.Elements().All(properties => !properties.HasElements &&
            properties.Attributes().All(attribute => attribute.Name == OdfNamespaces.Style + (column ? "column-width" : "row-height") &&
                IsTableSize(OdfLength.ParseOfficeLength(attribute.Value))));
    }

    private static bool IsTableSize(OfficeLength? size) => size is { } length && length.ToPoints() is > 0 and <= 4032;

    private static bool HasUnmappedOdpShapeAccessibility(XElement container) =>
        container.Elements().Any(element => element.Name == OdfNamespaces.Svg + "title" || element.Name == OdfNamespaces.Svg + "desc");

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
                throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableColumns", maximum, message: $"ODP table columns ({(decimal)count + repeat}) exceed the configured conversion limit ({maximum}).");
            count += (int)repeat;
        }
        return count;
    }

    private static bool HasUnmappedOdpTableVisibility(OdpTable table) =>
        table.Element.Descendants().Any(element =>
            (element.Name == OdfNamespaces.Table + "table-row" ||
             element.Name == OdfNamespaces.Table + "table-column") &&
            (string?)element.Attribute(OdfNamespaces.Table + "visibility") is "collapse" or "filter");

    private static int CountUnmappedOdpEmbeddedFonts(OdpDocument source) =>
        new[] { "content.xml", "styles.xml" }.Where(source.Package.ContainsEntry).Sum(part => source.Package.GetXml(part)
            .Descendants(OdfNamespaces.Style + "font-face")
            .Count(face => face.Descendants(OdfNamespaces.Svg + "font-face-src").Any() ||
                           face.Descendants(OdfNamespaces.Svg + "font-face-uri").Any()));

    private static bool HasUnmappedOdpTableValues(OdpTable table) =>
        table.Element.Descendants(OdfNamespaces.Table + "table-cell").Any(cell =>
            cell.Attributes().Any(attribute => attribute.Name.Namespace == OdfNamespaces.Office &&
                attribute.Name.LocalName is "value-type" or "value" or "date-value" or "time-value" or
                    "boolean-value" or "string-value" or "currency"));

    private static int CountUnmappedOdpCustomShows(OdpDocument source) =>
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Presentation + "show").Count();

    private static int CountUnmappedOdpSlideShowSettings(OdpDocument source) =>
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Presentation + "settings")
            .Count(settings => settings.HasAttributes || settings.Elements()
                .Any(element => element.Name != OdfNamespaces.Presentation + "show"));

    private static (bool Override, bool Loss, OdfColor? Color, bool SuppressesMasterBackground) ReadOdpSlideBackground(
        OdpDocument source, OdpSlide slide) {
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

    private static XElement? EffectiveOdfStyleProperties(OdpDocument source, OdfStyleFamily family,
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
