using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private const string PresentationRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private const string NotesMasterRelationship = PresentationRelationship + "notesMaster";
    private const string HandoutMasterRelationship = PresentationRelationship + "handoutMaster";
    private const string ShowPropertiesRelationship = PresentationRelationship + "presProps";
    private const string ViewPropertiesRelationship = PresentationRelationship + "viewProps";
    private const string ThemeOverrideRelationship = PresentationRelationship + "themeOverride";

    private static HashSet<string> ReadGeneratedPowerPointDefaults(Func<PowerPointDocument, IEnumerable<string?>> read) {
        using PowerPointDocument authored = PowerPointDocument.Create();
        using PowerPointDocument imported = PowerPointDocument.CreateForImport();
        return new HashSet<string>(read(authored).Concat(read(imported))
            .Where(xml => xml != null).Select(xml => xml!), StringComparer.Ordinal);
    }

    private static readonly Lazy<HashSet<string>> DefaultPowerPointLayoutXml = new(() =>
        ReadGeneratedPowerPointDefaults(deck => MasterParts(deck.PresentationPartRef)
            .SelectMany(LayoutParts).Select(layout => MarkupSignature(layout.Root))));

    private static readonly Lazy<string?> DefaultPowerPointNotesMasterXml = new(() => {
        using PowerPointDocument deck = PowerPointDocument.Create();
        return MarkupSignature(deck.PresentationPartRef.RelatedPart(NotesMasterRelationship).Root, includeNamespaceDeclarations: true);
    });

    private static readonly Lazy<HashSet<string>> DefaultPowerPointNotesShapeProperties = new(() => {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        slide.Notes.Text = "Baseline";
        return new HashSet<string>(slide.PartRef.RelatedPart(NotesSlideRelationship).Root
            .ContentDescendants(Presentation, "spPr").Select(properties => MarkupSignature(properties)!), StringComparer.Ordinal);
    });

    private static readonly Lazy<string?> DefaultPowerPointHandoutMasterXml = new(() => {
        using PowerPointDocument deck = PowerPointDocument.Create();
        return MarkupSignature(deck.PresentationPartRef.RelatedPart(HandoutMasterRelationship).Root);
    });

    private static readonly Lazy<string?> DefaultPowerPointShowPropertiesXml = new(() => {
        using PowerPointDocument deck = PowerPointDocument.Create();
        return MarkupSignature(ShowProperties(deck.PresentationPartRef));
    });

    private static readonly Lazy<string?> DefaultPowerPointViewPropertiesXml = new(() => {
        using PowerPointDocument deck = PowerPointDocument.Create();
        return MarkupSignature(deck.PresentationPartRef.RelatedPart(ViewPropertiesRelationship).Root);
    });

    private static readonly Lazy<HashSet<string>> DefaultPowerPointRootSettings = new(() =>
        ReadGeneratedPowerPointDefaults(deck => new[] { PowerPointRootSettingsSignature(deck.PresentationPartRef.Root) }));

    private static string PowerPointRootSettingsSignature(OfficeXmlNode root) {
        if (root.IsNone) return string.Empty;
        OfficeXmlNode notes = root.Child(Presentation, "notesSz");
        OfficeXmlNode defaults = root.Child(Presentation, "defaultTextStyle");
        return string.Join(";", root.Attributes()
            .Where(attribute => attribute.LocalName is not ("firstSlideNum" or "rtl" or "showSpecialPlsOnTitleSld"))
            .Select(attribute => attribute.NamespaceUri + "|" + attribute.LocalName + "=" + attribute.Value)
            .OrderBy(value => value, StringComparer.Ordinal)) + "|first=" +
            (root.Int32Attribute("firstSlideNum") ?? 1) + "|rtl=" +
            (root.BooleanAttribute("rtl") ?? false) + "|title=" +
            (root.BooleanAttribute("showSpecialPlsOnTitleSld") ?? true) + "|notes=" +
            notes.Int64Attribute("cx") + "," + notes.Int64Attribute("cy") +
            "|defaultText=" + (HasProperties(defaults) ? MarkupSignature(defaults) : string.Empty) +
            "|unsupportedChildren=" + string.Join(";", root.Children().ToList()
                .Where(child => child.LocalName is "kinsoku" or "custShowLst" or "photoAlbum" or
                    "custDataLst" or "extLst" or "modifyVerifier" or "smartTags")
                .Select(node => MarkupSignature(node)));
    }

    private static int CountUnmappedPowerPointRootSettings(PowerPointPartRef presentation) =>
        DefaultPowerPointRootSettings.Value.Contains(PowerPointRootSettingsSignature(presentation.Root)) ? 0 : 1;

    private static readonly Lazy<HashSet<string>> DefaultPowerPointMasterColorMaps = new(() => {
        using PowerPointDocument deck = PowerPointDocument.Create();
        using PowerPointDocument dark = PowerPointDocument.Create(new PowerPointCreateOptions { Theme = OfficeTheme.Dark });
        return new HashSet<string>(MasterParts(deck.PresentationPartRef).Concat(MasterParts(dark.PresentationPartRef))
            .Select(master => MarkupSignature(master.Root.Child(Presentation, "clrMap")) ?? string.Empty), StringComparer.Ordinal);
    });

    private static readonly Lazy<HashSet<string>> DefaultPowerPointMasterTextStyles = new(() =>
        ReadGeneratedPowerPointDefaults(deck => MasterParts(deck.PresentationPartRef)
            .Select(master => MarkupSignature(master.Root.Child(Presentation, "txStyles")) ?? string.Empty)));

    private static readonly Lazy<HashSet<string>> DefaultPowerPointMasterMetadata = new(() =>
        ReadGeneratedPowerPointDefaults(deck => MasterParts(deck.PresentationPartRef).Select(master => MasterMetadataSignature(master.Root))));

    private static readonly Lazy<HashSet<string>> DefaultPowerPointThemes = new(() =>
        ReadGeneratedPowerPointDefaults(deck => ThemeSignatures(deck.PresentationPartRef)));

    private static IEnumerable<PowerPointPartRef> MasterParts(PowerPointPartRef presentation) =>
        presentation.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType);

    private static IEnumerable<PowerPointPartRef> LayoutParts(PowerPointPartRef master) =>
        master.RelatedParts(PowerPointPartRef.SlideLayoutRelationshipType);

    private static IEnumerable<string?> ThemeSignatures(PowerPointPartRef presentation) {
        yield return ThemeSignature(presentation);
        yield return ThemeSignature(presentation.RelatedPart(NotesMasterRelationship));
        yield return ThemeSignature(presentation.RelatedPart(HandoutMasterRelationship));
        foreach (PowerPointPartRef master in MasterParts(presentation)) yield return ThemeSignature(master);
    }

    private static string? ThemeSignature(PowerPointPartRef part) =>
        MarkupSignature(part.RelatedPart(PowerPointPartRef.ThemeRelationshipType).Root);

    private static int CountUnmappedPowerPointThemes(PowerPointPartRef presentation) {
        if (presentation.IsNone) return 0;
        int changedThemes = ThemeSignatures(presentation)
            .Count(xml => xml != null && !DefaultPowerPointThemes.Value.Contains(xml));
        int overrides = presentation.RelatedParts(PowerPointPartRef.SlideRelationshipType).Count(slide =>
            HasThemeOverride(slide) || HasThemeOverride(slide.RelatedPart(NotesSlideRelationship))) +
            MasterParts(presentation).Sum(master => LayoutParts(master).Count(HasThemeOverride));
        return changedThemes + overrides;
    }

    private static bool HasThemeOverride(PowerPointPartRef part) {
        OfficeXmlNode colorMap = part.Root.Child(Presentation, "clrMapOvr");
        return part.RelatedPart(ThemeOverrideRelationship).Root.Exists || colorMap.HasAttributes ||
            colorMap.Children().ToList().Any(child => !child.Is(Drawing, "masterClrMapping"));
    }

    private static int CountUnmappedPowerPointEmbeddedFonts(PowerPointPartRef presentation) =>
        presentation.Root.ContentDescendants(Presentation, "embeddedFont").Count;

    private static string MasterMetadataSignature(OfficeXmlNode master) => string.Join(";",
        master.Attributes().Concat(master.Child(Presentation, "cSld").Attributes())
            .Select(attribute => attribute.NamespaceUri + "|" + attribute.LocalName + "|" + attribute.Value)
            .OrderBy(value => value, StringComparer.Ordinal));

    private static int CountUnmappedPowerPointNotesMaster(PowerPointPartRef presentation) {
        OfficeXmlNode notes = presentation.RelatedPart(NotesMasterRelationship).Root;
        return notes.IsNone || string.Equals(MarkupSignature(notes, includeNamespaceDeclarations: true),
            DefaultPowerPointNotesMasterXml.Value, StringComparison.Ordinal) ? 0 : 1;
    }

    private static int CountUnmappedPowerPointNotesSlides(IReadOnlyList<PowerPointPartRef> slides) {
        int count = 0;
        foreach (PowerPointPartRef slide in slides) {
            OfficeXmlNode notes = slide.RelatedPart(NotesSlideRelationship).Root;
            if (notes.IsNone) continue;
            if (SlideBackground(notes).Exists || notes.ContentDescendants(Presentation, "sp").Any(HasAuthoredNotesShape) ||
                notes.ContentDescendants(Presentation, "cxnSp").Count != 0 ||
                notes.ContentDescendants(Presentation, "grpSp").Count != 0 ||
                notes.ContentDescendants(Presentation, "pic").Count != 0 ||
                notes.ContentDescendants(Presentation, "graphicFrame").Count != 0 ||
                notes.BooleanAttribute("showMasterSp") == false || notes.BooleanAttribute("showMasterPhAnim") == false) {
                count++;
            }
        }
        return count;
    }

    private static bool HasAuthoredNotesShape(OfficeXmlNode shape) {
        OfficeXmlNode placeholder = Placeholder(shape, "nvSpPr");
        OfficeXmlNode text = shape.Child(Presentation, "txBody");
        OfficeXmlNode properties = shape.Child(Presentation, "spPr");
        return placeholder.IsNone || placeholder.Attribute("type") != "body" &&
            text.ContentDescendants(Drawing, "t").Any(node => !string.IsNullOrWhiteSpace(node.InnerText)) ||
            properties.Exists && (HasUnmappedPowerPointShapeAppearance(properties) ||
                HasProperties(properties) && !DefaultPowerPointNotesShapeProperties.Value.Contains(MarkupSignature(properties)!)) ||
            shape.Child(Presentation, "style").Exists || HasProperties(text.Child(Drawing, "bodyPr"));
    }

    private static int CountUnmappedPowerPointHandoutMaster(PowerPointPartRef presentation) =>
        CountChangedMarkup(presentation.RelatedPart(HandoutMasterRelationship).Root, DefaultPowerPointHandoutMasterXml);

    private static OfficeXmlNode ShowProperties(PowerPointPartRef presentation) =>
        presentation.RelatedPart(ShowPropertiesRelationship).Root.Child(Presentation, "showPr");

    private static int CountUnmappedPowerPointShowProperties(PowerPointPartRef presentation) =>
        CountChangedMarkup(ShowProperties(presentation), DefaultPowerPointShowPropertiesXml);

    private static int CountUnmappedPowerPointDocumentProperties(PowerPointPartRef presentation) =>
        presentation.RelatedPart(ShowPropertiesRelationship).Root.Children().ToList().Count(child => !child.Is(Presentation, "showPr"));

    private static int CountUnmappedPowerPointViewProperties(PowerPointPartRef presentation) =>
        CountChangedMarkup(presentation.RelatedPart(ViewPropertiesRelationship).Root, DefaultPowerPointViewPropertiesXml);

    private static int CountChangedMarkup(OfficeXmlNode node, Lazy<string?> baseline) =>
        node.IsNone || string.Equals(MarkupSignature(node), baseline.Value, StringComparison.Ordinal) ? 0 : 1;

    private static string? MarkupSignature(OfficeXmlNode node, bool includeNamespaceDeclarations = false) {
        if (node.IsNone) return null;
        // Compare expanded names and content. The owned writer can spell namespace declarations differently.
        XElement root = XElement.Parse(Encoding.UTF8.GetString(node.OuterXml()));
        var signature = new StringBuilder();
        using var reader = root.CreateReader();
        while (reader.Read()) {
            switch (reader.NodeType) {
                case System.Xml.XmlNodeType.Element:
                    signature.Append('<').Append('{').Append(reader.NamespaceURI).Append('}').Append(reader.LocalName);
                    while (reader.MoveToNextAttribute()) {
                        if (!includeNamespaceDeclarations && reader.NamespaceURI == "http://www.w3.org/2000/xmlns/") continue;
                        signature.Append(' ').Append('{').Append(reader.NamespaceURI).Append('}').Append(reader.LocalName)
                            .Append('=').Append(reader.Value.Length).Append(':').Append(reader.Value);
                    }
                    reader.MoveToElement();
                    signature.Append('>');
                    if (reader.IsEmptyElement) signature.Append("</>");
                    break;
                case System.Xml.XmlNodeType.EndElement:
                    signature.Append("</>");
                    break;
                case System.Xml.XmlNodeType.Text:
                case System.Xml.XmlNodeType.CDATA:
                case System.Xml.XmlNodeType.SignificantWhitespace:
                    signature.Append(reader.Value.Length).Append(':').Append(reader.Value);
                    break;
            }
        }
        return signature.ToString();
    }

    private static bool MapPowerPointMasterAndLayout(PowerPointSlide sourceSlide, PowerPointPartRef slide, OdpDocument target, OdpSlide targetSlide,
        Dictionary<(PowerPointPartRef Master, string Shapes), string> masterNames, Dictionary<PowerPointPartRef, string> layoutNames,
        HashSet<PowerPointPartRef> solidMasters, ref int mappedMasters, ref int mappedLayouts, ref int mappedMasterBackgrounds,
        ref int approximatedMasterLayouts, out bool suppressInheritedBackground, Action<(OdpMasterPage Page, PowerPointShape[] Shapes)> addShapes) {
        suppressInheritedBackground = false;
        PowerPointPartRef layout = slide.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
        PowerPointPartRef master = layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
        if (master.IsNone) return false;
        if (HasUnmappedMasterOrLayoutContent(master, layout)) approximatedMasterLayouts++;

        // The members of a group come after it.
        PowerPointShape[] shapes = sourceSlide.EnumerateShownInheritedShapes().Where(static shape => shape is not PowerPointGroupShape).ToArray();
        // Light words need a dark background, so slides with a light and a dark one don't share them.
        OfficeColor? background = TryGetDirectMasterBackground(master, out _) && !SlideBackground(slide.Root).Exists && !SlideBackground(layout.Root).Exists ? sourceSlide.GetBackgroundColors().Color
            : sourceSlide.GetBackground() is { Kind: PowerPointSlideBackgroundKind.SolidColor, Color: { A: 255 } own } ? own : null;
        bool dark = shapes.Any(static shape => shape is PowerPointTextBox or PowerPointTable) && background is { } shown && !IsLight(shown);
        var key = (master, (dark ? "dark|" : string.Empty) + string.Join("|", shapes.Select(static shape => shape.OwnerPartRef.Name + "#" + shape.XmlElement.Node.ToString(System.Globalization.CultureInfo.InvariantCulture))));
        if (!masterNames.TryGetValue(key, out string? masterName)) {
            OdpMasterPage targetMaster = masterNames.Count == 0
                ? target.MasterPages[0]
                : target.AddMasterPage("Master" + (masterNames.Count + 1));
            masterName = targetMaster.Name;
            masterNames.Add(key, masterName);
            if (shapes.Length > 0) addShapes((targetMaster, shapes));
            if (TryGetDirectMasterBackground(master, out OdfColor color)) {
                targetMaster.BackgroundColor = color;
                if (solidMasters.Add(master)) mappedMasterBackgrounds++;
            }
        }
        targetSlide.MasterPageName = masterName;
        mappedMasters++;
        if (!layoutNames.TryGetValue(layout, out string? layoutName)) {
            layoutName = layoutNames.Count == 0
                ? target.Layouts[0].Name
                : target.AddLayout("Layout" + (layoutNames.Count + 1)).Name;
            layoutNames.Add(layout, layoutName);
        }
        targetSlide.LayoutName = layoutName;
        mappedLayouts++;
        bool overrideBackground = SlideBackground(slide.Root).Exists || SlideBackground(layout.Root).Exists;
        suppressInheritedBackground = solidMasters.Contains(master) && overrideBackground;
        return solidMasters.Contains(master) && !overrideBackground;
    }

    private static bool HasUnmappedMasterOrLayoutContent(PowerPointPartRef master, PowerPointPartRef layout) =>
        HasDrawingContent(master.Root) || HasDrawingContent(layout.Root) || HasAuthoredPowerPointLayoutContent(layout) ||
        HasAuthoredPowerPointMasterContent(master) ||
        SlideBackground(master.Root).Exists && !TryGetDirectMasterBackground(master, out _) || SlideBackground(layout.Root).Exists;

    private static OfficeXmlNode SlideBackground(OfficeXmlNode root) => root.Child(Presentation, "cSld").Child(Presentation, "bg");

    private static bool TryGetDirectMasterBackground(PowerPointPartRef master, out OdfColor color) {
        OfficeXmlNode properties = SlideBackground(master.Root).Child(Presentation, "bgPr");
        if (!properties.HasAttributes && properties.Children().Count == 1 && IsDirectRgbFill(properties.FirstChild) &&
            OdfColor.TryParse(properties.FirstChild.FirstChild.Attribute("val"), out color)) return true;
        color = default;
        return false;
    }

    private static bool HasDrawingContent(OfficeXmlNode root) => root.Child(Presentation, "cSld").Child(Presentation, "spTree")
        .Children().ToList().Any(child => !child.Is(Presentation, "nvGrpSpPr") && !child.Is(Presentation, "grpSpPr"));

    private static bool HasAuthoredPowerPointMasterContent(PowerPointPartRef master) {
        OfficeXmlNode root = master.Root;
        return !DefaultPowerPointMasterColorMaps.Value.Contains(MarkupSignature(root.Child(Presentation, "clrMap")) ?? string.Empty) ||
            !DefaultPowerPointMasterTextStyles.Value.Contains(MarkupSignature(root.Child(Presentation, "txStyles")) ?? string.Empty) ||
            !DefaultPowerPointMasterMetadata.Value.Contains(MasterMetadataSignature(root)) ||
            root.Children().ToList().Any(child => child.LocalName is "transition" or "timing" or "hf");
    }

    private static int CountUnmappedUnusedPowerPointMastersAndLayouts(PowerPointPartRef presentation,
        HashSet<PowerPointPartRef> usedMasters, IReadOnlyDictionary<PowerPointPartRef, string> usedLayouts) {
        int count = 0;
        foreach (PowerPointPartRef master in MasterParts(presentation)) {
            if (!usedMasters.Contains(master) &&
                (HasDrawingContent(master.Root) || HasAuthoredPowerPointMasterContent(master) || SlideBackground(master.Root).Exists)) count++;
            foreach (PowerPointPartRef layout in LayoutParts(master)) {
                if (!usedLayouts.ContainsKey(layout) &&
                    (HasAuthoredPowerPointLayoutContent(layout) || SlideBackground(layout.Root).Exists)) count++;
            }
        }
        return count;
    }

    private static bool HasAuthoredPowerPointLayoutContent(PowerPointPartRef layout) =>
        MarkupSignature(layout.Root) is { } source && !DefaultPowerPointLayoutXml.Value.Contains(source);

    private static readonly Lazy<(string Master, string Layout)> DefaultOdpMasterLayoutNames = new(() => {
        OdpDocument baseline = OdpDocument.Create();
        baseline.AddSlide("Baseline");
        return (baseline.MasterPages[0].Name, baseline.Layouts[0].Name);
    });

    private static int CountUnmappedOdpMasterLayouts(OdpDocument source, ISet<XElement> shownMasterShapes) {
        IReadOnlyList<OdpMasterPage> masters = source.MasterPages;
        IReadOnlyList<OdpPresentationLayout> layouts = source.Layouts;
        if (masters.Count == 0 && layouts.Count == 0) return 0;
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        XNamespace presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XDocument styles = source.Package.GetXml("styles.xml");
        bool hasContent = styles.Descendants(style + "master-page").Any(master => master.Elements().Any(element =>
                element.Name.Namespace != OdfNamespaces.Draw || element.Attribute(OdfNamespaces.Presentation + "class") != null ||
                !element.DescendantsAndSelf().Any(shownMasterShapes.Contains))) ||
            styles.Descendants(style + "presentation-page-layout").Any(layout =>
                layout.Elements(presentation + "placeholder").Any() || layout.Elements().Any(element =>
                    element.Name != presentation + "placeholder"));
        bool hasUnsupportedAttributes = styles.Descendants(style + "master-page").Any(master =>
            master.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                attribute.Name != style + "name" && attribute.Name != style + "page-layout-name" &&
                attribute.Name != draw + "style-name")) ||
            styles.Descendants(style + "presentation-page-layout").Any(layout =>
                layout.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != style + "name"));
        XNamespace fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
        XElement[] pageLayouts = styles.Descendants(style + "page-layout").ToArray();
        var pageLayoutNames = new HashSet<string>(pageLayouts
            .Select(layout => (string?)layout.Attribute(style + "name"))
            .Where(name => name != null).Select(name => name!), StringComparer.Ordinal);
        bool hasUnsupportedPageLayout = pageLayouts.Length > 1 || pageLayouts.Any(layout => {
            XElement? properties = layout.Element(style + "page-layout-properties");
            return layout.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != style + "name") ||
                properties == null || properties.HasElements ||
                properties.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != fo + "page-width" && attribute.Name != fo + "page-height" &&
                    !(attribute.Name == style + "print-orientation" && attribute.Value == "landscape") &&
                    !(attribute.Name == fo + "margin" && IsZeroOdfPageMargin(attribute.Value)));
        });
        bool hasUnknownPageLayoutReference = styles.Descendants(style + "master-page").Any(master => {
            string? name = (string?)master.Attribute(style + "page-layout-name");
            return !string.IsNullOrWhiteSpace(name) && !pageLayoutNames.Contains(name!);
        });
        bool hasUnsupportedBackground = styles.Descendants(style + "master-page").Any(master => {
            string? styleName = (string?)master.Attribute(draw + "style-name");
            if (styleName == null) return false;
            XElement? properties = EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage,
                styleName, style + "drawing-page-properties", "styles.xml");
            if (properties == null) return false;
            string? fill = (string?)properties.Attribute(draw + "fill");
            if (fill != null && fill != "none" && fill != "solid") return true;
            if (fill == "solid" && !OdfColor.TryParse((string?)properties.Attribute(draw + "fill-color"), out _))
                return true;
            return properties.Attributes().Any(attribute => attribute.Name != draw + "fill" &&
                attribute.Name != draw + "fill-color");
        });
        var referencedMasters = new HashSet<string>(source.Slides.Select(slide => slide.MasterPageName)
            .Where(name => !string.IsNullOrWhiteSpace(name)).Select(name => name!), StringComparer.Ordinal);
        bool hasUnprojectedBackground = styles.Descendants(style + "master-page").Any(master => {
            string? name = (string?)master.Attribute(style + "name");
            if (name == null || referencedMasters.Contains(name)) return false;
            string? styleName = (string?)master.Attribute(draw + "style-name");
            if (styleName == null) return false;
            XElement? properties = EffectiveOdfStyleProperties(source, OdfStyleFamily.DrawingPage,
                styleName, style + "drawing-page-properties", "styles.xml");
            string? fill = (string?)properties?.Attribute(draw + "fill");
            return (fill == null || fill == "solid") &&
                OdfColor.TryParse((string?)properties?.Attribute(draw + "fill-color"), out _);
        });
        bool hasAuthoredNames = masters.Count == 1 &&
            !string.Equals(masters[0].Name, DefaultOdpMasterLayoutNames.Value.Master, StringComparison.Ordinal) ||
            layouts.Count == 1 &&
            !string.Equals(layouts[0].Name, DefaultOdpMasterLayoutNames.Value.Layout, StringComparison.Ordinal);
        return hasContent || hasUnsupportedAttributes || hasUnsupportedPageLayout ||
            hasUnknownPageLayoutReference || hasUnsupportedBackground || hasUnprojectedBackground ||
            hasAuthoredNames || masters.Count > 1 || layouts.Count > 1
            ? masters.Count + layouts.Count
            : 0;
    }

    private static int CountUnmappedOdpHandoutMasters(OdpDocument source) =>
        source.Package.GetXml("styles.xml").Descendants(
            XName.Get("handout-master", "urn:oasis:names:tc:opendocument:xmlns:style:1.0")).Count();

    private static bool IsZeroOdfPageMargin(string value) =>
        !string.IsNullOrWhiteSpace(value) && OdfLength.Parse(value).TryToPoints(out double points) &&
        points == 0D;
}
