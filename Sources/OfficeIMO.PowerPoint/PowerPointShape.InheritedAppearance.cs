using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public abstract partial class PowerPointShape {
        /// <summary>
        /// The shape properties an export looks through, in order: those of the shape, then those of the layout and master
        /// placeholder it follows. Editing properties read only the first.
        /// </summary>
        internal IEnumerable<(OfficeXmlNode Properties, PowerPointPartRef Owner)> PropertiesForExport() {
            OfficeXmlNode element = XmlElement;
            if (!element.Is(OfficeXmlNamespaces.PresentationML, "sp") && !element.Is(OfficeXmlNamespaces.PresentationML, "cxnSp")
                && !element.Is(OfficeXmlNamespaces.PresentationML, "pic")) yield break;
            yield return (element.Child(OfficeXmlNamespaces.PresentationML, "spPr"), OwnerPartRef);
            if (OwnerSlide == null) yield break;
            PowerPointPartRef layout = OwnerSlide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            foreach ((OfficeXmlNode shape, PowerPointPartRef owner) in PowerPointEffectiveRunStyleResolver.EnumerateInheritedPlaceholders(element, layout)) {
                yield return (shape.Child(OfficeXmlNamespaces.PresentationML, "spPr"), owner);
            }
        }

        /// <summary>
        /// The element holding the fill the shape shows, and the part its picture belongs to: its own properties, those of its
        /// placeholder, or those of the group whose fill it takes. None when the fill comes from the style or there is none.
        /// </summary>
        internal (OfficeXmlNode Properties, PowerPointPartRef Owner, OfficeXmlNode Group) FillSourceForExport() {
            foreach ((OfficeXmlNode properties, PowerPointPartRef owner) in PropertiesForExport()) {
                if (properties.IsNone || !HasExplicitFillChoice(properties)) continue;
                if (properties.Child(D, "grpFill").IsNone) return (properties, owner, default);
                for (OfficeXmlNode group = XmlElement.Parent; !group.IsNone; group = group.Parent) {
                    if (!group.Is(OfficeXmlNamespaces.PresentationML, "grpSp")) continue;
                    OfficeXmlNode groupProperties = group.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr");
                    if (HasExplicitFillChoice(groupProperties) && groupProperties.Child(D, "grpFill").IsNone) return (groupProperties, OwnerPartRef, group);
                }
                return (properties, owner, default);
            }
            return default;
        }

        /// <summary>
        /// The fill element the shape shows, or none. <paramref name="owner"/> holds its picture, <paramref name="group"/> is the
        /// group it was taken from and <paramref name="placeholder"/> the style color a theme fill refers to.
        /// </summary>
        internal OfficeXmlNode FillForExport(out PowerPointPartRef owner, out OfficeXmlNode group, out OfficeXmlNode placeholder) {
            placeholder = default;
            (OfficeXmlNode properties, owner, group) = FillSourceForExport();
            if (properties.IsNone) {
                placeholder = ShapeStyleReference("fillRef");
                if (OwnerSlide != null) owner = PowerPointThemeScope.For(OwnerSlide.PartRef).FormatPart;
                return ResolveThemeFill();
            }
            for (OfficeXmlNode child = properties.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (IsFillChoice(child)) return child;
            }
            return default;
        }

        /// <summary>The outlines an export looks through, in order: the shape, its placeholders, then the line of the theme its style names.</summary>
        internal IEnumerable<OfficeXmlNode> OutlinesForExport() {
            foreach ((OfficeXmlNode properties, _) in PropertiesForExport()) {
                OfficeXmlNode outline = properties.Child(D, "ln");
                if (!outline.IsNone) yield return outline;
            }
            OfficeXmlNode theme = ResolveThemeOutline();
            if (!theme.IsNone) yield return theme;
        }

        /// <summary>The first outline with a paint of its own; <paramref name="placeholder"/> is the style color a theme line refers to.</summary>
        internal OfficeXmlNode OutlinePaintForExport(out OfficeXmlNode placeholder) {
            placeholder = default;
            OfficeXmlNode theme = ResolveThemeOutline();
            foreach (OfficeXmlNode outline in OutlinesForExport()) {
                if (!HasExplicitFillChoice(outline)) continue;
                if (outline == theme) placeholder = ShapeStyleLineColorChoice(createPlaceholder: false);
                return outline;
            }
            return default;
        }

        /// <summary>
        /// The effect list the shape shows: its own, even an empty one, that of its placeholder, or that of the theme its style
        /// names; <paramref name="placeholder"/> is the style color a theme effect refers to.
        /// </summary>
        internal OfficeXmlNode EffectsForExport(out OfficeXmlNode placeholder) {
            placeholder = default;
            foreach ((OfficeXmlNode properties, _) in PropertiesForExport()) {
                OfficeXmlNode effects = properties.Child(D, "effectLst");
                if (!effects.IsNone) return effects;
                if (!properties.Child(D, "effectDag").IsNone) return default;
            }
            placeholder = ShapeStyleReference("effectRef");
            return ResolveThemeEffectStyle().Child(D, "effectLst");
        }

        /// <summary>The raised edge or depth of the shape, of its own or from the theme, or none.</summary>
        internal OfficeXmlNode DepthForExport() {
            foreach ((OfficeXmlNode properties, _) in PropertiesForExport()) {
                OfficeXmlNode own = properties.Child(D, "sp3d");
                if (!own.IsNone) return Raised(own);
                if (!properties.Child(D, "effectLst").IsNone) return default;
            }
            return Raised(ResolveThemeEffectStyle().Child(D, "sp3d"));

            static OfficeXmlNode Raised(OfficeXmlNode depth) => !depth.Child(D, "bevelT").IsNone || !depth.Child(D, "bevelB").IsNone || (depth.Int64Attribute("extrusionH") ?? 0L) > 0L ? depth : default;
        }

        // The effect style the shape's style reference picks from the theme's format scheme, or none.
        private OfficeXmlNode ResolveThemeEffectStyle() {
            uint? index = ShapeStyleReference("effectRef").UInt32Attribute("idx");
            if (OwnerSlide == null || !index.HasValue || index.Value < 1U) return default;
            uint position = 0;
            foreach (OfficeXmlNode style in PowerPointThemeScope.For(OwnerSlide.PartRef).FormatScheme.Child(D, "effectStyleLst").Children(D, "effectStyle")) {
                if (++position == index.Value) return style;
            }
            return default;
        }

        /// <summary>The element holding the preset or custom geometry the shape shows, or none.</summary>
        internal OfficeXmlNode GeometryPropertiesForExport() {
            foreach ((OfficeXmlNode properties, _) in PropertiesForExport()) {
                if (!properties.Child(D, "prstGeom").IsNone || !properties.Child(D, "custGeom").IsNone) return properties;
            }
            return default;
        }
    }
}
