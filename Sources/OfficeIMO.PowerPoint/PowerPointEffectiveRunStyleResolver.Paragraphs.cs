using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointEffectiveRunStyleResolver {
        /// <summary>Resolves the paragraph formatting a slide shows, including what its placeholder and master supply.</summary>
        internal static PowerPointEffectiveParagraphStyle ResolveParagraphFormatting(PowerPointParagraph paragraph, PowerPointTextBox textBox) =>
            new PowerPointEffectiveParagraphStyle(ParagraphPropertySources(paragraph, textBox));

        /// <summary>A paragraph attribute, including what the list styles, placeholder and master supply.</summary>
        internal static string? ResolveParagraphAttribute(PowerPointParagraph paragraph, PowerPointTextBox textBox, string attribute) =>
            ResolveAttribute(ParagraphPropertySources(paragraph, textBox), attribute);

        /// <summary>The left margin and first-line indent, in EMU, of a paragraph that states neither.</summary>
        internal static (int LeftMargin, int Indent) ResolveInheritedIndent(PowerPointTextBox textBox, int level) {
            List<OfficeXmlNode> sources = InheritedParagraphPropertySources(textBox, level);
            return (ResolveValue(sources, static source => source.Int32Attribute("marL")) ?? 0,
                ResolveValue(sources, static source => source.Int32Attribute("indent")) ?? 0);
        }

        // Nearest source first; the paragraph's own properties always lead, even when absent.
        private static List<OfficeXmlNode> ParagraphPropertySources(PowerPointParagraph paragraph, PowerPointTextBox textBox) {
            OfficeXmlNode properties = paragraph.PropertiesElement;
            List<OfficeXmlNode> sources = InheritedParagraphPropertySources(textBox, ParagraphLevel(properties));
            sources.Insert(0, properties);
            return sources;
        }

        private static List<OfficeXmlNode> InheritedParagraphPropertySources(PowerPointTextBox textBox, int level) {
            var sources = new List<OfficeXmlNode>();
            sources.AddRange(FindParagraphProperties(TextBoxListStyle(textBox), level));
            foreach (OfficeXmlNode shape in EnumerateTextColorShapes(textBox).Skip(1)) {
                AddPlaceholderParagraphProperties(sources, shape, level);
            }
            sources.AddRange(FindInheritedParagraphProperties(TextBoxMasterStyle(textBox),
                PresentationTextDefaults(TextBoxSlide(textBox)), level));
            return sources;
        }

        private static void AddPlaceholderParagraphProperties(List<OfficeXmlNode> sources, OfficeXmlNode shape, int level) {
            OfficeXmlNode body = shape.Child(Presentation, "txBody");
            sources.Add(PlaceholderParagraphProperties(body, level));
            sources.AddRange(FindParagraphProperties(body.Child(Drawing, "lstStyle"), level));
        }

        /// <summary>
        /// The formatting text of a level takes from the layout and master placeholders it follows, the master text styles
        /// and the presentation's text defaults, read from the roots of those parts.
        /// </summary>
        internal static PowerPointEffectiveParagraphStyle ResolveInheritedParagraphFormatting(PowerPointPlaceholderKey placeholder, int level,
            OfficeXmlNode layoutRoot, OfficeXmlNode masterRoot, OfficeXmlNode presentationDefaults) {
            var sources = new List<OfficeXmlNode>();
            if (placeholder.Exists) {
                (OfficeXmlNode layoutShape, OfficeXmlNode masterShape) = FindInheritedPlaceholders(placeholder, layoutRoot, masterRoot);
                AddPlaceholderParagraphProperties(sources, layoutShape, level);
                AddPlaceholderParagraphProperties(sources, masterShape, level);
            }
            sources.AddRange(FindInheritedParagraphProperties(
                masterRoot.Child(Presentation, "txStyles").Child(Presentation, MasterTextStyleName(placeholder)), presentationDefaults, level));
            return new PowerPointEffectiveParagraphStyle(sources);
        }

        /// <summary>The formatting a list style gives a level.</summary>
        internal static PowerPointEffectiveParagraphStyle ResolveListStyleFormatting(OfficeXmlNode listStyle, int level) =>
            new PowerPointEffectiveParagraphStyle(FindParagraphProperties(listStyle, level).ToArray());

        /// <summary>The autofit choice (<c>noAutofit</c>, <c>normAutofit</c> or <c>spAutoFit</c>) of the shape, or of the layout or master placeholder it follows.</summary>
        internal static OfficeXmlNode ResolveAutoFit(PowerPointTextBox textBox, out bool inherited) {
            inherited = false;
            foreach (OfficeXmlNode shape in EnumerateTextColorShapes(textBox)) {
                foreach (OfficeXmlNode child in shape.Child(Presentation, "txBody").Child(Drawing, "bodyPr").Children()) {
                    if (child.NamespaceId == Drawing && child.LocalName is "noAutofit" or "normAutofit" or "spAutoFit") return child;
                }
                inherited = true;
            }
            return default;
        }

        /// <summary>Reads a text body setting from the shape, or from the layout or master placeholder it follows.</summary>
        internal static string? ResolveBodyAttribute(PowerPointTextBox textBox, string attribute) {
            foreach (OfficeXmlNode shape in EnumerateTextColorShapes(textBox)) {
                if (shape.Child(Presentation, "txBody").Child(Drawing, "bodyPr").Attribute(attribute) is { } value) return value;
            }
            return null;
        }
    }
}
