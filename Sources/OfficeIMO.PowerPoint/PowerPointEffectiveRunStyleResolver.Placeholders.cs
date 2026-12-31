using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointEffectiveRunStyleResolver {
        private static OfficeXmlNode ShapePlaceholder(OfficeXmlNode shape) =>
            shape.Is(Presentation, "sp") ? shape.Child(Presentation, "nvSpPr").Child(Presentation, "nvPr").Child(Presentation, "ph")
                : shape.Is(Presentation, "pic") ? shape.Child(Presentation, "nvPicPr").Child(Presentation, "nvPr").Child(Presentation, "ph")
                : default;

        /// <summary>Enumerates local, layout and master placeholder shapes in native inheritance order.</summary>
        private static IEnumerable<OfficeXmlNode> EnumeratePlaceholderShapes(OfficeXmlNode shape, PowerPointPartRef layout) {
            if (!shape.Is(Presentation, "sp")) return Array.Empty<OfficeXmlNode>();
            return new[] { shape }.Concat(EnumerateInheritedPlaceholders(shape, layout).Select(inherited => inherited.Shape));
        }

        /// <summary>The layout and master placeholders a shape or picture follows, with the part each belongs to.</summary>
        internal static IEnumerable<(OfficeXmlNode Shape, PowerPointPartRef Owner)> EnumerateInheritedPlaceholders(OfficeXmlNode shape, PowerPointPartRef layout) {
            OfficeXmlNode placeholder = ShapePlaceholder(shape);
            if (placeholder.IsNone || layout.IsNone) yield break;
            PowerPointPartRef master = layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
            (OfficeXmlNode layoutShape, OfficeXmlNode masterShape) = FindInheritedPlaceholders(PowerPointPlaceholderKey.Of(placeholder), layout.Root, master.Root);
            if (layoutShape.Exists && layoutShape != shape) yield return (layoutShape, layout);
            if (masterShape.Exists && masterShape != shape) yield return (masterShape, master);
        }

        /// <summary>The layout and master shapes a slide's placeholder follows, each none when there is no single match.</summary>
        internal static (OfficeXmlNode Layout, OfficeXmlNode Master) FindInheritedPlaceholders(PowerPointPlaceholderKey placeholder,
            OfficeXmlNode layoutRoot, OfficeXmlNode masterRoot) {
            OfficeXmlNode layoutShape = FindPlaceholderShape(layoutRoot, placeholder, matchIndex: true);
            PowerPointPlaceholderKey layoutPlaceholder = PowerPointPlaceholderKey.Of(ShapePlaceholder(layoutShape));
            return (layoutShape, FindPlaceholderShape(masterRoot, layoutPlaceholder.Exists ? layoutPlaceholder : placeholder, matchIndex: false));
        }

        private static void AddPlaceholderDefaults(List<OfficeXmlNode> sources, OfficeXmlNode shape, int level) {
            OfficeXmlNode body = shape.Child(Presentation, "txBody");
            if (PlaceholderParagraphProperties(body, level).Child(Drawing, "defRPr") is { Exists: true } defaults)
                sources.Add(defaults);
            sources.AddRange(FindDefaultRunProperties(body.Child(Drawing, "lstStyle"), level));
        }

        private static OfficeXmlNode PlaceholderParagraphProperties(OfficeXmlNode body, int level) {
            foreach (OfficeXmlNode paragraph in body.Children(Drawing, "p")) {
                OfficeXmlNode properties = paragraph.Child(Drawing, "pPr");
                if (ParagraphLevel(properties) == level) return properties;
            }

            return default;
        }

        private static OfficeXmlNode FindPlaceholderShape(OfficeXmlNode root, PowerPointPlaceholderKey source, bool matchIndex) {
            OfficeXmlNode selected = default;
            OfficeXmlNode tree = root.Child(Presentation, "cSld").Child(Presentation, "spTree");
            string type = NormalizePlaceholderType(source.Type);
            foreach (OfficeXmlNode shape in tree.Children(Presentation, "sp")) {
                PowerPointPlaceholderKey candidate = PowerPointPlaceholderKey.Of(ShapePlaceholder(shape));
                if (!candidate.Exists || (matchIndex
                    ? candidate.Index != source.Index
                    : NormalizePlaceholderType(candidate.Type) != type)) continue;
                // Ambiguous source declarations cannot establish an effective inherited value.
                if (selected.Exists) return default;
                selected = shape;
            }

            return selected;
        }

        private static string NormalizePlaceholderType(string? value) => value switch {
            "ctrTitle" => "title",
            // Content placeholders, typed or not, follow the master's body placeholder.
            null or "obj" or "subTitle" => "body",
            { } type => type
        };
    }
}
