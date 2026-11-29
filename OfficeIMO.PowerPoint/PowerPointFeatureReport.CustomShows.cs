using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private IReadOnlyList<string> DescribeUnsafeCustomShowStructure() =>
            DescribeUnsafeCustomShowStructure(new LegacyPptWriter
                .LegacyPptWriterSoundCatalog());

        internal IReadOnlyList<string> DescribeUnsafeCustomShowStructure(
            LegacyPptWriter.LegacyPptWriterSoundCatalog soundCatalog) {
            ArgumentNullException.ThrowIfNull(soundCatalog);
            PowerPointPartRef presentation = PresentationPartRef;
            const int p = FeaturePresentation;
            OfficeXmlNode list = presentation.Root.Child(p, "custShowLst");
            if (list.IsNone) return Array.Empty<string>();

            var details = new List<string>();
            if (HasOtherShowAttributes(list)) {
                details.Add("Custom-show list contains unsupported producer attributes.");
            }
            if (HasOtherShowChildren(list, "custShow")) {
                details.Add("Custom-show list contains unsupported producer extension children.");
            }

            List<OfficeXmlNode> shows = list.Children(p, "custShow").ToList();
            var ids = new HashSet<uint>();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < shows.Count; index++) {
                OfficeXmlNode show = shows[index];
                string scope = $"Custom show {index + 1}";
                if (HasOtherShowAttributes(show, "id", "name")) {
                    details.Add(scope + " contains unsupported producer attributes.");
                }
                if (show.UInt32Attribute("id") is not uint id) {
                    details.Add(scope + " has no identifier.");
                } else if (!ids.Add(id)) {
                    details.Add(scope + $" duplicates identifier {id}.");
                }

                string? name = show.Attribute("name");
                if (string.IsNullOrWhiteSpace(name)) {
                    details.Add(scope + " has no name.");
                } else if (!names.Add(name!)) {
                    details.Add(scope + $" duplicates name '{name}'.");
                }

                if (HasOtherShowChildren(show, "sldLst")) {
                    details.Add(scope + " contains unsupported producer extension children.");
                }
                List<OfficeXmlNode> slideLists = show.Children(p, "sldLst").ToList();
                if (slideLists.Count != 1) {
                    details.Add(scope + $" contains {slideLists.Count} slide lists; exactly one is required.");
                }
                OfficeXmlNode slideList = slideLists.FirstOrDefault();
                if (slideList.IsNone) {
                    details.Add(scope + " has no slide list.");
                    continue;
                }
                if (HasOtherShowAttributes(slideList)) {
                    details.Add(scope + " slide list contains unsupported producer attributes.");
                }
                if (HasOtherShowChildren(slideList, "sld")) {
                    details.Add(scope + " slide list contains unsupported producer extension children.");
                }

                List<OfficeXmlNode> entries = slideList.Children(p, "sld").ToList();
                if (entries.Count == 0) {
                    details.Add(scope + " has an empty slide list.");
                }
                for (int entryIndex = 0; entryIndex < entries.Count;
                     entryIndex++) {
                    OfficeXmlNode entry = entries[entryIndex];
                    if (HasOtherShowAttributes(entry, relationshipId: true)) {
                        details.Add(scope + $" slide {entryIndex + 1} contains unsupported producer attributes.");
                    }
                    if (entry.FirstChild.Exists) {
                        details.Add(scope + $" slide {entryIndex + 1} contains unsupported producer extension children.");
                    }
                    string? relationshipId = entry.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (string.IsNullOrWhiteSpace(relationshipId)
                        || !presentation.TryGetRelationship(relationshipId!, out PowerPointRelationship relationship)
                        || relationship.TargetPart.Kind != PowerPointPartKind.Slide
                        || !LoadedSlides.Any(slide => slide.PartRef.Equals(relationship.TargetPart))) {
                        details.Add(scope + $" slide {entryIndex + 1} has an unresolved slide relationship.");
                    }
                }
            }

            using LegacyPptPackageView view = LegacyPptPackageView.Capture(this);
            foreach (PowerPointSlide slide in LoadedSlides) {
                LegacyPptPartView slidePart = view.Part(slide.PartRef.Name);
                // Hyperlinks inside extension metadata define no slide action, as the typed SDK scan didn't see them.
                foreach (OfficeXmlNode hyperlink in slidePart.Root.EveryDescendant()) {
                    if (hyperlink.HasAncestor(LegacyPptXml.A, "extLst") || hyperlink.HasAncestor(LegacyPptXml.P, "extLst")) continue;
                    if (!hyperlink.Is(LegacyPptXml.A, "hlinkClick")
                        && !hyperlink.Is(LegacyPptXml.A, "hlinkHover")
                        && !hyperlink.Is(LegacyPptXml.A, "hlinkMouseOver")) continue;
                    string? action = hyperlink.Attribute("action");
                    if (!PowerPointCustomShowAction.IsCustomShowAction(action)) {
                        LegacyPptWriter.TryRegisterHyperlinkSound(
                            slidePart, hyperlink, soundCatalog,
                            out _, out _);
                        continue;
                    }
                    if (!LegacyPptWriter.TryValidateCustomShowHyperlink(
                            slidePart, hyperlink, soundCatalog,
                            out uint targetId, out _, out _,
                            out string? reason)) {
                        details.Add("A slide contains an unsupported custom-show hyperlink: "
                            + reason);
                    } else if (!ids.Contains(targetId)) {
                        details.Add($"A slide custom-show action targets missing identifier {targetId}.");
                    }
                }
            }

            return details.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }

        private static bool HasOtherShowChildren(OfficeXmlNode element, string expectedName) {
            foreach (OfficeXmlNode child in element.Children()) {
                if (!child.Is(FeaturePresentation, expectedName)) return true;
            }
            return false;
        }

        private static bool HasOtherShowAttributes(OfficeXmlNode element, string? name = null, string? secondName = null, bool relationshipId = false) {
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && (attribute.LocalName == name || attribute.LocalName == secondName)) continue;
                if (attribute.NamespaceUri == "http://schemas.openxmlformats.org/markup-compatibility/2006"
                    && attribute.LocalName is "Ignorable" or "MustUnderstand" or "ProcessContent" or "PreserveElements" or "PreserveAttributes") continue;
                if (relationshipId && attribute.LocalName == "id" && attribute.NamespaceUri is
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships" or "http://purl.oclc.org/ooxml/officeDocument/relationships") continue;
                return true;
            }
            return false;
        }
    }
}
