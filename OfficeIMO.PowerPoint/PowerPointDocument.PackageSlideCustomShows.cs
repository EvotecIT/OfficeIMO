using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private sealed record SlideCustomShowPruning(
            OfficeXmlNode List, List<OfficeXmlNode> Entries, List<OfficeXmlNode> EmptyShows, List<CustomShowLinkEdit>? LinkEdits);

        private bool TryPlanPackageSlideCustomShows(OfficeOpcEditablePackage package, PackageSlideList slides, string relationship,
            out SlideCustomShowPruning? plan) =>
            TryPlanPackageSlideCustomShows(package, slides, id => string.Equals(id, relationship, StringComparison.Ordinal), out plan);

        private bool TryPlanPackageSlideCustomShows(OfficeOpcEditablePackage package, PackageSlideList slides, Func<string, bool> removesSlide,
            out SlideCustomShowPruning? plan) {
            plan = null;
            OfficeXmlTree presentation = slides.Presentation;
            int listNode = presentation.FindChild(presentation.Root, CustomShowNamespace, "custShowLst");
            if (listNode == OfficeXmlTree.NoNode) return true;
            if (presentation.HasCommentsOrInstructions()) return false;
            var list = new OfficeXmlNode(presentation, listNode);

            // Compatibility branches can contain surviving slide entries. Keep their wrapper untouched.
            var showsWithAlternateSlides = new HashSet<OfficeXmlNode>();
            foreach (OfficeXmlNode alternate in list.Descendants(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                if (IsInsideCustomShowExtension(alternate, list)) continue;
                foreach (OfficeXmlNode entry in alternate.ContentDescendants(CustomShowNamespace, "sld")) {
                    if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") is not { Length: > 0 } id) continue;
                    if (removesSlide(id)) return false;
                    OfficeXmlNode show = entry.AncestorOrSelf(CustomShowNamespace, "custShow");
                    if (show.Exists) showsWithAlternateSlides.Add(show);
                }
            }

            var entries = new List<OfficeXmlNode>();
            var empty = new List<OfficeXmlNode>();
            var emptiedIds = new HashSet<uint>();
            foreach (OfficeXmlNode show in KnownCustomShowChildren(list, "custShow")) {
                OfficeXmlNode slideList = KnownCustomShowChild(show, "sldLst");
                // The SDK visits all typed descendants, including additional lists from malformed producers.
                if (slideList.NextSiblingNamed(CustomShowNamespace, "sldLst").Exists) return false;
                int before = entries.Count;
                bool retainsSlide = showsWithAlternateSlides.Contains(show);
                foreach (OfficeXmlNode entry in KnownCustomShowChildren(slideList, "sld")) {
                    if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } id && removesSlide(id)) entries.Add(entry);
                    else retainsSlide = true;
                }
                if (before == entries.Count || retainsSlide) continue;

                empty.Add(show);
                try {
                    if (PowerPointCustomShow.ReadId(show) is uint id) emptiedIds.Add(id);
                } catch (Exception exception) when (exception is FormatException or OverflowException) {
                    return false;
                }
            }

            if (entries.Count == 0) return true;
            List<CustomShowLinkEdit>? links = null;
            if (emptiedIds.Count != 0 &&
                !TryPlanOwnedCustomShowLinks(package, PowerPointPartRef.Package(this, slides.Main), emptiedIds, out links)) return false;
            plan = new SlideCustomShowPruning(list, entries, empty, links);
            return true;
        }

        private static bool IsInsideCustomShowExtension(OfficeXmlNode node, OfficeXmlNode list) {
            for (OfficeXmlNode parent = node.Parent; parent.Exists && parent != list; parent = parent.Parent) {
                if (parent.LocalName == "extLst") return true;
            }
            return false;
        }

        private static void ApplyPackageSlideCustomShows(SlideCustomShowPruning plan) {
            if (plan.EmptyShows.Count != 0) plan.List.Tree!.RetainSourceBytes();
            foreach (OfficeXmlNode entry in plan.Entries) entry.Remove();
            foreach (OfficeXmlNode show in plan.EmptyShows) show.Remove();
            if (plan.List.FirstChild.IsNone) plan.List.Remove();
            ApplyOwnedCustomShowLinkEdits(plan.LinkEdits);
        }
    }
}
