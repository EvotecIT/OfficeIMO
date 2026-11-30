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
            var list = new OfficeXmlNode(presentation, listNode);

            var entries = new List<OfficeXmlNode>();
            var empty = new List<OfficeXmlNode>();
            var emptiedIds = new HashSet<uint>();
            foreach (OfficeXmlNode show in KnownCustomShowChildren(list, "custShow")) {
                int before = entries.Count;
                bool retainsContent = false;
                foreach (OfficeXmlNode slideList in KnownCustomShowChildren(show, "sldLst")) {
                    foreach (OfficeXmlNode child in slideList.Children()) {
                        if (!child.Is(CustomShowNamespace, "sld")) retainsContent = true;
                    }
                    foreach (OfficeXmlNode entry in SelectedDrawingContent(slideList)) {
                        if (!entry.Is(CustomShowNamespace, "sld") || LogicalDrawingParent(entry) != slideList) continue;
                        if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } id && removesSlide(id)) entries.Add(entry);
                        else retainsContent = true;
                    }
                }
                if (before == entries.Count || retainsContent) continue;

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

        private static void ApplyPackageSlideCustomShows(SlideCustomShowPruning plan) {
            OfficeXmlTree tree = plan.List.Tree!;
            if (plan.EmptyShows.Count != 0) tree.RetainSourceBytes();
            foreach (OfficeXmlNode entry in plan.Entries) tree.RemoveKeepingAdjacentMarkup(entry.Node);
            foreach (OfficeXmlNode show in plan.EmptyShows) tree.RemoveKeepingAdjacentMarkup(show.Node);
            if (plan.List.FirstChild.IsNone && !tree.HasTrailingMarkup(plan.List.Node))
                tree.RemoveKeepingAdjacentMarkup(plan.List.Node);
            ApplyOwnedCustomShowLinkEdits(plan.LinkEdits);
        }
    }
}
