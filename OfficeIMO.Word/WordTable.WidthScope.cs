using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public partial class WordTable {
        private sealed class LayoutSectionScope {
            internal LayoutSectionScope(WordSection section) { Section = section; }
            internal WordSection Section { get; }
        }

        private static readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<int, WordSection>> LayoutSectionsByTree = new();
        private static readonly ConditionalWeakTable<object, LayoutSectionScope> LayoutSectionsByElement = new();

        /// <summary>
        /// Retains a known layout section when a header or footer is shared by sections with different geometry.
        /// </summary>
        internal void SetLayoutSection(WordSection section) {
            bool running = FindRunningStory().Exists;
            if (TableNode.Tree is { } tree) {
                if (running) LayoutSectionsByTree.GetOrCreateValue(tree)[TableNode.Node] = section;
                else if (LayoutSectionsByTree.TryGetValue(tree, out Dictionary<int, WordSection>? sections)) sections.Remove(TableNode.Node);
            } else if (TableNode.SdkElement is { } element) {
                LayoutSectionsByElement.Remove(element);
                if (running) LayoutSectionsByElement.Add(element, new LayoutSectionScope(section));
            }
        }

        private WordSection? GetLayoutSection() {
            if (TableNode.Tree is { } tree) {
                return LayoutSectionsByTree.TryGetValue(tree, out Dictionary<int, WordSection>? sections) &&
                    sections.TryGetValue(TableNode.Node, out WordSection? section) ? section : null;
            }
            return TableNode.SdkElement is { } element && LayoutSectionsByElement.TryGetValue(element, out LayoutSectionScope? scope)
                ? scope.Section : null;
        }

        private OfficeXmlNode FindRunningStory() {
            for (OfficeXmlNode ancestor = TableNode.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if (ancestor.Is(W, "hdr") || ancestor.Is(W, "ftr")) return ancestor;
            }
            return default;
        }

        private OfficeXmlNode GetWidthHostCell() => TableNode.Parent.AncestorOrSelf(W, "tc");

        private int EstimateContainingCellContentWidthInDxa() {
            OfficeXmlNode cell = GetWidthHostCell();
            if (cell.Exists && EstimateCellContentWidthInDxa(_document, cell) is int width && width > 0) return width;
            return EstimateContentAreaWidthInDxa();
        }

        /// <summary>Resolves the section whose content area determines the table's page geometry.</summary>
        private WordSection? ResolveOwningSection() {
            List<WordSection> sections = _document.Sections;
            if (sections.Count == 0) return null;
            OfficeXmlNode story = FindRunningStory();
            if (story.IsNone && sections.Count == 1) return sections[0];
            WordPartView? main = WordPackageView.For(_document).Main;
            if (story.Exists && main != null) {
                bool header = story.Is(W, "hdr");
                string type = header ? WordPackageView.HeaderRelationshipType : WordPackageView.FooterRelationshipType;
                foreach (WordPartRelationship relationship in main.Relationships) {
                    if (relationship.Type != type || main.GetPartById(relationship.Id)?.Root != story) continue;
                    List<WordSection> owners = WordStoryLayoutResolver.GetOwners(_document, relationship.Id, header);
                    WordSection? scope = GetLayoutSection();
                    if (scope != null && owners.Contains(scope)) return scope;
                    if (owners.Count == 0) return null;
                    int width = GetSectionTextWidth(owners[0]);
                    return owners.All(section => GetSectionTextWidth(section) == width) ? owners[0] : null;
                }
            }
            OfficeXmlNode body = main?.Root.WChild("body") ?? default;
            if (body.IsNone || sections.Count == 1) return sections[0];
            OfficeXmlNode owner = TableNode;
            while (owner.Parent.Exists && owner.Parent != body) owner = owner.Parent;
            int index = 0;
            foreach (OfficeXmlNode element in body.Children()) {
                if (element == owner) return sections[Math.Min(index, sections.Count - 1)];
                if (element.Is(W, "p") && element.WChild("pPr").WChild("sectPr").Exists && index < sections.Count - 1) index++;
            }
            return sections[0];
        }

        private static int GetSectionTextWidth(WordSection section) =>
            Math.Max(0, (int)(checked((uint?)(section.PageSetup.Size.Width?.ToTwips())) ?? checked((uint)(WordPageSizes.A4.Width.ToTwips())))
                - (int)checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())) - (int)checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));

        private int? GetUnscopedStoryGridWidth() {
            if (FindRunningStory().IsNone || ResolveOwningSection() != null) return null;
            long width = 0;
            foreach (OfficeXmlNode column in TableNode.WChild("tblGrid").WElements("gridCol")) {
                if (!int.TryParse(column.WAttr("w"), out int value) || value <= 0) return null;
                width += value;
            }
            return width > 0 && width <= int.MaxValue ? (int)width : null;
        }
    }
}
