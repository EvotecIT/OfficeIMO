using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Resolves the body section containing this paragraph, including paragraphs in nested tables.</summary>
        internal WordSection? GetBodySection() => FindBodySection(_document, ParagraphNode);

        private static object? ResolveParent(WordDocument document, OfficeXmlNode paragraph) {
            if (document == null || paragraph.IsNone) {
                return null;
            }

            var textBox = FindTextBox(document, paragraph);
            if (textBox != null) {
                return textBox;
            }

            OfficeXmlNode tableCell = paragraph.Ancestor(W, "tc");
            if (tableCell.Exists) {
                return CreateWordTableCell(document, tableCell);
            }

            OfficeXmlNode topLevel = GetTopLevelContainer(paragraph);
            if (topLevel.Is(W, "hdr") || topLevel.Is(W, "ftr")) return FindRunningStory(document, topLevel);
            return topLevel.Is(W, "body") ? FindSection(document, paragraph) : null;
        }

        private static WordTextBox? FindTextBox(WordDocument document, OfficeXmlNode paragraph) {
            OfficeXmlNode owner = paragraph.Ancestors().FirstOrDefault(node =>
                node.Is(WordXml.Wps, "txbx") || node.Is(WordXml.V, "textbox"));
            if (owner.IsNone) return null;
            OfficeXmlNode hostRun = owner.Ancestor(W, "r");
            OfficeXmlNode hostParagraph = hostRun.Ancestor(W, "p");
            if (hostParagraph.IsNone) return null;
            OfficeXmlNode occurrence = owner.Is(WordXml.V, "textbox") ? owner : owner.Ancestor(W, "drawing");
            return occurrence.IsNone ? null : new WordTextBox(Wrap(document, hostParagraph, hostRun), occurrence);
        }

        private static WordTableCell? CreateWordTableCell(WordDocument document, OfficeXmlNode tableCell) {
            OfficeXmlNode row = tableCell.Ancestor(W, "tr");
            OfficeXmlNode table = tableCell.Ancestor(W, "tbl");

            if (row.IsNone || table.IsNone) {
                return null;
            }

            var wordTable = new WordTable(document, table);
            var wordRow = new WordTableRow(wordTable, row, document);
            return new WordTableCell(document, wordTable, wordRow, tableCell);
        }

        private static WordSection? FindSection(WordDocument document, OfficeXmlNode paragraph) {
            WordSection? bodySection = FindBodySection(document, paragraph);
            if (bodySection != null) {
                return bodySection;
            }

            OfficeXmlNode sectionProps = GetSectionPropertiesForElement(paragraph);
            if (sectionProps.Exists) {
                foreach (var section in document.Sections) {
                    if (section.SectionNode == sectionProps) {
                        return section;
                    }
                }

                foreach (var section in document.Sections) {
                    if (AreSectionsEquivalent(section.SectionNode, sectionProps)) {
                        return section;
                    }
                }
            }

            if (document.Sections.Count == 1) {
                return document.Sections[0];
            }

            return null;
        }

        private static WordSection? FindBodySection(WordDocument document, OfficeXmlNode paragraph) {
            OfficeXmlNode child = paragraph;
            while (!child.IsNone && !child.Parent.Is(W, "body")) child = child.Parent;
            if (child.IsNone) return null;

            List<WordSection> sections = document.Sections;
            if (sections.Count == 0) return null;
            if (sections.Count == 1) return sections[0];

            int sectionIndex = 0;
            for (OfficeXmlNode item = child.Parent.FirstChild; !item.IsNone; item = item.NextSibling) {
                if (item == child) return sections[sectionIndex];
                if (item.Is(W, "p") && !item.Child(W, "pPr").Child(W, "sectPr").IsNone &&
                    sectionIndex < sections.Count - 1) sectionIndex++;
            }
            return null;
        }

        private static WordHeaderFooter? FindRunningStory(WordDocument document, OfficeXmlNode root) {
            foreach (WordSection section in document.Sections) {
                if (root.Is(W, "hdr")) {
                    if (section.Headers.Default?.StoryRoot == root) return section.Headers.Default;
                    if (section.Headers.Even?.StoryRoot == root) return section.Headers.Even;
                    if (section.Headers.First?.StoryRoot == root) return section.Headers.First;
                } else {
                    if (section.Footers.Default?.StoryRoot == root) return section.Footers.Default;
                    if (section.Footers.Even?.StoryRoot == root) return section.Footers.Even;
                    if (section.Footers.First?.StoryRoot == root) return section.Footers.First;
                }
            }
            return null;
        }

        private static OfficeXmlNode GetTopLevelContainer(OfficeXmlNode node) {
            while (node.Parent.Exists && !node.Is(W, "body") && !node.Is(W, "hdr") && !node.Is(W, "ftr")) node = node.Parent;
            return node;
        }

        private static OfficeXmlNode GetSectionPropertiesForElement(OfficeXmlNode node) {
            OfficeXmlNode body = GetTopLevelContainer(node);
            if (!body.Is(W, "body")) return default;
            if (body == node) {
                for (OfficeXmlNode child = body.LastChild; child.Exists; child = child.PreviousSibling) {
                    OfficeXmlNode boundary = SectionBoundary(child);
                    if (boundary.Exists) return boundary;
                }
                return default;
            }

            while (node.Parent != body) node = node.Parent;
            for (; node.Exists; node = node.NextSibling) {
                OfficeXmlNode boundary = SectionBoundary(node);
                if (boundary.Exists) return boundary;
            }
            return body.WElements("sectPr").LastOrDefault();
        }

        private static OfficeXmlNode SectionBoundary(OfficeXmlNode node) =>
            node.Is(W, "p") ? node.WChild("pPr").WChild("sectPr") : node.Is(W, "sectPr") ? node : default;

        private static bool AreSectionsEquivalent(OfficeXmlNode left, OfficeXmlNode right) =>
            left == right || left.Exists && right.Exists && left.OuterXml().SequenceEqual(right.OuterXml());

        private static string DescribeContainer(OfficeXmlNode container) {
            if (container.Is(W, "body")) return "the document body";
            if (container.Is(W, "hdr")) return "a document header";
            if (container.Is(W, "ftr")) return "a document footer";
            return container.IsNone ? "an unknown container" : container.LocalName;
        }
    }
}
