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
            if (!tableCell.IsNone) {
                return CreateWordTableCell(document, tableCell);
            }

            OfficeXmlNode topLevel = GetTopLevelContainer(paragraph);
            if (topLevel.Is(W, "hdr")) return FindHeader(document, topLevel);
            if (topLevel.Is(W, "ftr")) return FindFooter(document, topLevel);
            if (topLevel.Is(W, "body")) return FindSection(document, paragraph);
            return null;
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
            if (!sectionProps.IsNone) {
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
            OfficeXmlNode root = paragraph;
            while (!child.IsNone && !child.Parent.Is(W, "body")) {
                root = child;
                child = child.Parent;
            }
            if (child.IsNone) {
                // A paragraph split at a page or column break stays in the section of the paragraph it came from.
                OfficeXmlNode source = WordComplexFieldRunVisibility.FragmentSource(root);
                return source.IsNone ? null : FindBodySection(document, source);
            }

            List<WordSection> sections = document.SectionList;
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

        private bool TryResolveOwnedBodyParent(out WordSection? section) {
            section = null;
            if (OwnedModel == null) return false;
            OfficeXmlNode paragraph = ParagraphNode;
            foreach (OfficeXmlNode ancestor in paragraph.Ancestors()) {
                if (ancestor.NamespaceId != W) continue;
                if (ancestor.LocalName is "tc" or "txbxContent") return false;
                if (ancestor.LocalName == "body") {
                    section = FindBodySection(_document, paragraph);
                    return true;
                }
            }
            return false;
        }

        private static OfficeXmlNode GetBodyChildContainer(OfficeXmlNode element) {
            OfficeXmlNode current = element;
            while (!current.IsNone && !current.Parent.Is(W, "body")) {
                current = current.Parent;
            }

            return current;
        }

        private static WordHeader? FindHeader(WordDocument document, OfficeXmlNode header) {
            foreach (var section in document.Sections) {
                if (section.Headers.Default != null && section.Headers.Default.StoryRoot == header) {
                    return section.Headers.Default;
                }

                if (section.Headers.Even != null && section.Headers.Even.StoryRoot == header) {
                    return section.Headers.Even;
                }

                if (section.Headers.First != null && section.Headers.First.StoryRoot == header) {
                    return section.Headers.First;
                }
            }

            return null;
        }

        private static WordFooter? FindFooter(WordDocument document, OfficeXmlNode footer) {
            foreach (var section in document.Sections) {
                if (section.Footers.Default != null && section.Footers.Default.StoryRoot == footer) {
                    return section.Footers.Default;
                }

                if (section.Footers.Even != null && section.Footers.Even.StoryRoot == footer) {
                    return section.Footers.Even;
                }

                if (section.Footers.First != null && section.Footers.First.StoryRoot == footer) {
                    return section.Footers.First;
                }
            }

            return null;
        }
    }
}
