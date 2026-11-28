using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Resolves the body section containing this paragraph, including paragraphs in nested tables.</summary>
        internal WordSection? GetBodySection() => FindBodySection(_document, ParagraphNode);

        private static object? ResolveParent(WordDocument document, Paragraph paragraph) {
            if (document == null || paragraph == null) {
                return null;
            }

            var textBox = FindTextBox(document, paragraph);
            if (textBox != null) {
                return textBox;
            }

            var tableCell = paragraph.Ancestors<TableCell>().FirstOrDefault();
            if (tableCell != null) {
                return CreateWordTableCell(document, tableCell);
            }

            var topLevel = GetTopLevelContainer(paragraph);
            return topLevel switch {
                Header header => FindHeader(document, header),
                Footer footer => FindFooter(document, footer),
                Body => FindSection(document, paragraph),
                _ => null
            };
        }

        private static WordTextBox? FindTextBox(WordDocument document, Paragraph paragraph) {
            var hostRun = paragraph.Ancestors<Run>()
                .FirstOrDefault(run => run.Descendants<Wps.TextBoxInfo2>().Any() || run.Descendants<V.TextBox>().Any());
            if (hostRun == null) {
                return null;
            }

            var hostParagraph = hostRun.Ancestors<Paragraph>()
                .FirstOrDefault(candidate => !ReferenceEquals(candidate, paragraph));
            if (hostParagraph == null) {
                return null;
            }

            OpenXmlElement? owner = paragraph.Ancestors<OpenXmlElement>()
                .FirstOrDefault(element => element is Wps.TextBoxInfo2 || element is V.TextBox);
            return new WordTextBox(document, hostParagraph, hostRun,
                selectedVmlTextBox: owner as V.TextBox,
                selectedDrawing: owner is Wps.TextBoxInfo2 ? owner.Ancestors<DocumentFormat.OpenXml.Wordprocessing.Drawing>().FirstOrDefault() : null);
        }

        private static WordTableCell? CreateWordTableCell(WordDocument document, TableCell tableCell) {
            var row = tableCell.Ancestors<TableRow>().FirstOrDefault();
            var table = tableCell.Ancestors<Table>().FirstOrDefault();

            if (row == null || table == null) {
                return null;
            }

            var wordTable = new WordTable(document, table, initializeChildren: false);
            var wordRow = new WordTableRow(wordTable, row, document);
            return new WordTableCell(document, wordTable, wordRow, tableCell, ensureCellProperties: false);
        }

        private static WordSection? FindSection(WordDocument document, Paragraph paragraph) {
            WordSection? bodySection = FindBodySection(document, OfficeXmlNode.FromSdk(paragraph));
            if (bodySection != null) {
                return bodySection;
            }

            var sectionProps = GetSectionPropertiesForElement(paragraph);
            if (sectionProps != null) {
                foreach (var section in document.Sections) {
                    if (ReferenceEquals(section._sectionProperties, sectionProps)) {
                        return section;
                    }
                }

                foreach (var section in document.Sections) {
                    if (AreSectionsEquivalent(section._sectionProperties, sectionProps)) {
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

        private static OpenXmlElement? GetBodyChildContainer(OpenXmlElement element) {
            OpenXmlElement? current = element;
            while (current != null && current.Parent is not Body) {
                current = current.Parent;
            }

            return current;
        }

        private static WordHeader? FindHeader(WordDocument document, Header header) {
            foreach (var section in document.Sections) {
                if (section.Headers.Default != null && ReferenceEquals(section.Headers.Default._header, header)) {
                    return section.Headers.Default;
                }

                if (section.Headers.Even != null && ReferenceEquals(section.Headers.Even._header, header)) {
                    return section.Headers.Even;
                }

                if (section.Headers.First != null && ReferenceEquals(section.Headers.First._header, header)) {
                    return section.Headers.First;
                }
            }

            return null;
        }

        private static WordFooter? FindFooter(WordDocument document, Footer footer) {
            foreach (var section in document.Sections) {
                if (section.Footers.Default != null && ReferenceEquals(section.Footers.Default._footer, footer)) {
                    return section.Footers.Default;
                }

                if (section.Footers.Even != null && ReferenceEquals(section.Footers.Even._footer, footer)) {
                    return section.Footers.Even;
                }

                if (section.Footers.First != null && ReferenceEquals(section.Footers.First._footer, footer)) {
                    return section.Footers.First;
                }
            }

            return null;
        }
    }
}
