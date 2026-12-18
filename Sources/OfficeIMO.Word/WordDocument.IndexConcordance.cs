using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Marks matching paragraphs with hidden <c>XE</c> fields from in-memory concordance entries.
        /// </summary>
        /// <param name="entries">Concordance entries mapping search text to index text.</param>
        /// <param name="matchCase">Whether matching should be case-sensitive.</param>
        /// <param name="matchWholeWord">Whether matches require non-letter/digit boundaries around the search text.</param>
        /// <returns>A report describing the marks inserted and entries skipped.</returns>
        public WordIndexConcordanceReport MarkIndexEntries(IEnumerable<WordIndexConcordanceEntry> entries, bool matchCase = false, bool matchWholeWord = true) {
            ArgumentNullException.ThrowIfNull(entries);

            WordIndexConcordanceEntry[] concordanceEntries = entries.ToArray();
            OfficeXmlNode body = GetConcordanceBody(this);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");

            int skippedEntryCount = 0;
            int markedEntryCount = 0;
            var matchedParagraphs = new HashSet<OfficeXmlNode>();

            foreach (WordIndexConcordanceEntry entry in concordanceEntries) {
                if (entry == null || !CanUseIndexConcordanceText(entry.IndexText)) {
                    skippedEntryCount++;
                    continue;
                }

                string instruction = CreateIndexConcordanceInstruction(entry.IndexText);
                foreach (OfficeXmlNode paragraph in EnumerateConcordanceTargetParagraphs(body)) {
                    string paragraphText = ReadPlainStoryText(paragraph);
                    if (!ContainsConcordanceMatch(paragraphText, entry.SearchText, matchCase, matchWholeWord)) {
                        continue;
                    }

                    if (HasIndexConcordanceInstruction(paragraph, instruction)) {
                        skippedEntryCount++;
                        continue;
                    }

                    AddHiddenIndexConcordanceField(paragraph, instruction);
                    if (markedEntryCount++ == 0) _ownedModel?.MarkChanged();
                    matchedParagraphs.Add(paragraph);
                }
            }

            return new WordIndexConcordanceReport(
                concordanceEntries.Where(entry => entry != null && CanUseIndexConcordanceText(entry.IndexText)).ToArray(),
                markedEntryCount,
                matchedParagraphs.Count,
                skippedEntryCount,
                matchCase,
                matchWholeWord);
        }

        /// <summary>
        /// Reads a Word-style two-column concordance document and marks matching paragraphs with hidden <c>XE</c> fields.
        /// </summary>
        /// <param name="concordanceDocument">Concordance document whose first table column contains search text and second column contains index text.</param>
        /// <param name="matchCase">Whether matching should be case-sensitive.</param>
        /// <param name="matchWholeWord">Whether matches require non-letter/digit boundaries around the search text.</param>
        /// <returns>A report describing the marks inserted and entries skipped.</returns>
        public WordIndexConcordanceReport MarkIndexEntriesFromConcordance(WordDocument concordanceDocument, bool matchCase = false, bool matchWholeWord = true) {
            ArgumentNullException.ThrowIfNull(concordanceDocument);

            IReadOnlyList<WordIndexConcordanceEntry> entries = ReadIndexConcordanceEntries(concordanceDocument, out int skippedEntryCount);
            WordIndexConcordanceReport report = MarkIndexEntries(entries, matchCase, matchWholeWord);

            return new WordIndexConcordanceReport(
                report.Entries,
                report.MarkedEntryCount,
                report.MatchedParagraphCount,
                report.SkippedEntryCount + skippedEntryCount,
                report.MatchCase,
                report.MatchWholeWord);
        }

        /// <summary>
        /// Loads a Word-style two-column concordance document and marks matching paragraphs with hidden <c>XE</c> fields.
        /// </summary>
        /// <param name="concordancePath">Path to a concordance <c>.docx</c> file.</param>
        /// <param name="matchCase">Whether matching should be case-sensitive.</param>
        /// <param name="matchWholeWord">Whether matches require non-letter/digit boundaries around the search text.</param>
        /// <returns>A report describing the marks inserted and entries skipped.</returns>
        public WordIndexConcordanceReport MarkIndexEntriesFromConcordance(string concordancePath, bool matchCase = false, bool matchWholeWord = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(concordancePath);

            using (WordDocument concordanceDocument = Load(concordancePath, new WordLoadOptions {
                AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly
            })) {
                return MarkIndexEntriesFromConcordance(concordanceDocument, matchCase, matchWholeWord);
            }
        }

        private static IReadOnlyList<WordIndexConcordanceEntry> ReadIndexConcordanceEntries(WordDocument concordanceDocument, out int skippedEntryCount) {
            skippedEntryCount = 0;
            var entries = new List<WordIndexConcordanceEntry>();

            OfficeXmlNode body = GetConcordanceBody(concordanceDocument);
            if (body.IsNone) {
                return entries;
            }

            foreach (OfficeXmlNode row in WordStoryContent.Descendants(body)) {
                if (!row.Is(WordXml.W, "tr")) continue;
                OfficeXmlNode[] cells = row.WElements("tc").Take(2).ToArray();
                if (cells.Length == 0) {
                    skippedEntryCount++;
                    continue;
                }

                string searchText = ReadPlainStoryText(cells[0]).Trim();
                string indexText = cells.Length > 1 ? ReadPlainStoryText(cells[1]).Trim() : searchText;
                if (indexText.Length == 0) {
                    indexText = searchText;
                }

                if (searchText.Length == 0 || indexText.Length == 0) {
                    skippedEntryCount++;
                    continue;
                }

                entries.Add(new WordIndexConcordanceEntry(searchText, indexText));
            }

            return entries;
        }

        private static OfficeXmlNode GetConcordanceBody(WordDocument document) =>
            WordPackageView.For(document).Main?.RootNamed(WordXml.W, "document").WChild("body") ?? default;

        private static IEnumerable<OfficeXmlNode> EnumerateConcordanceTargetParagraphs(OfficeXmlNode body) {
            foreach (OfficeXmlNode child in body.Elements()) {
                if (child.Is(WordXml.W, "p")) {
                    yield return child;
                    continue;
                }

                if (!child.Is(WordXml.W, "tbl") &&
                    (!child.Is(WordXml.W, "sdt") || IsConcordanceTableOfContents(child))) continue;

                foreach (OfficeXmlNode paragraph in WordStoryContent.Descendants(child)) {
                    if (paragraph.Is(WordXml.W, "p")) yield return paragraph;
                }
            }
        }

        private static bool IsConcordanceTableOfContents(OfficeXmlNode block) =>
            WordStoryContent.Descendants(block).Any(node => node.Is(WordXml.W, "docPartGallery") &&
                string.Equals(node.WVal(), "Table of Contents", StringComparison.OrdinalIgnoreCase));

        private static bool ContainsConcordanceMatch(string text, string searchText, bool matchCase, bool matchWholeWord) {
            StringComparison comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            int startIndex = 0;
            while (startIndex <= text.Length) {
                int index = text.IndexOf(searchText, startIndex, comparison);
                if (index < 0) {
                    return false;
                }

                if (!matchWholeWord || HasWordBoundary(text, index, searchText.Length)) {
                    return true;
                }

                startIndex = index + searchText.Length;
            }

            return false;
        }

        private static bool HasWordBoundary(string text, int index, int length) {
            bool leftBoundary = index == 0 || !char.IsLetterOrDigit(text[index - 1]);
            int rightIndex = index + length;
            bool rightBoundary = rightIndex >= text.Length || !char.IsLetterOrDigit(text[rightIndex]);
            return leftBoundary && rightBoundary;
        }

        private static bool CanUseIndexConcordanceText(string value) {
            return value.Length > 0 &&
                value.IndexOf('"') < 0 &&
                value.IndexOf('\\') < 0 &&
                !value.Any(char.IsControl);
        }

        private static string CreateIndexConcordanceInstruction(string indexText) {
            return " XE \"" + indexText + "\" ";
        }

        private static void AddHiddenIndexConcordanceField(OfficeXmlNode paragraph, string instruction) {
            OfficeXmlNode field = paragraph.CreateElement(WordXml.W, "fldSimple");
            field.SetAttribute(WordXml.W, "instr", instruction);
            OfficeXmlNode run = field.Append(field.CreateElement(WordXml.W, "r"));
            OfficeXmlNode properties = run.Append(run.CreateElement(WordXml.W, "rPr"));
            properties.Append(properties.CreateElement(WordXml.W, "vanish"));
            run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText(string.Empty);
            paragraph.InsertBefore(field, paragraph.Elements().FirstOrDefault(child => child.LocalName == "extLst"));
        }

        private static bool HasIndexConcordanceInstruction(OfficeXmlNode paragraph, string instruction) {
            string normalized = NormalizeIndexConcordanceInstruction(instruction);
            foreach (OfficeXmlNode node in WordStoryContent.Descendants(paragraph)) {
                var value = node.Is(WordXml.W, "fldSimple") ? node.WAttr("instr")
                    : node.Is(WordXml.W, "instrText") ? node.InnerText : null;
                if (value != null && NormalizeIndexConcordanceInstruction(value) == normalized) return true;
            }

            return false;
        }

        private static string NormalizeIndexConcordanceInstruction(string instruction) {
            return string.Join(" ", instruction.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));
        }

        private static string ReadPlainStoryText(OfficeXmlNode element) =>
            string.Concat(WordStoryContent.Descendants(element)
                .Where(node => node.Is(WordXml.W, "t")).Select(node => node.InnerText));
    }
}
