using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Diagnostics;

namespace OfficeIMO.Word {
    // Section in WordDocument
    public partial class WordSection {
        /// <summary>
        /// Converts tables to WordTables
        /// </summary>
        /// <param name="document"></param>
        /// <param name="tables"></param>
        /// <returns></returns>
        internal static List<WordTable> ConvertTableToWordTable(WordDocument document, IEnumerable<OfficeXmlNode> tables) {
            var list = new List<WordTable>();
            foreach (OfficeXmlNode table in tables) {
                list.Add(new WordTable(document, table));
            }
            return list;
        }

        internal static List<WordWatermark> ProjectWatermarks(WordDocument document, IEnumerable<OfficeXmlNode> blocks) =>
            blocks.Where(WordWatermark.IsWatermarkBlock).Select(block => new WordWatermark(document, block)).ToList();

        private static string? DocPartGallery(OfficeXmlNode block) =>
            block.ModelChild("sdtPr").ModelChild("docPartObj").ModelChild("docPartGallery").Attribute(SectionNamespace, "val");

        /// <summary>
        /// Converts StdBlock to WordCoverPage
        /// </summary>
        /// <param name="document"></param>
        /// <param name="sdtBlocks"></param>
        /// <returns></returns>
        internal static WordCoverPage? ConvertStdBlockToCoverPage(WordDocument document, IEnumerable<OfficeXmlNode> sdtBlocks) {
            foreach (OfficeXmlNode sdtBlock in sdtBlocks) {
                if (sdtBlock.IsNone) {
                    continue;
                }

                if (DocPartGallery(sdtBlock) == "Cover Pages") {
                    return new WordCoverPage(document, sdtBlock);
                }
            }

            return null;
        }

        /// <summary>
        /// Converts StdBlock to WordElement
        /// </summary>
        /// <param name="document"></param>
        /// <param name="sdtBlock"></param>
        /// <returns></returns>
        internal static WordElement ConvertStdBlockToWordElements(WordDocument document, OfficeXmlNode sdtBlock) {
            if (sdtBlock.IsNone) {
                return new WordStructuredDocumentTag(document, OfficeXmlNode.None.CreateElement(OfficeXmlNamespaces.WordprocessingML, "sdt"), isBlock: true);
            }

            string? gallery = DocPartGallery(sdtBlock);
            if (gallery == "Cover Pages") {
                return new WordCoverPage(document, sdtBlock);
            } else if (gallery == "Table of Contents") {
                // Reading the elements must not change the document: only an explicit update queues a rebuild.
                return WordTableOfContents.WrapGalleryControl(document, sdtBlock) ?? (WordElement)new WordStructuredDocumentTag(document, sdtBlock, isBlock: true);
            }

            if (WordWatermark.IsWatermarkBlock(sdtBlock)) return new WordWatermark(document, sdtBlock);
            return new WordStructuredDocumentTag(document, sdtBlock, isBlock: true);
        }

        /// <summary>
        /// Converts paragraphs to WordParagraphs
        /// </summary>
        /// <param name="document"></param>
        /// <param name="paragraphs"></param>
        /// <returns></returns>
        internal static List<WordParagraph> ConvertParagraphsToWordParagraphs(WordDocument document, IEnumerable<OfficeXmlNode> paragraphs) {
            var list = paragraphs is ICollection<OfficeXmlNode> collection
                ? new List<WordParagraph>(collection.Count)
                : new List<WordParagraph>();

            foreach (OfficeXmlNode paragraph in paragraphs) {
                AppendParagraphToWordParagraphs(document, paragraph, list);
            }

            return list;
        }

        /// <summary>Projects a paragraph into its run, field and inline object handles.</summary>
        private static void AppendParagraphToWordParagraphs(WordDocument document, OfficeXmlNode paragraph, List<WordParagraph> list) =>
            list.AddRange(WordOwnedParagraphs.ProjectParagraph(document, paragraph));

        private List<WordHyperlink> GetSectionHyperlinks() {
            var links = new List<WordHyperlink>();
            var tables = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in WordInlineCollections.SectionBlocks(this, _document)) {
                if (child.Is(WordXml.W, "p")) links.AddRange(WordHyperlink.EnumerateParagraphLinks(_document, child));
                else if (child.Is(WordXml.W, "tbl")) tables.Add(child);
            }
            foreach (OfficeXmlNode table in tables) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: false)) {
                    foreach (OfficeXmlNode paragraph in cell.WElements("p"))
                        links.AddRange(WordHyperlink.EnumerateParagraphLinks(_document, paragraph));
                }
            }
            return links;
        }

        /// <summary>The inline controls of one type in the section, or only in the given blocks.</summary>
        internal List<TControl> GetInlineControls<TControl>(Func<WordParagraph, TControl?> read, HashSet<OfficeXmlNode>? within = null) where TControl : class =>
            WordInlineCollections.OncePerControl(GetContentControlParagraphs(within)).Select(read).OfType<TControl>().ToList();

        private IEnumerable<WordParagraph> GetContentControlParagraphs(HashSet<OfficeXmlNode>? within) {
            OfficeXmlNode[] blocks = WordInlineCollections.SectionBlocks(this, _document).Where(block => within?.Contains(block) != false).ToArray();
            foreach (WordParagraph paragraph in WordInlineCollections.Controls(_document, blocks.Where(block => block.Is(WordXml.W, "p"))))
                yield return paragraph;
            foreach (WordParagraph paragraph in WordInlineCollections.BlockRepeatingSections(_document, blocks, withControls: true)) yield return paragraph;
            foreach (OfficeXmlNode table in blocks.Where(block => block.Is(WordXml.W, "tbl"))) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: true)) {
                    foreach (WordParagraph paragraph in WordInlineCollections.Controls(_document, cell.WElements("p"))) yield return paragraph;
                    foreach (WordParagraph paragraph in WordInlineCollections.BlockRepeatingSections(_document, cell.WElements("sdt"), withControls: true)) yield return paragraph;
                }
            }
        }

        /// <summary>The structured document tags of the section, or only of the given blocks.</summary>
        internal List<WordStructuredDocumentTag> GetStructuredControls(HashSet<OfficeXmlNode>? within = null) {
            OfficeXmlNode[] blocks = WordInlineCollections.SectionBlocks(this, _document).Where(block => within?.Contains(block) != false).ToArray();
            var controls = new List<WordStructuredDocumentTag>();
            AppendControls(blocks.Where(block => block.Is(WordXml.W, "p")), blocks.Where(block => block.Is(WordXml.W, "sdt")));
            foreach (OfficeXmlNode table in blocks.Where(block => block.Is(WordXml.W, "tbl"))) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: true))
                    AppendControls(cell.WElements("p"), cell.WElements("sdt"));
            }
            // A table inside a repeating section is reached through the section and through the cells of the table around it.
            var seen = new HashSet<OfficeXmlNode>();
            return controls.Where(control => seen.Add(control.Node)).ToList();

            void AppendControls(IEnumerable<OfficeXmlNode> paragraphs, IEnumerable<OfficeXmlNode> blockControls) {
                controls.AddRange(WordInlineCollections.Controls(_document, paragraphs)
                    .Select(paragraph => paragraph.StructuredDocumentTag).OfType<WordStructuredDocumentTag>());
                foreach (OfficeXmlNode block in blockControls) {
                    string? gallery = block.WChild("sdtPr").WChild("docPartObj").WChild("docPartGallery").WVal();
                    if (gallery is "Cover Pages" or "Table of Contents" || !block.WChild("sdtContent").WChild("p").WChild("r").WChild("pict").IsNone) continue;
                    controls.Add(new WordStructuredDocumentTag(_document, block, isBlock: true));
                    controls.AddRange(WordInlineCollections.BlockRepeatingSections(_document, new[] { block }, withControls: true)
                        .Where(paragraph => paragraph.InlineControl != block)
                        .Select(paragraph => paragraph.StructuredDocumentTag).OfType<WordStructuredDocumentTag>());
                }
            }
        }

        /// <summary>The body the document currently edits: the owned body while the document holds its own package.</summary>
        private static OfficeXmlNode CurrentBody(WordDocument document) =>
            document._ownedModel != null ? document.BodyNode() : default;

        private int GetSectionOrdinal() {
            int sectionIndex = _document.SectionList.IndexOf(this);
            if (sectionIndex < 0) {
                throw new InvalidOperationException("The section is not attached to the document.");
            }

            return sectionIndex;
        }

        private int GetSectionCount() {
            return Math.Max(_document.Sections.Count, 1);
        }

        internal static bool IsSectionBoundaryParagraph(OfficeXmlNode paragraph) {
            // A plain child scan; the schema-driven paragraph properties lookup costs more per body paragraph.
            return paragraph.ModelChild("pPr").ModelChild("sectPr").Exists;
        }

        internal static bool IsPureSectionBreakParagraph(OfficeXmlNode paragraph) {
            if (!IsSectionBoundaryParagraph(paragraph)) {
                return false;
            }

            OfficeXmlNode properties = default;
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (!child.IsModel("pPr")) {
                    return false;
                }
                if (properties.IsNone) properties = child;
            }

            foreach (OfficeXmlNode child in properties.Children()) {
                if (!child.IsModel("sectPr")) {
                    return false;
                }
            }
            return true;
        }

        /// <summary>
        /// Get all paragraphs in given section
        /// </summary>
        /// <returns></returns>
        private List<WordParagraph> GetParagraphsList() {
            if (TryReadOwnedSectionParagraphs(out List<WordParagraph> owned)) return owned;
            int targetSection = GetSectionOrdinal();
            OfficeXmlNode body = CurrentBody(_document);
            if (body.IsNone) {
                return new List<WordParagraph>();
            }

            var paragraphs = new List<OfficeXmlNode>();
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (section > targetSection) {
                    break;
                }
                if (section == targetSection && element.IsModel("p") && !IsPureSectionBreakParagraph(element)) {
                    paragraphs.Add(element);
                }
            }

            return ConvertParagraphsToWordParagraphs(_document, paragraphs);
        }

        /// <summary>Returns the body children that belong to this section, in document order.</summary>
        private List<OfficeXmlNode> GetSectionBodyChildNodes() {
            int targetSection = GetSectionOrdinal();
            var children = new List<OfficeXmlNode>();
            OfficeXmlNode body = CurrentBody(_document);
            if (body.IsNone) return children;
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (section > targetSection) break;
                if (section == targetSection) children.Add(element);
            }
            return children;
        }

        /// <summary>
        /// Splits the body children into sections: a section break paragraph belongs to the section
        /// it ends, and any extra break paragraphs stay in the last section.
        /// </summary>
        internal static List<List<OfficeXmlNode>> SplitBodyBySection(OfficeXmlNode body, int sectionCount) {
            var childrenBySection = Enumerable.Range(0, Math.Max(sectionCount, 1))
                .Select(_ => new List<OfficeXmlNode>())
                .ToList();
            if (childrenBySection.Count == 1) childrenBySection[0].Capacity = body.Children().Count;
            int currentSection = 0;
            foreach (OfficeXmlNode element in body.Children()) {
                childrenBySection[currentSection].Add(element);
                if (element.IsModel("p") && IsSectionBoundaryParagraph(element) && currentSection < childrenBySection.Count - 1) {
                    currentSection++;
                }
            }
            return childrenBySection;
        }

        /// <summary>
        /// Yields body children with the section they belong to. Inside a document-wide snapshot scope only
        /// the target section's children are yielded; otherwise the whole body is walked, so callers that
        /// wrap every element keep doing so.
        /// </summary>
        private IEnumerable<(OfficeXmlNode Element, int Section)> EnumerateBodyChildrenBySection(OfficeXmlNode body, int targetSection) {
            if (_document.GetBodySectionSnapshot(body) is { } snapshot) {
                if (targetSection < snapshot.Count) {
                    foreach (OfficeXmlNode child in snapshot[targetSection]) yield return (child, targetSection);
                }
                yield break;
            }

            int sectionCount = GetSectionCount();
            int currentSection = 0;
            foreach (OfficeXmlNode element in body.Children()) {
                yield return (element, currentSection);
                if (element.IsModel("p") && IsSectionBoundaryParagraph(element) && currentSection < sectionCount - 1) {
                    currentSection++;
                }
            }
        }

        /// <summary>
        /// Returns the paragraphs of every section in section order, the same list as concatenating
        /// each section's <see cref="Paragraphs"/>, from one pass over the body instead of one per section.
        /// </summary>
        internal static List<WordParagraph> GetParagraphsOfAllSections(WordDocument document) {
            var list = new List<WordParagraph>();
            foreach (OfficeXmlNode paragraph in BodyParagraphsOfAllSections(document)) {
                AppendParagraphToWordParagraphs(document, paragraph, list);
            }
            return list;
        }

        /// <summary>Body paragraphs of every section in document order, without the paragraphs that only carry a section break.</summary>
        internal static IEnumerable<WordParagraph> EnumerateParagraphsOfAllSections(WordDocument document) {
            var buffer = new List<WordParagraph>(1);
            foreach (OfficeXmlNode paragraph in BodyParagraphsOfAllSections(document)) {
                buffer.Clear();
                AppendParagraphToWordParagraphs(document, paragraph, buffer);
                foreach (WordParagraph wordParagraph in buffer) {
                    yield return wordParagraph;
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> BodyParagraphsOfAllSections(WordDocument document) {
            OfficeXmlNode body = CurrentBody(document);
            if (body.IsNone || document.Sections.Count == 0) {
                yield break;
            }

            foreach (OfficeXmlNode element in body.Children()) {
                if (element.IsModel("p") && !IsPureSectionBreakParagraph(element)) {
                    yield return element;
                }
            }
        }

        /// <summary>
        /// This method gets all lists for given document (for all sections)
        /// </summary>
        /// <param name="document"></param>
        /// <returns></returns>
        internal static List<WordList> GetAllDocumentsLists(WordDocument document) {
            using var numberingPass = WordListNumberingResolver.BeginReadOnlyPass(document);
            OfficeXmlNode numbering = document.GetNumberingNode(create: false);
            int[] numberIds = numbering.WElements("num").Select(instance => instance.WInt32("numId")).OfType<int>().ToArray();

            // Each list owns the wrappers of its items. Resolving every paragraph's list membership once
            // replaces one full paragraph walk per numbering instance; an id that repeats takes the walk again so
            // its list still gets wrappers of its own, as before.
            Dictionary<int, List<WordParagraph>>? itemsByNumberId = null;
            var used = new HashSet<int>();
            var lists = new List<WordList>(numberIds.Length);
            foreach (int numberId in numberIds) {
                if (!used.Add(numberId)) {
                    lists.Add(new WordList(document, numberId));
                    continue;
                }
                itemsByNumberId ??= GroupListItemsByNumberId(document);
                lists.Add(new WordList(document, numberId,
                    itemsByNumberId.TryGetValue(numberId, out List<WordParagraph>? items) ? items : new List<WordParagraph>()));
            }
            return lists;
        }

        private static Dictionary<int, List<WordParagraph>> GroupListItemsByNumberId(WordDocument document) {
            var groups = new Dictionary<int, List<WordParagraph>>();
            foreach (WordParagraph paragraph in document.EnumerateAllParagraphs()) {
                if (paragraph._listNumberId is not int numberId) continue;
                if (!groups.TryGetValue(numberId, out List<WordParagraph>? items)) groups.Add(numberId, items = new List<WordParagraph>());
                items.Add(paragraph);
            }
            return groups;
        }

        /// <summary>
        /// This method gets lists for given section. It's possible that given list spreads thru multiple sections.
        /// Therefore sum of all sections lists doesn't necessary match all lists count for a document.
        /// </summary>
        /// <returns></returns>
        private List<WordList> GetLists() {
            List<WordList> allLists = GetAllDocumentsLists(_document);

            using var numberingPass = WordListNumberingResolver.BeginReadOnlyPass(_document);
            List<WordList> lists = new List<WordList>();
            var usedNumbers = this.ParagraphListItemsNumbers;
            foreach (var list in allLists) {
                if (usedNumbers.Contains(list._numberId)) {
                    lists.Add(list);
                }
            }
            return lists;
        }

        /// <summary>
        /// Gets list of tables in given section
        /// </summary>
        /// <returns></returns>
        private List<WordTable> GetTablesList() {
            int targetSection = GetSectionOrdinal();
            OfficeXmlNode body = WordInlineCollections.Body(_document);
            if (body.IsNone) {
                return new List<WordTable>();
            }

            // Wrapping a table prepares its cells for editing, so every table the walk sees is wrapped,
            // not only the ones returned for this section.
            List<WordTable> tables = new List<WordTable>();
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (element.IsModel("tbl")) {
                    var wordTable = new WordTable(_document, element);
                    if (section == targetSection) {
                        tables.Add(wordTable);
                    }
                }
            }
            return tables;
        }

        /// <summary>
        /// Returns the tables of every section in section order, the same list as concatenating
        /// each section's <see cref="Tables"/>, from one pass over the body instead of one per section.
        /// </summary>
        internal static List<WordTable> GetTablesOfAllSections(WordDocument document) {
            var list = new List<WordTable>();
            OfficeXmlNode body = WordInlineCollections.Body(document);
            if (body.IsNone || document.Sections.Count == 0) {
                return list;
            }

            foreach (OfficeXmlNode element in body.Children()) {
                if (element.IsModel("tbl")) {
                    list.Add(new WordTable(document, element));
                }
            }
            return list;
        }

        /// <summary>
        /// Gets list of embedded documents in given section
        /// </summary>
        /// <returns></returns>
        private List<WordEmbeddedDocument> GetEmbeddedDocumentsList() {
            int targetSection = GetSectionOrdinal();
            OfficeXmlNode body = WordInlineCollections.Body(_document);
            if (body.IsNone) {
                return new List<WordEmbeddedDocument>();
            }

            var embeddedDocuments = new List<WordEmbeddedDocument>();
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (element.IsModel("altChunk")) {
                    var embeddedDocument = new WordEmbeddedDocument(_document, element);
                    if (section == targetSection) {
                        embeddedDocuments.Add(embeddedDocument);
                    }
                }
            }

            return embeddedDocuments;
        }

        private List<WordEmbeddedObject> GetEmbeddedObjectsList() {
            int targetSection = GetSectionOrdinal();
            OfficeXmlNode body = WordInlineCollections.Body(_document);
            if (body.IsNone) {
                return new List<WordEmbeddedObject>();
            }

            var embeddedObjects = new List<WordEmbeddedObject>();
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (!element.IsModel("p")) {
                    continue;
                }

                foreach (OfficeXmlNode run in element.ModelChildren("r")) {
                    if (run.Descendants(OfficeXmlNamespaces.VmlOffice, "OLEObject").Any(WordConverterNodes.IsModelElement)) {
                        var embeddedObject = new WordEmbeddedObject(_document, run);
                        if (section == targetSection) {
                            embeddedObjects.Add(embeddedObject);
                        }
                    }
                }
            }

            return embeddedObjects;
        }

        /// <summary>
        /// Gets list of word elements in given section
        /// </summary>
        /// <returns></returns>
        private List<WordElement> GetWordElements() {
            int targetSection = GetSectionOrdinal();
            OfficeXmlNode body = WordInlineCollections.Body(_document);
            if (body.IsNone) {
                return new List<WordElement>();
            }

            // Tables of other sections are still wrapped, as wrapping prepares their cells for editing;
            // their paragraphs are not converted, which kept the per-section walk quadratic.
            var elements = new List<WordElement>();
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                if (section != targetSection) {
                    if (element.IsModel("tbl")) _ = new WordTable(_document, element);
                    continue;
                }
                if (element.IsModel("customXml")) {
                    foreach (OfficeXmlNode nested in WordInlineCollections.FlattenBlocks(new[] { element }, expandControls: false)) Append(nested);
                } else {
                    Append(element);
                }
            }

            return elements;

            void Append(OfficeXmlNode element) {
                if (element.IsModel("p")) {
                    if (!IsPureSectionBreakParagraph(element)) elements.AddRange(_document.ConvertParagraphNodeToWordParagraphs(element));
                } else if (element.IsModel("altChunk")) {
                    elements.Add(new WordEmbeddedDocument(_document, element));
                } else if (WordConverterNodes.IsBlockContentControl(element)) {
                    elements.Add(ConvertStdBlockToWordElements(_document, element));
                } else if (element.IsModel("tbl")) {
                    elements.Add(new WordTable(_document, element));
                }
            }
        }

        /// <summary>
        /// Gets list of word elements by type in given section
        /// </summary>
        /// <returns></returns>
        private List<WordElement> GetWordElementsByType() {
            var listElements = GetWordElements();
            var additionalElements = new List<WordElement>();

            foreach (var element in listElements) {
                if (element is WordParagraph wordParagraph) {
                    if (wordParagraph.IsBookmark) {
                        additionalElements.Add(wordParagraph.Bookmark!);
                    } else if (wordParagraph.IsBreak) {
                        additionalElements.Add(wordParagraph.Break!);
                    } else if (wordParagraph.IsChart) {
                        additionalElements.Add(wordParagraph.Chart!);
                    } else if (wordParagraph.IsEndnote) {
                        additionalElements.Add(wordParagraph.Endnote!);
                    } else if (wordParagraph.IsEquation) {
                        additionalElements.Add(wordParagraph.Equation!);
                    } else if (wordParagraph.IsField) {
                        additionalElements.Add(wordParagraph.Field!);
                    } else if (wordParagraph.IsFootnote) {
                        additionalElements.Add(wordParagraph.Footnote!);
                    } else if (wordParagraph.IsImage) {
                        additionalElements.Add(wordParagraph.Image!);
                    } else if (wordParagraph.IsListItem) {
                        additionalElements.Add(wordParagraph);
                    } else if (wordParagraph.IsPageBreak) {
                        additionalElements.Add(wordParagraph.PageBreak!);
                    } else if (wordParagraph.IsStructuredDocumentTag) {
                        additionalElements.Add(wordParagraph.StructuredDocumentTag!);
                    } else if (wordParagraph.IsTab) {
                        additionalElements.Add(wordParagraph.Tab!);
                    } else if (wordParagraph.IsTextBox) {
                        additionalElements.Add(wordParagraph.TextBox!);
                    } else if (wordParagraph.IsHyperlink) {
                        additionalElements.Add(wordParagraph.Hyperlink!);
                    } else {
                        additionalElements.Add(wordParagraph);
                    }
                } else {
                    additionalElements.Add(element);
                }
            }
            return additionalElements;
        }

        /// <summary>
        /// This method moves headers and footers and title page to section before it.
        /// It also copies all other parts of sections (PageSize,PageMargin and others) to section before it.
        /// This is because headers/footers when applied to section apply to the rest of the document
        /// unless there are headers/footers on next section.
        /// On the other hand page size doesn't apply to other sections
        /// and word uses default values. 
        /// </summary>
        private static void CopySectionProperties(OfficeXmlNode previous, OfficeXmlNode boundary) {
            bool moveParts = boundary.FirstChild.IsNone;
            if (!moveParts) {
                foreach (OfficeXmlNode child in boundary.Children()) {
                    if (!child.Is(SectionNamespace, "type")) return;
                }
            }

            for (OfficeXmlNode child = previous.FirstChild; child.Exists;) {
                OfficeXmlNode next = child.NextSibling;
                if (child.NamespaceId == SectionNamespace) {
                    string name = child.LocalName;
                    if (name is "pgSz" or "pgMar") {
                        if (boundary.Child(SectionNamespace, name).IsNone) boundary.Append(child.Clone(preserveMarkup: true));
                    } else if (moveParts) {
                        if (name is "footnotePr" or "endnotePr") {
                            boundary.InsertOrdered(child.Clone(preserveMarkup: true), WSectPrView.Order);
                            child.RemoveChildren(SectionNamespace, "numRestart");
                        } else {
                            boundary.Append(child.Clone(preserveMarkup: true));
                            if (name is "headerReference" or "footerReference" or "titlePg") child.Remove();
                        }
                    }
                } else if (moveParts) {
                    boundary.Append(child.Clone(preserveMarkup: true));
                }
                child = next;
            }
        }
    }
}
