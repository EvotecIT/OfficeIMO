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
                return WordTableOfContent.WrapGalleryControl(document, sdtBlock) ?? WrapSdkTableOfContent(document, sdtBlock);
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

        /// <summary>
        /// Converts paragraph to WordParagraphs
        /// </summary>
        /// <param name="document"></param>
        /// <param name="paragraph"></param>
        /// <param name="splitPaginationMarkers"></param>
        /// <param name="cancellationToken"></param>
        /// <returns></returns>
        internal static List<WordParagraph> ConvertParagraphToWordParagraphs(
            WordDocument document,
            OfficeXmlNode paragraph,
            bool splitPaginationMarkers = false,
            CancellationToken cancellationToken = default) {
            var list = new List<WordParagraph>();
            AppendParagraphToWordParagraphs(document, paragraph, list, splitPaginationMarkers, cancellationToken);
            return list;
        }

        /// <summary>
        /// Projects an SDK-backed paragraph into its run, field and inline object handles. An owned paragraph takes the
        /// owned projection, which has no pagination split.
        /// </summary>
        private static void AppendParagraphToWordParagraphs(
            WordDocument document,
            OfficeXmlNode paragraph,
            List<WordParagraph> list,
            bool splitPaginationMarkers = false,
            CancellationToken cancellationToken = default) {
            const int W = SectionNamespace;
            cancellationToken.ThrowIfCancellationRequested();
            if (paragraph.Tree != null) {
                list.AddRange(WordOwnedParagraphs.ProjectParagraph(document, paragraph));
                return;
            }

            OfficeXmlNode first = paragraph.FirstChild;
            if (!splitPaginationMarkers) {
                if (first.IsNone) {
                    list.Add(WordParagraph.Wrap(document, paragraph));
                    return;
                }

                OfficeXmlNode second = first.NextSibling;
                if (second.IsNone) {
                    if (first.IsModel("r")) {
                        list.Add(WordParagraph.Wrap(document, paragraph, first));
                        return;
                    }

                    if (first.IsModel("pPr")) {
                        list.Add(WordParagraph.Wrap(document, paragraph));
                        return;
                    }
                }

                if (first.IsModel("pPr") &&
                    second.IsModel("r") &&
                    second.NextSibling.IsNone) {
                    list.Add(WordParagraph.Wrap(document, paragraph, second));
                    return;
                }
            }

            if (first.Exists && first.NextSibling.IsNone && first.IsModel("pPr")) {
                // basically empty, we still want to track it, but that's about it
                list.Add(WordParagraph.Wrap(document, paragraph));
            } else if (first.Exists) {
                var runList = new List<OfficeXmlNode>();
                int fieldDepth = 0;
                var fieldRunPositions = new List<int>();

                void AddRun(OfficeXmlNode run, OfficeXmlNode hyperlink = default) {
                    cancellationToken.ThrowIfCancellationRequested();
                    IReadOnlyList<OfficeXmlNode> logicalRuns = splitPaginationMarkers ? SplitRunByPaginationMarkers(paragraph, run) : new[] { run };
                    if (logicalRuns.Count > 1) {
                        foreach (OfficeXmlNode logicalRun in logicalRuns) {
                            AddRun(logicalRun, hyperlink);
                        }

                        return;
                    }

                    string? marker = run.ModelChild("fldChar").Attribute(W, "fldCharType");
                    if (fieldDepth > 0) {
                        runList.Add(run);
                        fieldRunPositions.Add(list.Count);
                        if (marker == "begin") fieldDepth++;
                        else if (marker == "end" && --fieldDepth == 0) {
                            if (!ProcessComplexFieldWithHardBreaks(runList, hyperlink)) {
                                WordParagraph field = WordParagraph.WrapField(document, paragraph, default, runList);
                                if (hyperlink.Exists) field.SetInlineHyperlink(hyperlink);
                                list.Add(field);
                            }

                            runList = new List<OfficeXmlNode>();
                            fieldRunPositions.Clear();
                        }
                    } else {
                        if (marker == "begin") {
                            runList.Add(run);
                            fieldRunPositions.Add(list.Count);
                            fieldDepth = 1;
                        } else {
                            list.Add(hyperlink.Exists
                                ? WordParagraph.WrapHyperlink(document, paragraph, hyperlink, run)
                                : WordParagraph.Wrap(document, paragraph, run));
                        }
                    }
                }

                void ProcessElement(OfficeXmlNode element, OfficeXmlNode hyperlinkContext = default) {
                    cancellationToken.ThrowIfCancellationRequested();
                    // The typed walk this replaces never reached elements the package holds untyped.
                    if (!element.IsModelElement()) return;
                    if (element.NamespaceId == OfficeXmlNamespaces.Math && element.LocalName is "oMath" or "oMathPara") {
                        list.Add(WordParagraph.WrapEquation(document, paragraph, element));
                        return;
                    }
                    if (element.NamespaceId != W) {
                        Debug.WriteLine("Please implement me! " + element.LocalName);
                        return;
                    }

                    switch (element.LocalName) {
                        case "r":
                            AddRun(element, hyperlinkContext);
                            break;
                        case "ins":
                        case "moveTo":
                        case "customXml":
                            foreach (OfficeXmlNode child in element.Children()) {
                                ProcessElement(child, hyperlinkContext);
                            }
                            break;
                        case "del":
                        case "moveFrom":
                            // Image export follows Word's final view by default: inserted/moved-to text is visible, deleted/moved-from text is hidden.
                            break;
                        case "hyperlink":
                            if (splitPaginationMarkers && ContainsPaginationMarker(element)) {
                                foreach (OfficeXmlNode child in element.Children()) {
                                    ProcessElement(child, element);
                                }
                            } else {
                                list.Add(WordParagraph.WrapHyperlink(document, paragraph, element));
                            }
                            break;
                        case "fldSimple":
                            if (!splitPaginationMarkers || !ProcessSimpleFieldWithHardBreaks(element, hyperlinkContext)) {
                                list.Add(WordParagraph.WrapField(document, paragraph, element, runs: null));
                            }
                            break;
                        case "bookmarkStart":
                            list.Add(WrapSdkBookmark(document, paragraph, element));
                            break;
                        case "bookmarkEnd":
                            // not needed, we will search for matching bookmark end in the bookmark (i guess)
                            break;
                        case "commentRangeStart":
                        case "commentRangeEnd":
                            // Comment range anchors are structural; the visible final-view marker is carried by CommentReference.
                            break;
                        case "sdt":
                            if (!WordConverterNodes.IsInlineContentControl(element)) break;
                            if (splitPaginationMarkers && ProcessInlineContentControl(element, hyperlinkContext)) {
                                return;
                            }

                            list.Add(WordParagraph.WrapContentControl(document, paragraph, element));
                            break;
                        case "proofErr":
                        case "pPr":
                            break;
                        default:
                            Debug.WriteLine("Please implement me! " + element.LocalName);
                            break;
                    }
                }

                bool ProcessInlineContentControl(OfficeXmlNode control, OfficeXmlNode hyperlinkContext) {
                    if (!ContainsPaginationMarker(control)) {
                        return false;
                    }

                    OfficeXmlNode contentRun = control.ModelChild("sdtContent");
                    if (contentRun.IsNone || contentRun.FirstChild.IsNone) {
                        return false;
                    }

                    foreach (OfficeXmlNode child in contentRun.Children()) {
                        cancellationToken.ThrowIfCancellationRequested();
                        ProcessElement(child, hyperlinkContext);
                    }

                    return true;
                }

                bool ProcessSimpleFieldWithHardBreaks(OfficeXmlNode simpleField, OfficeXmlNode hyperlinkContext) {
                    if (!ContainsPaginationMarker(simpleField)) {
                        return false;
                    }

                    foreach (OfficeXmlNode child in simpleField.Children()) {
                        cancellationToken.ThrowIfCancellationRequested();
                        ProcessElement(child, hyperlinkContext);
                    }

                    return true;
                }

                bool ProcessComplexFieldWithHardBreaks(IReadOnlyList<OfficeXmlNode> fieldRuns, OfficeXmlNode hyperlinkContext) {
                    List<OfficeXmlNode> resultRuns = ExtractComplexFieldResultRuns(paragraph, fieldRuns);
                    if (!resultRuns.Any(ContainsPaginationMarker)) {
                        return false;
                    }

                    foreach (OfficeXmlNode resultRun in resultRuns) {
                        cancellationToken.ThrowIfCancellationRequested();
                        AddRun(resultRun, hyperlinkContext);
                    }

                    return true;
                }

                foreach (OfficeXmlNode element in paragraph.Children()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    ProcessElement(element);
                }
                if (fieldDepth > 0 && !splitPaginationMarkers) {
                    WordComplexFieldRunVisibility.InsertOpenFieldResultRuns(document, paragraph, runList, fieldRunPositions, list);
                }
            } else {
                // add empty word paragraph
                list.Add(WordParagraph.Wrap(document, paragraph));
            }
        }

        private static List<OfficeXmlNode> ExtractComplexFieldResultRuns(OfficeXmlNode paragraph, IReadOnlyList<OfficeXmlNode> fieldRuns) =>
            WordComplexFieldRunVisibility.EnumerateResultChildren(fieldRuns)
                .Where(child => !child.Is(WordXml.W, "rPr"))
                .GroupBy(child => child.Ancestor(WordXml.W, "r"))
                .Where(children => children.Key.IsModelElement())
                .Select(children => CreateLogicalRun(paragraph, children.Key.ModelChild("rPr"),
                    children.Select(child => child.Clone())))
                .ToList();

        private static IReadOnlyList<OfficeXmlNode> SplitRunByPaginationMarkers(OfficeXmlNode paragraph, OfficeXmlNode run) {
            const int W = SectionNamespace;
            if (!ContainsPaginationMarker(run)) {
                return new[] { run };
            }

            OfficeXmlNode runProperties = run.ModelChild("rPr");
            var result = new List<OfficeXmlNode>();
            var currentChildren = new List<OfficeXmlNode>();

            void FlushCurrentChildren() {
                if (currentChildren.Count == 0) {
                    return;
                }

                result.Add(CreateLogicalRun(paragraph, runProperties, currentChildren));
                currentChildren.Clear();
            }

            foreach (OfficeXmlNode child in run.Children()) {
                if (child.IsModel("rPr")) {
                    continue;
                }

                if (child.IsModel("br") && IsHardPaginationBreak(child)) {
                    FlushCurrentChildren();
                    result.Add(CreateLogicalRun(paragraph, runProperties, new[] { child.Clone() }));
                    continue;
                }

                if (child.IsModel("lastRenderedPageBreak")) {
                    FlushCurrentChildren();
                    OfficeXmlNode cachedBreak = CreateLogicalRun(paragraph, runProperties, Array.Empty<OfficeXmlNode>());
                    cachedBreak.Append(cachedBreak.CreateElement(W, "br")).SetAttribute(W, "type", "page");
                    MarkCachedPageBreak(cachedBreak);
                    result.Add(cachedBreak);
                    continue;
                }

                currentChildren.Add(child.Clone());
            }

            FlushCurrentChildren();
            return result.Count == 0 ? new[] { run } : result;
        }

        /// <summary>A detached run, created as a child of <paramref name="paragraph"/> expects it, holding the given children.</summary>
        private static OfficeXmlNode CreateLogicalRun(OfficeXmlNode paragraph, OfficeXmlNode runProperties, IEnumerable<OfficeXmlNode> children) {
            OfficeXmlNode logicalRun = paragraph.CreateElement(SectionNamespace, "r");
            if (runProperties.Exists) {
                logicalRun.Append(runProperties.Clone());
            }

            foreach (OfficeXmlNode child in children) {
                logicalRun.Append(child);
            }

            return logicalRun;
        }

        private static bool IsHardPaginationBreak(OfficeXmlNode breakNode) =>
            breakNode.Attribute(SectionNamespace, "type") is "page" or "column";

        private static bool ContainsPaginationMarker(OfficeXmlNode element) =>
            element.Descendants(SectionNamespace, "lastRenderedPageBreak").Any(WordConverterNodes.IsModelElement) ||
            element.Descendants(SectionNamespace, "br").Any(breakNode => breakNode.IsModelElement() && IsHardPaginationBreak(breakNode));

        private List<WordHyperLink> GetSectionHyperlinks() {
            var links = new List<WordHyperLink>();
            var tables = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in WordInlineCollections.SectionBlocks(this, _document)) {
                if (child.Is(WordXml.W, "p")) links.AddRange(WordHyperLink.EnumerateParagraphLinks(_document, child));
                else if (child.Is(WordXml.W, "tbl")) tables.Add(child);
            }
            foreach (OfficeXmlNode table in tables) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: false)) {
                    foreach (OfficeXmlNode paragraph in cell.WElements("p"))
                        links.AddRange(WordHyperLink.EnumerateParagraphLinks(_document, paragraph));
                }
            }
            return links;
        }

        private IEnumerable<WordParagraph> GetContentControlParagraphs() {
            OfficeXmlNode[] blocks = WordInlineCollections.SectionBlocks(this, _document).ToArray();
            foreach (WordParagraph paragraph in WordInlineCollections.Controls(_document, blocks.Where(block => block.Is(WordXml.W, "p"))))
                yield return paragraph;
            foreach (OfficeXmlNode table in blocks.Where(block => block.Is(WordXml.W, "tbl"))) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: true)) {
                    foreach (WordParagraph paragraph in WordInlineCollections.Controls(_document, cell.WElements("p"))) yield return paragraph;
                }
            }
        }

        private List<WordStructuredDocumentTag> GetStructuredControls() {
            OfficeXmlNode[] blocks = WordInlineCollections.SectionBlocks(this, _document).ToArray();
            var controls = new List<WordStructuredDocumentTag>();
            AppendControls(blocks.Where(block => block.Is(WordXml.W, "p")), blocks.Where(block => block.Is(WordXml.W, "sdt")));
            foreach (OfficeXmlNode table in blocks.Where(block => block.Is(WordXml.W, "tbl"))) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: true))
                    AppendControls(cell.WElements("p"), cell.WElements("sdt"));
            }
            return controls;

            void AppendControls(IEnumerable<OfficeXmlNode> paragraphs, IEnumerable<OfficeXmlNode> blockControls) {
                controls.AddRange(WordInlineCollections.Controls(_document, paragraphs)
                    .Select(paragraph => paragraph.StructuredDocumentTag).OfType<WordStructuredDocumentTag>());
                foreach (OfficeXmlNode block in blockControls) {
                    string? gallery = block.WChild("sdtPr").WChild("docPartObj").WChild("docPartGallery").WVal();
                    if (gallery is "Cover Pages" or "Table of Contents" || !block.WChild("sdtContent").WChild("p").WChild("r").WChild("pict").IsNone) continue;
                    controls.Add(new WordStructuredDocumentTag(_document, block, isBlock: true));
                }
            }
        }

        /// <summary>The body the document currently edits: the owned body while the document holds its own package.</summary>
        private static OfficeXmlNode CurrentBody(WordDocument document) =>
            document._ownedModel != null ? document.BodyNode() : SdkDocumentBody(document);

        private int GetSectionOrdinal() {
            int sectionIndex = _document.Sections.IndexOf(this);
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
            EnsureSdkSection();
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
            List<OfficeXmlNode>? snapshot = SdkBodySectionSnapshot(body, targetSection);
            if (snapshot != null) {
                foreach (OfficeXmlNode element in snapshot) {
                    yield return (element, targetSection);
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
            int[] numberIds = numbering.WElements("num").Select(instance => instance.WInt32("numId")!.Value).ToArray();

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
                    var embeddedDocument = WrapSdkEmbeddedDocument(_document, element);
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

            // Elements of other sections are still wrapped when the walk sees them, as before.
            var elements = new List<WordElement>();
            foreach (var (element, section) in EnumerateBodyChildrenBySection(body, targetSection)) {
                List<WordElement>? target = section == targetSection ? elements : null;
                if (element.IsModel("p")) {
                    if (!IsPureSectionBreakParagraph(element)) {
                        List<WordParagraph> paragraphs = _document.ConvertParagraphNodeToWordParagraphs(element);
                        target?.AddRange(paragraphs);
                    }
                } else if (element.IsModel("altChunk")) {
                    var embeddedDocument = WrapSdkEmbeddedDocument(_document, element);
                    target?.Add(embeddedDocument);
                } else if (WordConverterNodes.IsBlockContentControl(element)) {
                    WordElement structuredElement = ConvertStdBlockToWordElements(_document, element);
                    target?.Add(structuredElement);
                } else if (element.IsModel("tbl")) {
                    var wordTable = new WordTable(_document, element);
                    target?.Add(wordTable);
                }
            }

            return elements;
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
                    } else if (wordParagraph.IsEndNote) {
                        additionalElements.Add(wordParagraph.EndNote!);
                    } else if (wordParagraph.IsEquation) {
                        additionalElements.Add(wordParagraph.Equation!);
                    } else if (wordParagraph.IsField) {
                        additionalElements.Add(wordParagraph.Field!);
                    } else if (wordParagraph.IsFootNote) {
                        additionalElements.Add(wordParagraph.FootNote!);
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
                    } else if (wordParagraph.IsHyperLink) {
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
