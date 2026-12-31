using OfficeIMO.Core.Internal;
using System.Globalization;
using System.Runtime.CompilerServices;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private const int MaximumNativeStructuredDocumentTagDepth = 128;
        private const int MaximumNativeTableNestingDepth = 48;
        private const int MaximumCallerStackTableDepth = 8;
        private static readonly bool IsBrowserHost = System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(
            System.Runtime.InteropServices.OSPlatform.Create("BROWSER"));

        [ThreadStatic]
        private static int _nativeStructuredDocumentTagDepth;

        private static void RenderNativeCoverPage(INativePdfFlow pdf, WordCoverPage coverPage, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            OfficeXmlNode block = coverPage.SdtBlockNode();
            bool renderedCanvas = TryRenderNativeCoverPageCanvas(pdf, coverPage.Document, block, activeSection, options);
            RenderNativeStructuredBlockContent(pdf, coverPage.Document, block, activeSection, getMarker, footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth, skipCanvasOnlyVmlParagraphs: renderedCanvas, nativeDefaults, nativeFontMap);

            if (HasNativeStructuredBlockContentAfter(block)) {
                pdf.PageBreak();
            }
        }

        private static void RenderNativeStructuredDocumentTag(INativePdfFlow pdf, WordStructuredDocumentTag structuredDocumentTag, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            if (_nativeStructuredDocumentTagDepth >= MaximumNativeStructuredDocumentTagDepth) {
                throw new InvalidDataException(
                    $"Structured document tag nesting exceeds the supported limit of {MaximumNativeStructuredDocumentTagDepth} levels.");
            }

            _nativeStructuredDocumentTagDepth++;
            try {
                RenderNativeStructuredBlockContent(pdf, structuredDocumentTag.Document, structuredDocumentTag.SdtBlockNode(), activeSection, getMarker, footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth, skipCanvasOnlyVmlParagraphs: false, nativeDefaults, nativeFontMap);
            } finally {
                _nativeStructuredDocumentTagDepth--;
            }
        }

        private static void RenderNativeStructuredBlockContent(INativePdfFlow pdf, WordDocument document, OfficeXmlNode sdtBlock, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, bool skipCanvasOnlyVmlParagraphs, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            if (TryGetNativeReplacingPropertyValue(document, sdtBlock, out string? propertyValue)) {
                pdf.Paragraph(builder => builder.AddText(propertyValue!));
                return;
            }

            IReadOnlyList<WordElement> elements = CollapseNativeParagraphElements(GetNativeStructuredBlockElements(document, sdtBlock, skipCanvasOnlyVmlParagraphs));
            int rejectedJoinUntil = -1;
            for (int i = 0; i < elements.Count; i++) {
                WordElement element = elements[i];
                if (element is WordFootnote) {
                    continue;
                }

                if (TryRenderNativeParagraphFrame(pdf, elements, ref i, getMarker, footnoteNumbersById, options, contentWidth,
                    nativeDefaults, nativeFontMap, headingDestinations)) continue;

                if (TryRenderNativeJoinedParagraphs(pdf, elements, ref i, ref rejectedJoinUntil, getMarker,
                    footnoteNumbersById, options, nativeDefaults, nativeFontMap)) continue;

                RenderNativeElement(
                    pdf,
                    element,
                    activeSection,
                    getMarker,
                    GetNativeStructuredBlockFootnoteNumbersForElement(elements, i, footnoteNumbersById),
                    footnoteNumbersById,
                    options,
                    tableOfContentsEntries,
                    headingDestinations,
                    contentWidth,
                    nativeDefaults,
                    nativeFontMap,
                    nextElement: GetNextNativeRenderableElement(elements, i));
            }
        }

        private static IReadOnlyList<WordElement> GetNativeStructuredBlockElements(WordDocument document, OfficeXmlNode sdtBlock, bool skipCanvasOnlyVmlParagraphs = false) =>
            WordConverterNodes.GetBlockContentElements(document, sdtBlock,
                skipCanvasOnlyVmlParagraphs ? static paragraph => !IsNativeCanvasOnlyVmlParagraph(paragraph) : null);

        private static IEnumerable<WordTable> EnumerateNativeTableTree(WordTable root) {
            var pending = new Stack<(WordTable Table, int Depth)>();
            pending.Push((root, 0));
            while (pending.Count > 0) {
                (WordTable table, int depth) = pending.Pop();
                EnsureNativeTableDepth(depth);
                yield return table;

                IReadOnlyList<WordTableRow> rows = table.Rows;
                for (int rowIndex = rows.Count - 1; rowIndex >= 0; rowIndex--) {
                    IReadOnlyList<WordTableCell> cells = rows[rowIndex].Cells;
                    for (int cellIndex = cells.Count - 1; cellIndex >= 0; cellIndex--) {
                        List<WordTable> nestedTables = EnumerateNativeTableCellElements(cells[cellIndex])
                            .OfType<WordTable>()
                            .ToList();
                        for (int nestedIndex = nestedTables.Count - 1; nestedIndex >= 0; nestedIndex--) {
                            pending.Push((nestedTables[nestedIndex], depth + 1));
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Runs work on a stack sized for the table depth limit when it descends deeply nested tables. Conversion
        /// descends them in several places, and a level can take more than 30 KB of the caller's stack.
        /// </summary>
        private static T RunWithNativeTableStack<T>(int deepestTable, Func<T> convert) {
            // Browsers have no other threads, so the work stays on the caller's stack there.
            if (deepestTable <= MaximumCallerStackTableDepth || IsBrowserHost) return convert();
            if (OfficeExecutionStack.TryRun(convert, OfficeExecutionStack.StackBytesFor(MaximumNativeTableNestingDepth), out T result)) return result;
            throw new InsufficientExecutionStackException("Nested Word tables need more stack than the host can supply.");
        }

        private static int DeepestNativeTable(WordDocument document) {
            int deepest = 0;
            foreach (WordFieldInventory.NodeFieldRoot story in WordFieldInventory.EnumerateStories(document))
                deepest = Math.Max(deepest, DeepestNativeTable(story.Root));
            return deepest;
        }

        private static int DeepestNativeTable(OfficeXmlNode story) {
            int deepest = 0;
            // Validate before review markup, equation inspection and font discovery walk the same stories.
            const int maximumStoryDepth = 512;
            var path = new Stack<(OfficeXmlNode Node, int Tables, int Controls)>();
            foreach (OfficeXmlNode node in story.DescendantElements()) {
                OfficeXmlNode parent = node.Parent;
                while (path.Count != 0 && path.Peek().Node != parent) path.Pop();
                if (path.Count >= maximumStoryDepth)
                    throw new InvalidDataException($"Word story nesting exceeds the PDF limit of {maximumStoryDepth} levels.");
                var enclosing = path.Count == 0 ? default : path.Peek();
                int tables = enclosing.Tables + (node.IsW("tbl") ? 1 : 0);
                int controls = enclosing.Controls + (node.IsW("sdt") ? 1 : 0);
                if (controls > MaximumNativeStructuredDocumentTagDepth)
                    throw new InvalidDataException($"Structured document tag nesting exceeds the supported limit of {MaximumNativeStructuredDocumentTagDepth} levels.");
                path.Push((node, tables, controls));
                deepest = Math.Max(deepest, tables);
            }
            return deepest;
        }

        private static void EnsureNativeTableDepth(int depth) {
            if (depth >= MaximumNativeTableNestingDepth) {
                throw new InvalidDataException(
                    $"Table nesting exceeds the supported limit of {MaximumNativeTableNestingDepth} levels.");
            }
        }

        private static IReadOnlyList<int> GetNativeStructuredBlockFootnoteNumbersForElement(IReadOnlyList<WordElement> elements, int index, NativeNoteNumbering footnoteNumbersById) {
            var seenKeys = new HashSet<NativeNoteKey>();
            var numbers = GetNativeFootnoteNumbersForElement(elements, index, footnoteNumbersById, seenKeys).ToList();
            var leadingKeys = new List<NativeNoteKey>();
            int previousIndex = index - 1;
            while (previousIndex >= 0 && (elements[previousIndex] is WordFootnote || elements[previousIndex] is WordEndnote)) {
                NativeNoteKey? key = GetNativeNoteKey(elements[previousIndex]);
                if (key.HasValue) leadingKeys.Add(key.Value);

                previousIndex--;
            }

            if (previousIndex < 0) {
                foreach (NativeNoteKey key in leadingKeys) {
                    if (footnoteNumbersById.TryGetValue(key, out int number) && seenKeys.Add(key)) numbers.Add(number);
                }
            }

            return numbers;
        }

        private static bool IsNativeCanvasOnlyVmlParagraph(OfficeXmlNode paragraph) {
            if (!HasNativeVmlCoverDrawing(paragraph)) {
                return false;
            }

            foreach (OfficeXmlNode text in paragraph.DescendantElements(WordXml.W, "t")) {
                if (string.IsNullOrWhiteSpace(text.InnerText)) {
                    continue;
                }

                bool insideTextBox = text.Ancestors().Any(ancestor =>
                    ancestor.NamespaceUri == "urn:schemas-microsoft-com:vml" ||
                    ancestor.LocalName == "txbxContent");
                if (!insideTextBox) {
                    return false;
                }
            }

            return true;
        }

        /// <summary>The value of the document property a control is bound to, if it has one.</summary>
        private static bool TryGetNativeBoundPropertyValue(WordDocument document, OfficeXmlNode control, out string? value) {
            OfficeXmlNode properties = control.WChild("sdtPr");
            value = properties.Exists && IsNativePropertyBoundStructuredBlock(properties) ? GetNativeBuiltInPropertyValue(document, properties) : null;
            return !string.IsNullOrWhiteSpace(value);
        }

        /// <summary>
        /// The property value Word shows in place of a control's content. Content that already shows the value once its deleted and
        /// hidden text is left out keeps its own paragraphs, formatting and review marks, and so does a control that is itself deleted.
        /// </summary>
        private static bool TryGetNativeReplacingPropertyValue(WordDocument document, OfficeXmlNode control, out string? value) {
            OfficeXmlNode content = control.WChild("sdtContent");
            return TryGetNativeBoundPropertyValue(document, control, out value) && !content.WChild("customXmlDelRangeEnd").Exists &&
                !HasSameNativeText(value!, string.Concat(EnumerateNativeStoryContent(content, removed: false).Where(node => node.IsW("t") && !IsNativeHiddenRunContent(document, node)).Select(text => text.InnerText)));
        }

        /// <summary>
        /// Writes the current value of a document property into each control in a line of text and into the paragraph of each block
        /// bound to it, whose stored text can be older. All that reads the document afterwards finds the text that is drawn.
        /// The value itself is not a tracked change. A date keeps the text it was picked with.
        /// </summary>
        private static void RefreshNativeBoundText(WordDocument snapshot, CancellationToken cancellationToken) {
            foreach (OfficeXmlNode story in new[] { snapshot.BodyNode(), snapshot.FootnotesNode(), snapshot.EndnotesNode() }.Concat(snapshot.HeaderFooterRootNodes())) {
                if (story.IsNone) continue;
                foreach (OfficeXmlNode block in story.DescendantElements().Where(node => node.IsW("sdt")).ToList()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (WordXml.IsRunContentControl(block)) {
                        if (IsNativeSimpleTextContentControl(block) && !HasNativeFieldMark(block) && TryGetNativeReplacingPropertyValue(snapshot, block, out string? text))
                            WriteNativeInlineBoundText(snapshot, block, text!);
                        continue;
                    }
                    OfficeXmlNode content = block.WChild("sdtContent");
                    // A control around a cell holds the paragraphs in that cell.
                    if (content.WElements("tc").Take(2).Count() == 1) content = content.WChild("tc");
                    if (!TryGetNativeReplacingPropertyValue(snapshot, block, out string? value) ||
                        string.Equals(block.WChild("sdtPr").WChild("alias").WVal()?.Trim(), "Date", StringComparison.OrdinalIgnoreCase) ||
                        !content.WChild("p").Exists || !content.Elements().All(child => child.IsW("p") || child.IsW("tcPr"))) continue;
                    // A control inside it would draw the value of its own property beside this one.
                    List<OfficeXmlNode> nodes = EnumerateNativeStoryContent(content, removed: true).ToList();
                    if (nodes.Any(node => node.IsW("sdt") && TryGetNativeBoundPropertyValue(snapshot, node, out _))) continue;
                    List<OfficeXmlNode> texts = nodes.Where(node => node.IsW("t") && !node.Elements().Any()).ToList();
                    // The value takes the place of drawn text, without a tracked change if there is any. A field draws its own result.
                    HashSet<OfficeXmlNode> results = FindNativeFieldResultTexts(content, nodes);
                    List<OfficeXmlNode> drawn = texts.Where(text => !results.Contains(text) && !IsNativeHiddenRunContent(snapshot, text) &&
                        !text.Ancestors().TakeWhile(ancestor => ancestor != content).Any(IsNativeRemovedContent)).ToList();
                    OfficeXmlNode target = drawn.OrderBy(text => text.Ancestors().TakeWhile(ancestor => ancestor != content).Any(ancestor => ancestor.IsTrackedChangeContainer())).FirstOrDefault();
                    // Where all text is deleted or hidden, the value takes the place of the first deletion or of the first text.
                    if (target.IsNone && results.Count == 0) {
                        OfficeXmlNode place = nodes.FirstOrDefault(node => IsNativeRemovedContent(node) && node.IsTrackedChangeContainer() && node.HasDescendant(WordXml.W, "delText"));
                        if (place.IsNone) place = texts.FirstOrDefault().Ancestor(WordXml.W, "r");
                        if (place.Exists) target = place.Parent.InsertBefore(CreateNativeBoundTextRun(snapshot, place, block, value!), place).WChild("t");
                    } else if (target.Exists) {
                        FormatNativeBoundText(snapshot, target.Parent, block);
                    }
                    if (target.IsNone) continue;
                    foreach (OfficeXmlNode text in texts) text.SetInnerText(text == target ? value! : string.Empty);
                    foreach (OfficeXmlNode change in nodes.Where(node => node.IsTrackedChangeContainer()).Reverse()) {
                        if (!IsNativeRemovedContent(change))
                            foreach (OfficeXmlNode child in change.Elements().ToList()) { child.Remove(); change.Parent.InsertBefore(child, change); }
                        change.Remove();
                    }
                    // The value takes one paragraph, however many the stored text had.
                    foreach (OfficeXmlNode paragraph in content.WElements("p").ToList())
                        if (paragraph != target.Ancestor(WordXml.W, "p") && !paragraph.DescendantElements().Any(node =>
                                node.LocalName is "drawing" or "pict" or "object" or "fldSimple" or "fldChar" or "sectPr")) paragraph.Remove();
                }
            }
        }

        private static void WriteNativeInlineBoundText(WordDocument document, OfficeXmlNode control, string value) {
            OfficeXmlNode content = control.WChild("sdtContent");
            if (content.IsNone) content = control.Append(control.CreateElement(WordXml.W, "sdtContent"));
            OfficeXmlNode[] stored = content.Elements().ToArray();
            OfficeXmlNode shown = content.InsertBefore(CreateNativeBoundTextRun(document, content, control, value), stored.FirstOrDefault(child => !IsMarker(child)));
            foreach (OfficeXmlNode child in stored)
                if (child != shown && !IsMarker(child)) child.Remove();

            // Bookmarks and comments around the text stay with it.
            static bool IsMarker(OfficeXmlNode child) => child.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" ||
                child.IsW("r") && child.WChild("commentReference").Exists;
        }

        private static OfficeXmlNode CreateNativeBoundTextRun(WordDocument document, OfficeXmlNode context, OfficeXmlNode control, string value) {
            OfficeXmlNode run = context.CreateElement(WordXml.W, "r");
            OfficeXmlNode text = run.Append(run.CreateElement(WordXml.W, "t"));
            text.SetInnerText(value);
            text.SetAttribute(WordXml.Xml, "space", "preserve");
            FormatNativeBoundText(document, run, control);
            return run;
        }

        /// <summary>
        /// Gives a run the formatting of a value that is written into a control. Word uses that of a bound control, whatever its stored
        /// text had. A control that only shows a prompt for a property has none of its own and keeps that of its visible text.
        /// </summary>
        private static void FormatNativeBoundText(WordDocument document, OfficeXmlNode run, OfficeXmlNode control) {
            OfficeXmlNode properties = control.WChild("sdtPr");
            OfficeXmlNode format = run.WChild("rPr");
            bool bound = properties.WChild("dataBinding").Exists;
            if (bound || run.Parent.IsNone) {
                if (format.Exists) format.Remove();
                format = bound ? properties.WChild("rPr") : EnumerateNativeStoryContent(control.WChild("sdtContent"), removed: true)
                    .FirstOrDefault(node => node.IsW("r") && !IsNativeHiddenRunContent(document, node)).WChild("rPr");
                if (format.Exists) format = run.InsertBefore(format.Clone(), run.FirstChild);
            }
            // A placeholder's grey belongs to the prompt it stood for.
            if (properties.WChild("showingPlcHdr").Exists && format.Exists) format.RemoveChildren(WordXml.W, "rStyle");
        }

        private static HashSet<OfficeXmlNode> FindNativeFieldResultTexts(OfficeXmlNode content, IReadOnlyList<OfficeXmlNode> nodes) {
            var results = new HashSet<OfficeXmlNode>();
            int depth = 0;
            foreach (OfficeXmlNode node in nodes) {
                if (node.IsW("fldChar")) depth = Math.Max(0, depth + (node.WAttr("fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 }));
                else if (node.IsW("t") && (depth > 0 || node.Ancestors().TakeWhile(ancestor => ancestor != content).Any(ancestor => ancestor.IsW("fldSimple")))) results.Add(node);
            }
            return results;
        }

        private static bool HasSameNativeText(string left, string right) =>
            left.Where(character => !char.IsWhiteSpace(character)).SequenceEqual(right.Where(character => !char.IsWhiteSpace(character)));

        private static bool IsNativePropertyBoundStructuredBlock(OfficeXmlNode properties) {
            OfficeXmlNode binding = properties.WChild("dataBinding");
            if (binding.Exists && !string.IsNullOrWhiteSpace(binding.WAttr("xpath"))) {
                return true;
            }

            return properties.WChild("showingPlcHdr").Exists;
        }

        private static bool HasNativeStructuredBlockContentAfter(OfficeXmlNode sdtBlock) {
            if (sdtBlock.IsNone) {
                return false;
            }

            for (OfficeXmlNode next = sdtBlock.NextSibling; !next.IsNone; next = next.NextSibling) {
                if (next.IsW("sectPr")) {
                    continue;
                }

                if (next.IsW("p")) {
                    if (IsNativePageBreakSeparator(next)) {
                        return false;
                    }

                    if (IsNativeEmptyParagraph(next)) {
                        continue;
                    }
                }

                return true;
            }

            return false;
        }

        private static bool IsNativeEmptyParagraph(OfficeXmlNode paragraph) {
            if (paragraph.HasDescendant(WordXml.W, "drawing") ||
                paragraph.DescendantElements().Any(element => element.LocalName == "pict" || element.NamespaceUri == "urn:schemas-microsoft-com:vml")) {
                return false;
            }

            return !paragraph.DescendantElements(WordXml.W, "t").Any(text => !string.IsNullOrWhiteSpace(text.InnerText));
        }

        private static bool IsNativePageBreakSeparator(OfficeXmlNode paragraph) =>
            paragraph.WChild("pPr").WChild("pageBreakBefore").OnOff() == true ||
            paragraph.DescendantElements(WordXml.W, "br").Any(breakElement => breakElement.WAttr("type") == "page");

        private static string? GetNativeBuiltInPropertyValue(WordDocument document, OfficeXmlNode properties) {
            if (properties.IsNone) {
                return null;
            }

            string? alias = properties.WChild("alias").WVal();
            string? xPath = properties.WChild("dataBinding").WAttr("xpath");
            return GetNativeBuiltInPropertyValue(document, alias, xPath);
        }

        private static string? GetNativeBuiltInPropertyValue(WordDocument document, string? alias, string? xPath) {
            string key = (alias ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(key) && !string.IsNullOrWhiteSpace(xPath)) {
                key = xPath!;
            }

            if (key.IndexOf("Company", StringComparison.OrdinalIgnoreCase) >= 0) {
                return EmptyToNull(document.ApplicationProperties?.Company);
            }

            if (key.Equals("Title", StringComparison.OrdinalIgnoreCase) ||
                key.IndexOf("Title[", StringComparison.OrdinalIgnoreCase) >= 0) {
                return EmptyToNull(document.Properties?.Title);
            }

            if (key.Equals("Subtitle", StringComparison.OrdinalIgnoreCase) ||
                key.Equals("Subject", StringComparison.OrdinalIgnoreCase)) {
                return EmptyToNull(document.Properties?.Subject);
            }

            if (key.Equals("Author", StringComparison.OrdinalIgnoreCase) ||
                key.Equals("Creator", StringComparison.OrdinalIgnoreCase)) {
                return EmptyToNull(document.Properties?.Author);
            }

            if (key.Equals("Date", StringComparison.OrdinalIgnoreCase)) {
                DateTimeOffset? date = document.Properties?.Created ??
                                 document.Properties?.Modified;
                return date?.ToLocalTime().ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            }

            return null;
        }

        private static string? EmptyToNull(string? value) =>
            string.IsNullOrWhiteSpace(value) ? null : value;

        private static string ResolveNativeBuiltInPropertyPlaceholders(WordDocument document, string text) {
            if (string.IsNullOrEmpty(text)) {
                return text;
            }

            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[company name]", "Company", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Company name]", "Company", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Company Name]", "Company", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document title]", "Title", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document Title]", "Title", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document subtitle]", "Subtitle", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document Subtitle]", "Subtitle", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Author]", "Author", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Date]", "Date", null);
            return text;
        }

        private static string ReplaceNativeBuiltInPropertyPlaceholder(WordDocument document, string text, string placeholder, string alias, string? xPath) {
            if (text.IndexOf(placeholder, StringComparison.Ordinal) < 0) {
                return text;
            }

            string? value = GetNativeBuiltInPropertyValue(document, alias, xPath);
            return string.IsNullOrWhiteSpace(value)
                ? text
                : text.Replace(placeholder, value);
        }

        private static void ApplyNativeSectionWatermark(PdfCore.PdfPageBuilder page, WordSection section, WordPdfExportOptions? options, NativeFontMap nativeFontMap) {
            if (HasNativeHeaderSpecificWatermarks(section)) {
                WordWatermark? defaultWatermark = ResolveNativeHeaderWatermark(section.ResolveDefaultHeader());
                bool defaultApplied = ApplyNativeWatermark(page.Watermark, defaultWatermark, options, "default header watermark", nativeFontMap);
                if (section.PageSetup.DifferentFirstPage) {
                    WordWatermark? firstWatermark = ResolveNativeHeaderWatermark(section.ResolveFirstHeader());
                    bool firstApplied = ApplyNativeWatermark(page.FirstPageWatermark, firstWatermark, options, "first header watermark", nativeFontMap);
                    SuppressMissingFirstPageWatermark(page, defaultApplied, firstApplied);
                }

                if (section.DocumentOddEvenSettingEnabled) {
                    WordWatermark? evenWatermark = ResolveNativeHeaderWatermark(section.ResolveEvenHeader());
                    bool evenApplied = ApplyNativeWatermark(page.EvenPagesWatermark, evenWatermark, options, "even header watermark", nativeFontMap);
                    SuppressMissingEvenPagesWatermark(page, defaultApplied, evenApplied);
                }

                return;
            }

            WordWatermark? watermark = ResolveNativeHeaderWatermark(section.ResolveDefaultHeader());
            _ = ApplyNativeWatermark(page.Watermark, watermark, options, "default header watermark", nativeFontMap);
        }

        private static bool ApplyNativeWatermark(
            Func<PdfCore.PdfWatermarkOptions?, PdfCore.PdfPageBuilder> apply,
            WordWatermark? watermark,
            WordPdfExportOptions? options,
            string source, NativeFontMap nativeFontMap) {
            if (watermark == null) {
                return false;
            }

            PdfCore.PdfWatermarkOptions? pdfWatermark = CreateNativeImageWatermark(watermark, options, source)
                ?? CreateNativeTextWatermark(watermark, nativeFontMap);
            apply(pdfWatermark);
            return pdfWatermark != null;
        }

        private static void SuppressMissingFirstPageWatermark(PdfCore.PdfPageBuilder page, bool defaultWatermark, bool firstWatermark) {
            if (defaultWatermark && !firstWatermark) {
                page.SuppressFirstPageWatermark();
            }
        }

        private static void SuppressMissingEvenPagesWatermark(PdfCore.PdfPageBuilder page, bool defaultWatermark, bool evenWatermark) {
            if (defaultWatermark && !evenWatermark) {
                page.SuppressEvenPagesWatermark();
            }
        }

        private static PdfCore.PdfWatermarkOptions? CreateNativeTextWatermark(WordWatermark? watermark, NativeFontMap nativeFontMap) {
            if (watermark == null) {
                return null;
            }

            if (string.IsNullOrWhiteSpace(watermark.Text)) {
                return null;
            }

            var pdfWatermark = new PdfCore.PdfWatermarkOptions {
                Text = watermark.Text,
                Font = PdfCore.PdfStandardFont.HelveticaBold,
                FontSize = global::OfficeIMO.OfficeLength.Points(54D),
                Color = global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184),
                Opacity = 1D,
                Rotation = 0D
            };
            if (watermark.RotationDegrees is double rotation) {
                pdfWatermark.Rotation = rotation;
            }

            global::OfficeIMO.OfficeColor? color = ParseNativeWatermarkColor(watermark.ColorValue);
            if (color.HasValue) {
                pdfWatermark.Color = color.Value;
            }

            double? opacity = watermark.Opacity;
            if (opacity.HasValue) {
                pdfWatermark.Opacity = opacity.Value;
            }

            if (watermark.Width is { } width && watermark.Height is { } height &&
                width > global::OfficeIMO.OfficeLength.Zero && height > global::OfficeIMO.OfficeLength.Zero) {
                // Word fits the text to the shape whatever its own size.
                pdfWatermark.Width = width;
                pdfWatermark.Height = height;
                pdfWatermark.FitTextToBox = true;
                pdfWatermark.BoxOnPage = watermark.OnPage;
            } else if (watermark.NativeFontSizePoints is > 0D) {
                pdfWatermark.FontSize = global::OfficeIMO.OfficeLength.Points(watermark.NativeFontSizePoints.Value);
            }

            if (!TryResolveNativeMappedFont(watermark.FontFamily, nativeFontMap, out PdfCore.PdfStandardFont mappedFont)) {
                mappedFont = PdfCore.PdfStandardFont.Helvetica;
            }
            pdfWatermark.Font = PdfCore.PdfStandardFontMapper.GetStyledFont(mappedFont, watermark.IsBold, watermark.IsItalic);

            return pdfWatermark;
        }

        private static PdfCore.PdfWatermarkOptions? CreateNativeImageWatermark(WordWatermark? watermark, WordPdfExportOptions? options, string source) {
            if (watermark == null || !watermark.HasImage) {
                return null;
            }

            if (!watermark.TryGetImageBytes(out byte[] bytes, out string? unsupportedReason, options?.CancellationToken ?? default)) {
                if (options != null) {
                    AddNativeExportWarning(
                        options,
                        "native-watermark-image-unsupported",
                        source,
                        "Word image watermark was not exported because the image part could not be read. " + unsupportedReason);
                }

                return null;
            }

            if (!TryPrepareNativePdfImageBytes(bytes, out byte[] preparedBytes, out unsupportedReason, options?.CancellationToken ?? default)) {
                if (options != null) {
                    AddNativeExportWarning(
                        options,
                        "native-watermark-image-unsupported",
                        source,
                        "Word image watermark was not exported because the shared PDF raster pipeline could not prepare it. " + unsupportedReason);
                }

                return null;
            }

            // A washed-out watermark says so in its picture effects. Without them Word draws the picture in full strength.
            preparedBytes = ApplyNativePictureEffects(preparedBytes, default, watermark.ImageDataNode, options, source, options?.CancellationToken ?? default);
            double width = watermark.Width?.ToPoints() is double widthPoints && widthPoints > 0D ? widthPoints : 144D;
            double height = watermark.Height?.ToPoints() is double heightPoints && heightPoints > 0D ? heightPoints : 144D;
            var pdfWatermark = new PdfCore.PdfWatermarkOptions {
                ImageBytes = preparedBytes,
                Width = global::OfficeIMO.OfficeLength.Points(width),
                Height = global::OfficeIMO.OfficeLength.Points(height),
                Opacity = 1D,
                Rotation = 0D,
                ImageBetweenMargins = (!watermark.OnPage.Across, !watermark.OnPage.Down)
            };
            if (watermark.RotationDegrees is double rotation) {
                pdfWatermark.Rotation = rotation;
            }

            double? opacity = watermark.Opacity;
            if (opacity.HasValue) {
                pdfWatermark.Opacity = opacity.Value;
            }

            return pdfWatermark;
        }

        private static bool HasNativeHeaderSpecificWatermarks(WordSection section) {
            if (!section.PageSetup.DifferentFirstPage && !section.DocumentOddEvenSettingEnabled) {
                return false;
            }

            return HasNativeWatermark(section.ResolveDefaultHeader()) ||
                   HasNativeWatermark(section.ResolveFirstHeader()) ||
                   HasNativeWatermark(section.ResolveEvenHeader());
        }

        private static bool HasNativeWatermark(WordHeaderFooter? headerFooter) =>
            ResolveNativeHeaderWatermark(headerFooter) != null;

        // Word also writes a text watermark as a plain header paragraph without its
        // building-block wrapper; it still paints behind the page like the wrapped form.
        private static WordWatermark? ResolveNativeHeaderWatermark(WordHeaderFooter? headerFooter) {
            if (headerFooter == null) return null;
            WordDocument document = headerFooter.Document;
            WordWatermark? watermark = headerFooter.Watermarks.FirstOrDefault(mark => IsNativeRenderableWatermark(document, mark));
            if (watermark != null) return watermark;
            return WordWatermark.FromPictures(document, headerFooter.StoryRoot).FirstOrDefault(mark => IsNativeRenderableWatermark(document, mark));
        }

        /// <summary>A header's watermark picture, which <see cref="ApplyNativeSectionWatermark"/> draws behind the page.</summary>
        private static bool IsNativeHeaderWatermarkPicture(OfficeXmlNode picture) =>
            picture.IsW("pict") && WordWatermark.IsWatermarkPicture(picture) && picture.Ancestor(WordXml.W, "hdr").Exists;

        // A shape Word doesn't paint, through VML visibility or a hidden run around it, isn't a watermark either.
        // A deleted or moved one is painted for as long as the markup shows it.
        private static bool IsNativeRenderableWatermark(WordDocument document, WordWatermark mark) =>
            !mark.IsShapeHidden && (CurrentNativeReviewMarkup != null ||
                mark.PictureNode.Ancestor(WordXml.W, "del").IsNone && mark.PictureNode.Ancestor(WordXml.W, "moveFrom").IsNone) &&
            !IsNativeHiddenRunContent(document, mark.PictureNode) &&
            (!string.IsNullOrWhiteSpace(mark.Text) || mark.HasImage);

        private static global::OfficeIMO.OfficeColor? ParseNativeWatermarkColor(string? color) {
            global::OfficeIMO.OfficeColor? parsed = ParseNativeColor(color);
            if (parsed != null || string.IsNullOrWhiteSpace(color)) {
                return parsed;
            }

            string value = color!.Trim();
            if (value.Equals("silver", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(192, 192, 192);
            if (value.Equals("gray", StringComparison.OrdinalIgnoreCase) || value.Equals("grey", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D);
            if (value.Equals("black", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.Black;
            if (value.Equals("white", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.White;
            if (value.Equals("red", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0);
            if (value.Equals("green", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(0, 128, 0);
            if (value.Equals("blue", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255);

            return null;
        }
    }
}
