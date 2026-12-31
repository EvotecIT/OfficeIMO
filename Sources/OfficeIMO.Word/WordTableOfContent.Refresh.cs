using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    public partial class WordTableOfContents {
        private const string DefaultTocInstruction = " TOC \\o \"1-3\" \\h \\z \\u ";
        private const string DefaultNoContentText = "No table of contents entries found.";

        /// <summary>
        /// Regenerates visible table-of-contents entries from body heading paragraphs.
        /// </summary>
        /// <remarks>
        /// This deterministic refresh uses explicit page breaks to estimate page numbers. Entries belong to the TOC
        /// field result so Word can replace them during a full layout-aware update when the document is opened.
        /// </remarks>
        /// <returns>A report describing the generated entries and skipped headings.</returns>
        public WordTableOfContentsRefreshReport Refresh() {
            string instruction = GetTocInstruction();
            string noContentText = GetNoContentText();
            ISet<int> pageNumberSuppressedLevels = GetTocPageNumberSuppressedLevels(instruction);
            string pageNumberSeparator = GetTocPageNumberSeparator(instruction);
            TocHeadingEntry[] included = CollectIncludedEntries(instruction, out int skipped);

            ReplaceContentWithFieldResult(instruction, noContentText, included, pageNumberSuppressedLevels, pageNumberSeparator);
            QueueUpdateOnOpen(force: true);

            return new WordTableOfContentsRefreshReport(
                included.Select(heading => heading.ToPublicEntry()).ToArray(),
                skipped,
                "Estimated from explicit page breaks; Word may recalculate layout on open.");
        }

        /// <summary>
        /// Rewrites the table as a complete TOC field whose result holds one hyperlinked entry per heading, with the
        /// page number of each entry in a <c>PAGEREF</c> field, as Word writes it. Page numbers start as explicit-break
        /// estimates; field update refreshes the <c>PAGEREF</c> fields.
        /// </summary>
        internal WordTableOfContentsRefreshReport RegenerateFieldResult() {
            string instruction = GetTocInstruction();
            string noContentText = GetNoContentText();
            ISet<int> pageNumberSuppressedLevels = GetTocPageNumberSuppressedLevels(instruction);
            string pageNumberSeparator = GetTocPageNumberSeparator(instruction);
            TocHeadingEntry[] included = CollectIncludedEntries(instruction, out int skipped);

            ReplaceContentWithFieldResult(instruction, noContentText, included, pageNumberSuppressedLevels, pageNumberSeparator);

            return new WordTableOfContentsRefreshReport(
                included.Select(_ => _.ToPublicEntry()).ToArray(),
                skipped,
                "Written as a TOC field result; page numbers are PAGEREF fields refreshed by field update.");
        }

        /// <summary>
        /// Finds every table-of-contents content control in the document body, in document order.
        /// </summary>
        internal static IReadOnlyList<WordTableOfContents> GetTablesOfContents(WordDocument document) {
            if (document._ownedModel is { BodyHasFieldsOrContentControls: false }) return Array.Empty<WordTableOfContents>();
            OfficeXmlNode body = WordFieldInventory.BodyNode(document);
            var tables = new List<WordTableOfContents>();
            foreach (OfficeXmlNode control in EnumerateTocElements(body, "sdt")) {
                if (IsTocGallery(control) && IsBlockTocControl(control) && WrapImportedTable(document, control) is { } table)
                    tables.Add(table);
            }
            if (tables.Count == 0 && WrapBareTable(document, body) is { } imported) tables.Add(imported);
            return tables;
        }

        private TocHeadingEntry[] CollectIncludedEntries(string instruction, out int skipped) {
            if (ContentNode.IsNone) {
                throw new InvalidOperationException("Table of contents content block is missing.");
            }

            OfficeXmlNode body = WordFieldInventory.BodyNode(_document);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            if (_document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);

            var headings = new List<TocHeadingEntry>();
            var bookmarks = new TocBookmarkState(body);
            foreach (ListedParagraph listed in EnumerateListedParagraphs(instruction)) {
                string text = listed.FieldText ?? GetParagraphText(listed.Paragraph);
                if (string.IsNullOrWhiteSpace(text)) continue;
                if (listed.FieldText == null) RemoveImportedTableTocBookmarks(listed.Paragraph, bookmarks);
                string bookmarkName = EnsureBookmark(listed.Paragraph, bookmarks, headings.Count);
                headings.Add(new TocHeadingEntry(text, listed.Level, listed.PageNumber, bookmarkName, listed.ApplyLevelRange, listed.HidesPageNumber));
            }

            // Reading the levels goes through the whole table of contents, so it is read once rather than for each heading.
            (int minLevel, int maxLevel) = GetConfiguredLevels();
            var included = headings
                .Where(_ => !_.ApplyLevelRange || (_.Level >= minLevel && _.Level <= maxLevel))
                .ToArray();
            skipped = headings.Count - included.Length;
            return included;
        }

        /// <summary>
        /// A paragraph that a table of contents lists. The text is that of its TC field, or null for the text of the paragraph
        /// itself, which can be empty.
        /// </summary>
        internal readonly record struct ListedParagraph(OfficeXmlNode Paragraph, OfficeXmlNode Field, string? FieldText, int Level, bool ApplyLevelRange, int PageNumber, bool HidesPageNumber = false);

        /// <summary>The levels whose entries show no page number, and the text between the entry and the page number of the others.</summary>
        internal (ISet<int> LevelsWithoutPageNumber, string Separator) ReadPageNumberSwitches() {
            string instruction = GetTocInstruction();
            return (GetTocPageNumberSuppressedLevels(instruction), GetTocPageNumberSeparator(instruction));
        }

        /// <summary>
        /// The paragraphs that this table lists by the switches of its field, in the order of its entries. Reads what a refresh
        /// lists, without changing the document.
        /// </summary>
        internal IReadOnlyList<ListedParagraph> ReadListedParagraphs() {
            if (ContentNode.IsNone || ListsOtherThanHeadings) return Array.Empty<ListedParagraph>();
            (int minLevel, int maxLevel) = GetConfiguredLevels();
            return EnumerateListedParagraphs(GetTocInstruction())
                .Where(listed => !listed.ApplyLevelRange || (listed.Level >= minLevel && listed.Level <= maxLevel)).ToArray();
        }

        // Each paragraph is read when the caller asks for the next one, so the caller can add a bookmark to the one it has.
        private IEnumerable<ListedParagraph> EnumerateListedParagraphs(string instruction) {
            const int W = TocNamespace;
            const string Word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";
            OfficeXmlNode body = WordFieldInventory.BodyNode(_document);
            string? tcEntryTypeFilter = GetTocEntryTypeFilter(instruction);
            IReadOnlyDictionary<string, int> customStyleLevels = GetTocCustomStyleLevels(instruction);
            TocSourceOptions sourceOptions = GetTocSourceOptions(instruction, customStyleLevels);
            HashSet<OfficeXmlNode>? scopedParagraphs = GetTocBookmarkScope(instruction) is { } bookmarkScope
                ? FindScopedHeadingParagraphs(body, bookmarkScope) : null;
            var styles = new TocStyles(GetTocStylesRoot());

            OfficeXmlNode control = SdtNode;
            var sectionStarts = new WordSectionPageStarts(body);
            int pageNumber = 1;
            foreach (OfficeXmlNode child in body.Children()) {
                if (child == control) continue;
                if (child.Is(W, "p")) {
                    foreach (ListedParagraph listed in ReadParagraph(child)) yield return listed;
                } else if (child.Is(W, "tbl") || child.Is(W, "sdt")) {
                    foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(child)) {
                        if (!node.Is(W, "p") || node.AncestorOrSelf(W, "txbxContent").Exists) continue;
                        foreach (ListedParagraph listed in ReadParagraph(node)) yield return listed;
                    }
                }
            }

            IEnumerable<ListedParagraph> ReadParagraph(OfficeXmlNode paragraph) {
                OfficeXmlNode properties = paragraph.Child(W, "pPr");
                if (HasTocPageBreakBefore(properties)) pageNumber++;

                if (!paragraph.AncestorOrSelf(W, "txbxContent").Exists) {
                    HashSet<string>? seenIds = null;
                    foreach (OfficeXmlNode candidate in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                        if (!candidate.Is(W, "p") || !candidate.AncestorOrSelf(W, "txbxContent").Exists ||
                            !sourceOptions.IncludeTocEntryFields && GetHeadingLevel(candidate, customStyleLevels, sourceOptions, styles) == null) continue;
                        string? id = candidate.Attributes().FirstOrDefault(attr => attr.NamespaceUri == Word2010 && attr.LocalName == "paraId").Value;
                        if (!string.IsNullOrWhiteSpace(id) && !(seenIds ??= new HashSet<string>(StringComparer.Ordinal)).Add(id!))
                            continue;
                        foreach (ListedParagraph listed in ReadEntries(candidate)) yield return listed;
                    }
                }
                foreach (ListedParagraph listed in ReadEntries(paragraph)) yield return listed;
                foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                    if (node.Is(W, "br") && node.Attribute(W, "type") == "page") pageNumber++;
                }
                if (sectionStarts.StartsNewPageAfter(paragraph)) pageNumber++;
            }

            IEnumerable<ListedParagraph> ReadEntries(OfficeXmlNode paragraph) {
                if (scopedParagraphs != null && !scopedParagraphs.Contains(paragraph)) yield break;

                if (GetHeadingLevel(paragraph, customStyleLevels, sourceOptions, styles) is { } heading)
                    yield return new ListedParagraph(paragraph, default, null, heading.Level, heading.ApplyLevelRange, pageNumber);

                if (!sourceOptions.IncludeTocEntryFields) yield break;
                foreach ((OfficeXmlNode field, string code) in EnumerateTocEntryInstructions(paragraph)) {
                    if ((scopedParagraphs == null || scopedParagraphs.Contains(field)) &&
                        TryReadTocEntry(code, tcEntryTypeFilter, out string text, out int level, out bool hidesPageNumber))
                        yield return new ListedParagraph(paragraph, field, text, level, ApplyLevelRange: false, pageNumber, hidesPageNumber);
                }
            }
        }

        private static HashSet<OfficeXmlNode> FindScopedHeadingParagraphs(OfficeXmlNode body, string name) {
            return FindBookmarkRange(body, name) is { } range
                ? CollectScopedParagraphs(body, range)
                : new HashSet<OfficeXmlNode>();
        }

        private static HashSet<OfficeXmlNode> CollectScopedParagraphs(OfficeXmlNode body, BookmarkRange range) {
            var paragraphs = new HashSet<OfficeXmlNode>();
            bool inRange = false;
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(body)) {
                if (node == range.Start) inRange = true;
                if (node == range.End) break;
                // A TC field counts by its own place, which matters in the paragraphs that the bookmark starts and ends in.
                if (inRange && (node.Is(TocNamespace, "p") || node.Is(TocNamespace, "fldSimple") || node.Is(TocNamespace, "fldChar"))) paragraphs.Add(node);
            }

            OfficeXmlNode first = FindBookmarkBoundaryParagraph(range.Start, atStart: true);
            OfficeXmlNode last = FindBookmarkBoundaryParagraph(range.End, atStart: false);
            if (first.Exists) paragraphs.Add(first);
            if (last.Exists) paragraphs.Add(last);
            return paragraphs;
        }

        private static OfficeXmlNode FindBookmarkBoundaryParagraph(OfficeXmlNode bookmark, bool atStart) {
            const int W = TocNamespace;
            OfficeXmlNode paragraph = bookmark.AncestorOrSelf(W, "p");
            if (paragraph.Exists) return paragraph;
            for (OfficeXmlNode sibling = atStart ? bookmark.NextSibling : bookmark.PreviousSibling; sibling.Exists;
                 sibling = atStart ? sibling.NextSibling : sibling.PreviousSibling) {
                if (sibling.Is(W, "p")) return sibling;
                if (sibling.LocalName == "extLst") continue;
                OfficeXmlNode root = sibling.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")
                    ? WordAlternateContentResolver.SelectBranch(sibling) : sibling;
                IEnumerable<OfficeXmlNode> nested = EnumerateTocElements(root, "p");
                paragraph = atStart ? nested.FirstOrDefault() : nested.LastOrDefault();
                if (paragraph.Exists) return paragraph;
            }
            return default;
        }

        // The TC fields of a paragraph in their order, without those of the text boxes in it.
        private static IEnumerable<(OfficeXmlNode Field, string Instruction)> EnumerateTocEntryInstructions(OfficeXmlNode paragraph) {
            const int W = TocNamespace;
            List<string>? current = null;
            OfficeXmlNode start = default;
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                bool simple = node.Is(W, "fldSimple"), mark = node.Is(W, "fldChar");
                if (!simple && !mark && !node.Is(W, "instrText") || node.AncestorOrSelf(W, "p") != paragraph) continue;
                if (simple) {
                    if (node.Attribute(W, "instr") is { } instruction && IsTocEntryInstruction(instruction)) yield return (node, instruction);
                } else if (mark) {
                    string? marker = node.Attribute(W, "fldCharType");
                    if (marker == "begin") {
                        current = new List<string>();
                        start = node;
                    } else if (marker == "end" && current != null) {
                        string instruction = string.Concat(current);
                        if (IsTocEntryInstruction(instruction)) yield return (start, instruction);
                        current = null;
                    }
                } else {
                    string instruction = node.InnerText;
                    if (current != null) current.Add(instruction);
                    else if (IsTocEntryInstruction(instruction)) yield return (node, instruction);
                }
            }
        }

        private static bool IsTocEntryInstruction(string? instruction) {
            if (string.IsNullOrWhiteSpace(instruction)) {
                return false;
            }

            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction!);
            return parsed.FieldType == WordFieldType.TC;
        }

        /// <summary>Reads a TC field that this table lists: one with text, a valid level and the entry type the table asks for.</summary>
        private static bool TryReadTocEntry(string instruction, string? tcEntryTypeFilter, out string text, out int level, out bool hidesPageNumber) {
            hidesPageNumber = false;
            text = string.Empty;
            level = 1;
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TC || parsed.Diagnostics.Count > 0) {
                return false;
            }

            text = TrimFieldArgument(parsed.Instructions.FirstOrDefault());
            if (text.Length == 0) {
                return false;
            }

            // Word takes C, for contents, as the type where either field names none.
            string? entryType = GetSingleSwitchValue(parsed, "\\f", normalizeQuotes: true);
            if (!string.Equals(string.IsNullOrEmpty(entryType) ? "C" : entryType, string.IsNullOrEmpty(tcEntryTypeFilter) ? "C" : tcEntryTypeFilter,
                StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            string? levelValue = GetSingleSwitchValue(parsed, "\\l", normalizeQuotes: true);
            if (levelValue != null) {
                if (!int.TryParse(levelValue, NumberStyles.None, CultureInfo.InvariantCulture, out int parsedLevel)) {
                    return false;
                }

                level = ClampLevel(parsedLevel);
            }

            hidesPageNumber = HasTocSwitch(parsed, "\\n");
            return true;
        }

        private OfficeXmlNode GetTitleParagraphNode() {
            // Paragraphs from the table's field onwards belong to its result. A title can contain other fields.
            OfficeXmlNode generatedField = EnumerateFieldInstructions(ContentNode)
                .Where(field => GetFieldType(field.Instruction) is WordFieldType.TOC or WordFieldType.Index)
                .Select(field => field.Start).FirstOrDefault();
            foreach (OfficeXmlNode paragraph in ContentNode.Children(TocNamespace, "p")) {
                if (generatedField.IsInside(paragraph)) return default;
                if (!IsGeneratedResultStyle(paragraph.Child(TocNamespace, "pPr").Child(TocNamespace, "pStyle")
                    .Attribute(TocNamespace, "val"))) return paragraph;
            }
            return default;
        }

        private static bool IsGeneratedResultStyle(string? styleId) {
            if (string.IsNullOrWhiteSpace(styleId)) {
                return false;
            }

            return Regex.IsMatch(styleId!, "^(TOC|Index)[1-9]$") ||
                   string.Equals(styleId, "TableofFigures", StringComparison.Ordinal);
        }

        // Set when this instance wrote heading entries during a save, so later saves keep them current.
        private bool _entriesWrittenOnSave;

        /// <summary>
        /// Writes heading entries on save for a table of contents this library created, while it
        /// still holds only its placeholder or entries an earlier save wrote. Caption lists, indexes
        /// and entries the caller refreshed or edited are left alone.
        /// </summary>
        internal void RefreshEntriesOnSave() {
            const int W = TocNamespace;
            if (ContentNode.IsNone) return;
            var instructions = WordFieldInventory.EnumerateFieldContent(SdtNode)
                .Select(node => node.Is(W, "fldSimple") ? node.Attribute(W, "instr") :
                    node.Is(W, "instrText") ? node.InnerText : null)
                .Where(text => !string.IsNullOrWhiteSpace(text))
                .Select(text => text!.Trim())
                .Where(text => !text.StartsWith("PAGEREF", StringComparison.OrdinalIgnoreCase) &&
                    !text.StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (instructions.Count == 0 ||
                instructions.Any(text => !text.StartsWith("TOC", StringComparison.OrdinalIgnoreCase) ||
                    Regex.IsMatch(text, @"\\[cfl]\b", RegexOptions.IgnoreCase))) return;
            if (!_entriesWrittenOnSave && WordFieldInventory.EnumerateFieldContent(ContentNode)
                .Any(style => style.Is(W, "pStyle") && style.Attribute(W, "val") is { } id &&
                    (WordBuiltInStyleNames.GetTocLevel(_document._ownedModel is { } model ?
                        model.Styles.GetBuiltInStyleId(id) : _document.GetBuiltInStyleId(id)) > 0 ||
                        id.StartsWith("TOC", StringComparison.Ordinal) && id.Length > 3 && char.IsDigit(id[3])))) return;
            Refresh();
            _entriesWrittenOnSave = true;
        }

        private string GetTocInstruction() {
            const int W = TocNamespace;
            OfficeXmlNode[] markup = WordFieldInventory.EnumerateFieldContent(SdtNode).ToArray();
            foreach (OfficeXmlNode node in markup) {
                if (node.Is(W, "fldSimple") && node.Attribute(W, "instr") is { } instruction && IsTocInstruction(instruction))
                    return instruction;
            }

            foreach (OfficeXmlNode paragraph in markup) {
                if (!paragraph.Is(W, "p")) continue;
                foreach (string instruction in EnumerateComplexFieldInstructions(paragraph)) {
                    if (IsTocInstruction(instruction)) return instruction;
                }
            }

            foreach (OfficeXmlNode node in markup) {
                if (node.Is(W, "instrText") && IsTocInstruction(node.InnerText)) return node.InnerText;
            }

            return DefaultTocInstruction;
        }

        private static bool IsTocInstruction(string? instruction) {
            if (string.IsNullOrWhiteSpace(instruction)) {
                return false;
            }

            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction!);
            return parsed.FieldType == WordFieldType.TOC;
        }

        private static string? GetTocEntryTypeFilter(string instruction) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TOC || parsed.Diagnostics.Count > 0) {
                return null;
            }

            foreach (string fieldSwitch in parsed.Switches.Where(item => item.Trim().StartsWith("\\f", StringComparison.OrdinalIgnoreCase))) {
                string value = TrimFieldArgument(fieldSwitch.Trim().Substring(2).Trim());
                return value;
            }

            return null;
        }

        private static string? GetTocBookmarkScope(string instruction) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TOC || parsed.Diagnostics.Count > 0) {
                return null;
            }

            string? bookmarkName = null;
            foreach (string fieldSwitch in parsed.Switches.Where(item => item.Trim().StartsWith("\\b", StringComparison.OrdinalIgnoreCase))) {
                if (TryNormalizeIndexBookmarkName(fieldSwitch.Trim().Substring(2).Trim(), out string? parsedBookmarkName)) {
                    bookmarkName = parsedBookmarkName;
                }
            }

            return bookmarkName;
        }

        private IReadOnlyDictionary<string, int> GetTocCustomStyleLevels(string instruction) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TOC || parsed.Diagnostics.Count > 0) {
                return new Dictionary<string, int>(StringComparer.Ordinal);
            }

            var levels = new Dictionary<string, int>(StringComparer.Ordinal);
            var requestedNames = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (string fieldSwitch in parsed.Switches.Where(item => item.Trim().StartsWith("\\t", StringComparison.OrdinalIgnoreCase))) {
                string value = TrimFieldArgument(fieldSwitch.Trim().Substring(2).Trim());
                AddCustomStyleLevelPairs(value, levels, requestedNames);
            }

            if (levels.Count == 0) {
                return levels;
            }

            AddCustomStyleAliases(levels, requestedNames);
            return levels;
        }

        private static void AddCustomStyleLevelPairs(string value, Dictionary<string, int> levels, Dictionary<string, int> requestedNames) {
            if (string.IsNullOrWhiteSpace(value)) {
                return;
            }

            string[] parts = value.Split(',');
            for (int index = 0; index + 1 < parts.Length; index += 2) {
                string styleName = TrimFieldArgument(parts[index]);
                string levelValue = parts[index + 1].Trim();
                if (styleName.Length == 0 ||
                    !int.TryParse(levelValue, NumberStyles.None, CultureInfo.InvariantCulture, out int parsedLevel)) {
                    continue;
                }

                int level = ClampLevel(parsedLevel);
                // Keep explicit sources available as exact IDs, including IDs not defined in this document.
                levels[styleName] = level;
                requestedNames[styleName] = level;
            }
        }

        private OfficeXmlNode GetTocStylesRoot() =>
            WordPackageView.For(_document).Main?.FirstPart(WordPackageView.StylesRelationshipType)
                ?.RootNamed(TocNamespace, "styles") ?? default;

        /// <summary>The paragraph styles of the document, each with the styles it is based on.</summary>
        private sealed class TocStyles {
            private readonly Dictionary<string, OfficeXmlNode> _styles = new(StringComparer.Ordinal);
            private readonly Dictionary<string, IReadOnlyList<OfficeXmlNode>> _chains = new(StringComparer.Ordinal);

            internal TocStyles(OfficeXmlNode root) {
                foreach (OfficeXmlNode style in root.Children(TocNamespace, "style")) {
                    if (style.Attribute(TocNamespace, "styleId") is { } id && !_styles.ContainsKey(id)) _styles.Add(id, style);
                }
            }

            /// <summary>The style with this identifier after the styles it is based on; empty when the document does not define it.</summary>
            internal IReadOnlyList<OfficeXmlNode> GetChain(string styleId) {
                if (_chains.TryGetValue(styleId, out IReadOnlyList<OfficeXmlNode>? known)) return known;
                var chain = new List<OfficeXmlNode>();
                var visited = new HashSet<string>(StringComparer.Ordinal);
                for (string? id = styleId; id != null && visited.Add(id) && _styles.TryGetValue(id, out OfficeXmlNode style);
                     id = style.Child(TocNamespace, "basedOn").Attribute(TocNamespace, "val")) chain.Add(style);
                chain.Reverse();
                _chains.Add(styleId, chain);
                return chain;
            }
        }

        private void AddCustomStyleAliases(Dictionary<string, int> levels, IReadOnlyDictionary<string, int> requestedNames) {
            const int W = TocNamespace;
            foreach (OfficeXmlNode style in GetTocStylesRoot().Children(W, "style")) {
                if (style.Attribute(W, "type") != "paragraph") continue;
                string? styleId = style.Attribute(W, "styleId");
                string? name = style.Child(W, "name").Attribute(W, "val");
                if (!string.IsNullOrWhiteSpace(styleId) && !string.IsNullOrWhiteSpace(name) &&
                    requestedNames.TryGetValue(name!, out int level) && !levels.ContainsKey(styleId!)) {
                    levels.Add(styleId!, level);
                }
            }
        }

        private string GetNoContentText(string fallback = DefaultNoContentText) {
            string text = TextNoContent;
            return string.IsNullOrWhiteSpace(text) || (GetPlaceholderPart().IsNone && text == DefaultNoContentText) ? fallback : text;
        }

        private static (int Level, bool ApplyLevelRange)? GetHeadingLevel(OfficeXmlNode paragraph,
            IReadOnlyDictionary<string, int> customStyleLevels, TocSourceOptions sourceOptions, TocStyles styles) {
            const int W = TocNamespace;
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            string? styleId = properties.Child(W, "pStyle").Attribute(W, "val");
            IReadOnlyList<OfficeXmlNode> chain = string.IsNullOrWhiteSpace(styleId) ? Array.Empty<OfficeXmlNode>() : styles.GetChain(styleId!);
            int heading = GetBuiltInHeadingLevel(styleId, chain);
            if (sourceOptions.IncludeOutlineLevels && heading == 0 &&
                OfficeXmlViewValues.ParseInt32(properties.Child(W, "outlineLvl").Attribute(W, "val")) is >= 0 and <= 8 and int own)
                return (own + 1, true);
            if (sourceOptions.IncludeCustomStyles && !string.IsNullOrWhiteSpace(styleId) &&
                customStyleLevels.TryGetValue(styleId!, out int customLevel)) return (customLevel, false);
            if (heading > 0 && sourceOptions.IncludeHeadingStyles) return (heading, true);
            // Word lists a style with an outline level for \o as well. Only the own level of a paragraph needs \u.
            if (!sourceOptions.IncludeOutlineLevels && !sourceOptions.IncludeHeadingStyles) return null;
            return WordOutlineLevel.Get(sourceOptions.IncludeOutlineLevels ? properties : default, heading, chain) is > 0 and int level ? (level, true) : null;
        }

        // Importing styles can add a number to the name of a heading style that the document already has.
        private static int GetBuiltInHeadingLevel(string? styleId, IReadOnlyList<OfficeXmlNode> chain) {
            if (WordBuiltInStyleNames.GetHeadingLevel(styleId) is > 0 and int level) return level;
            if (chain.Count == 0 || chain[chain.Count - 1].Child(TocNamespace, "name").Attribute(TocNamespace, "val") is not { } name) return 0;
            Match match = Regex.Match(name, "^heading (?<level>[1-9])(_[0-9]+)?$", RegexOptions.IgnoreCase);
            return match.Success ? match.Groups["level"].Value[0] - '0' : 0;
        }

        private static TocSourceOptions GetTocSourceOptions(string instruction, IReadOnlyDictionary<string, int> customStyleLevels) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TOC || parsed.Diagnostics.Count > 0) {
                return TocSourceOptions.Default;
            }

            bool hasOutlineRange = HasTocSwitch(parsed, "\\o");
            bool hasOutlineLevels = HasTocSwitch(parsed, "\\u");
            bool hasCustomStyles = HasTocSwitch(parsed, "\\t") && customStyleLevels.Count > 0;
            bool hasTocEntryFields = HasTocSwitch(parsed, "\\f");
            bool hasCaptionSequence = HasTocSwitch(parsed, "\\c");
            bool hasExplicitSource = hasOutlineRange || hasOutlineLevels || hasCustomStyles || hasTocEntryFields || hasCaptionSequence;
            return new TocSourceOptions(
                includeHeadingStyles: hasOutlineRange || !hasExplicitSource,
                includeOutlineLevels: hasOutlineLevels || !hasExplicitSource,
                includeCustomStyles: hasCustomStyles,
                includeTocEntryFields: hasTocEntryFields);
        }

        private static bool HasTocSwitch(WordFieldInventory.ParsedFieldInstruction parsed, string switchName) {
            return parsed.Switches.Any(item => item.Trim().StartsWith(switchName, StringComparison.OrdinalIgnoreCase));
        }

        private static string GetParagraphText(OfficeXmlNode paragraph) {
            const int W = TocNamespace;
            bool inTextBox = paragraph.AncestorOrSelf(W, "txbxContent").Exists;
            return string.Concat(WordFieldInventory.EnumerateFieldContent(paragraph)
                .Where(node => node.Is(W, "t") && (inTextBox || !node.AncestorOrSelf(W, "txbxContent").Exists))
                .Select(node => node.InnerText));
        }

        private static string? GetSingleSwitchValue(WordFieldInventory.ParsedFieldInstruction parsed, string switchName, bool normalizeQuotes) {
            string? value = null;
            foreach (string fieldSwitch in parsed.Switches.Where(item => item.Trim().StartsWith(switchName, StringComparison.OrdinalIgnoreCase))) {
                if (value != null) {
                    return null;
                }

                string rawValue = fieldSwitch.Trim().Substring(switchName.Length).Trim();
                value = normalizeQuotes ? TrimFieldArgument(rawValue) : rawValue;
            }

            return value;
        }

        private static string TrimFieldArgument(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return string.Empty;
            }

            string trimmed = value!.Trim();
            if (trimmed.Length >= 2 && trimmed[0] == '"' && trimmed[trimmed.Length - 1] == '"') {
                return trimmed.Substring(1, trimmed.Length - 2);
            }

            return trimmed;
        }

        private string EnsureBookmark(OfficeXmlNode paragraph, TocBookmarkState bookmarks, int headingIndex) {
            const int W = TocNamespace;
            bool paragraphInTextBox = paragraph.AncestorOrSelf(W, "txbxContent").Exists;
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (!node.Is(W, "bookmarkStart") || (!paragraphInTextBox && node.AncestorOrSelf(W, "txbxContent").Exists))
                    continue;
                if (node.Attribute(W, "name") is { } name && !string.IsNullOrWhiteSpace(name)) return name;
            }

            string bookmarkName = bookmarks.AllocateName(headingIndex);
            int nextId = bookmarks.AllocateId();
            _document.ObserveBookmarkId(nextId);
            string bookmarkId = nextId.ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode start = paragraph.CreateElement(W, "bookmarkStart");
            start.SetAttribute(W, "name", bookmarkName);
            start.SetAttribute(W, "id", bookmarkId);
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            paragraph.InsertBefore(start, properties.Exists ? properties.NextSibling : paragraph.FirstChild);

            AppendTocChild(paragraph, "bookmarkEnd").SetAttribute(W, "id", bookmarkId);
            return bookmarkName;
        }

        private static void RemoveImportedTableTocBookmarks(OfficeXmlNode paragraph, TocBookmarkState bookmarks) {
            const int W = TocNamespace;
            OfficeXmlNode table = paragraph.AncestorOrSelf(W, "tbl");
            if (table.IsNone) return;

            foreach (OfficeXmlNode start in WordFieldInventory.EnumerateFieldContent(paragraph)
                .Where(node => node.Is(W, "bookmarkStart")).ToArray()) {
                string? name = start.Attribute(W, "name");
                string? id = start.Attribute(W, "id");
                if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(id) ||
                    !name!.StartsWith("_Toc", StringComparison.Ordinal)) continue;

                OfficeXmlNode end = WordFieldInventory.EnumerateFieldContent(table).FirstOrDefault(node =>
                    node.Is(W, "bookmarkEnd") && node.Attribute(W, "id") == id);
                if (end.IsNone) continue;

                start.Remove();
                end.Remove();
                bookmarks.Remove(name);
            }
        }

        private sealed class TocBookmarkState {
            private readonly OfficeXmlNode _body;
            private readonly HashSet<string> _names = new(StringComparer.Ordinal);
            private int? _maxId;

            internal TocBookmarkState(OfficeXmlNode body) {
                _body = body;
                _maxId = Scan(includeNames: true);
            }

            internal string AllocateName(int headingIndex) {
                string prefix = "_OfficeIMO_Toc_" + headingIndex.ToString(CultureInfo.InvariantCulture) + "_";
                int suffix = _names.Count;
                string name;
                do {
                    name = prefix + (suffix++).ToString(CultureInfo.InvariantCulture);
                } while (!_names.Add(name));
                return name;
            }

            internal int AllocateId() {
                int id = (_maxId ?? Scan(includeNames: false)) + 1;
                _maxId = id;
                return id;
            }

            internal void Remove(string name) {
                _names.Remove(name);
                _maxId = null;
            }

            private int Scan(bool includeNames) {
                const int W = TocNamespace;
                int maxId = 0;
                foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(_body, reserveInactiveCompatibilityIds: true)) {
                    bool isStart = node.Is(W, "bookmarkStart");
                    if (!isStart && !node.Is(W, "bookmarkEnd")) continue;
                    if (isStart && includeNames && node.Attribute(W, "name") is { } name && !string.IsNullOrWhiteSpace(name))
                        _names.Add(name);
                    if (int.TryParse(node.Attribute(W, "id"), NumberStyles.None, CultureInfo.InvariantCulture, out int id) && id > maxId)
                        maxId = id;
                }
                return maxId;
            }
        }

        private static ISet<int> GetTocPageNumberSuppressedLevels(string instruction) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TOC || parsed.Diagnostics.Count > 0) {
                return new HashSet<int>();
            }

            var levels = new HashSet<int>();
            foreach (string fieldSwitch in parsed.Switches.Where(item => item.Trim().StartsWith("\\n", StringComparison.OrdinalIgnoreCase))) {
                AddPageNumberSuppressedLevels(fieldSwitch.Trim().Substring(2).Trim(), levels);
            }

            return levels;
        }

        private static string GetTocPageNumberSeparator(string instruction) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.TOC || parsed.Diagnostics.Count > 0) {
                return "\t";
            }

            string? separator = null;
            foreach (string fieldSwitch in parsed.Switches.Where(item => item.Trim().StartsWith("\\p", StringComparison.OrdinalIgnoreCase))) {
                string rawValue = fieldSwitch.Trim().Substring(2).Trim();
                if (rawValue.Length == 0) {
                    continue;
                }

                separator = DecodeTocSeparator(TrimFieldArgument(rawValue));
            }

            return separator ?? "\t";
        }

        private static string DecodeTocSeparator(string value) {
            var builder = new System.Text.StringBuilder(value.Length);
            bool escaped = false;

            foreach (char current in value) {
                if (escaped) {
                    switch (current) {
                        case 't':
                            builder.Append('\t');
                            break;
                        case 'n':
                            builder.Append('\n');
                            break;
                        case 'r':
                            builder.Append('\r');
                            break;
                        default:
                            builder.Append(current);
                            break;
                    }

                    escaped = false;
                    continue;
                }

                if (current == '\\') {
                    escaped = true;
                    continue;
                }

                builder.Append(current);
            }

            if (escaped) {
                builder.Append('\\');
            }

            return builder.ToString();
        }

        private static void AddPageNumberSuppressedLevels(string value, HashSet<int> levels) {
            string rangeText = TrimFieldArgument(value);
            if (rangeText.Length == 0) {
                for (int level = 1; level <= 9; level++) {
                    levels.Add(level);
                }

                return;
            }

            string[] parts = rangeText.Split('-');
            if (parts.Length != 2 ||
                !int.TryParse(parts[0].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int startLevel) ||
                !int.TryParse(parts[1].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int endLevel)) {
                return;
            }

            int first = Math.Max(1, Math.Min(startLevel, endLevel));
            int last = Math.Min(9, Math.Max(startLevel, endLevel));
            for (int level = first; level <= last; level++) {
                levels.Add(level);
            }
        }

        private sealed class TocHeadingEntry {
            internal TocHeadingEntry(string text, int level, int pageNumber, string bookmarkName, bool applyLevelRange, bool hidesPageNumber) {
                Text = text;
                Level = level;
                PageNumber = pageNumber;
                BookmarkName = bookmarkName;
                ApplyLevelRange = applyLevelRange;
                HidesPageNumber = hidesPageNumber;
            }

            internal string Text { get; }

            internal int Level { get; }

            internal int PageNumber { get; }

            internal string BookmarkName { get; }

            internal bool ApplyLevelRange { get; }

            internal bool HidesPageNumber { get; }

            internal WordTableOfContentsEntry ToPublicEntry() {
                return new WordTableOfContentsEntry(Text, Level, PageNumber, BookmarkName);
            }
        }

        private readonly struct TocSourceOptions {
            internal static TocSourceOptions Default { get; } = new TocSourceOptions(
                includeHeadingStyles: true,
                includeOutlineLevels: true,
                includeCustomStyles: false,
                includeTocEntryFields: false);

            internal TocSourceOptions(bool includeHeadingStyles, bool includeOutlineLevels, bool includeCustomStyles, bool includeTocEntryFields) {
                IncludeHeadingStyles = includeHeadingStyles;
                IncludeOutlineLevels = includeOutlineLevels;
                IncludeCustomStyles = includeCustomStyles;
                IncludeTocEntryFields = includeTocEntryFields;
            }

            internal bool IncludeHeadingStyles { get; }

            internal bool IncludeOutlineLevels { get; }

            internal bool IncludeCustomStyles { get; }

            internal bool IncludeTocEntryFields { get; }
        }
    }
}
