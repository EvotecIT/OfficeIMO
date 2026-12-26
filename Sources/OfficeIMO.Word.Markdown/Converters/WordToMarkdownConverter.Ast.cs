using OfficeIMO.OpenXml.Internal;
using System.Diagnostics;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OmdListItem = OfficeIMO.Markdown.ListItem;
using OmdTableCell = OfficeIMO.Markdown.TableCell;

namespace OfficeIMO.Word.Markdown {
    internal partial class WordToMarkdownConverter {
        private int _visualFallbackResourceIndex;
        private readonly HashSet<string> _exportedImageFileNames = new(StringComparer.OrdinalIgnoreCase);

        private sealed class PendingListFrame {
            public PendingListFrame(int level, bool ordered, IMarkdownListBlock block) {
                Level = level;
                Ordered = ordered;
                Block = block;
            }

            public int Level { get; }
            public bool Ordered { get; }
            public IMarkdownListBlock Block { get; }
            public OmdListItem? LastItem { get; private set; }

            public void AddItem(OmdListItem item) {
                LastItem = item;
                switch (Block) {
                    case OrderedListBlock ordered:
                        ordered.AddItem(item);
                        break;
                    case UnorderedListBlock unordered:
                        unordered.AddItem(item);
                        break;
                }
            }
        }

        private void BuildMarkdownDocument(WordDocument document, MarkdownDocument markdown, WordMarkdownExportOptions options, CancellationToken cancellationToken) {
            _visualFallbackResourceIndex = 0;
            _exportedImageFileNames.Clear();
            var listIndices = WordDocumentTraversal.BuildListIndices(document);
            var listMarkers = WordDocumentTraversal.BuildResolvedListMarkers(document, cancellationToken);
            Dictionary<OfficeXmlNode, string> writtenLabels = BuildWrittenLabels(listMarkers);
            _writtenLabels = new(() => writtenLabels);
            _headingAnchorSlugs = BuildHeadingAnchorSlugs(document, writtenLabels);
            int sectionIndex = 0;
            foreach (var section in WordDocumentTraversal.EnumerateSections(document)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (options.IncludeHeadersAndFootersAsSemanticBlocks) {
                    AppendHeaderFooterSemanticBlocks(markdown, section, options, cancellationToken, sectionIndex);
                } else {
                    ReportOmittedRunningContent(section, sectionIndex, options, cancellationToken);
                }

                IReadOnlyList<WordElement> elements = section.Elements;
                if (elements.Count == 0) {
                    var combined = new List<WordElement>(section.Paragraphs.Count + section.Tables.Count);
                    combined.AddRange(section.Paragraphs);
                    combined.AddRange(section.Tables);
                    elements = combined;
                }

                AppendBlocksFromElements(
                    elements,
                    block => markdown.Add(block),
                    options,
                    listIndices,
                    cancellationToken,
                    allowQuoteHeuristic: true,
                    trimBoundaryWhitespace: false,
                    listMarkers: listMarkers);

                if (options.IncludeHeadersAndFootersAsSemanticBlocks) {
                    AppendFooterSemanticBlocks(markdown, section, options, cancellationToken, sectionIndex);
                }

                sectionIndex++;
            }

            AppendFootnotes(document, markdown, options);
            ReportOmittedComments(document, options);
        }

        private void AppendHeaderFooterSemanticBlocks(
            MarkdownDocument markdown,
            WordSection section,
            WordMarkdownExportOptions options,
            CancellationToken cancellationToken,
            int sectionIndex) {
            AppendHeaderFooterSemanticBlock(markdown, section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default), options, cancellationToken, sectionIndex, "default", isHeader: true);
            AppendHeaderFooterSemanticBlock(markdown, section.PageSetup.GetHeader(OfficeHeaderFooterKind.First), options, cancellationToken, sectionIndex, "first", isHeader: true);
            AppendHeaderFooterSemanticBlock(markdown, section.PageSetup.GetHeader(OfficeHeaderFooterKind.Even), options, cancellationToken, sectionIndex, "even", isHeader: true);
        }

        private void AppendFooterSemanticBlocks(
            MarkdownDocument markdown,
            WordSection section,
            WordMarkdownExportOptions options,
            CancellationToken cancellationToken,
            int sectionIndex) {
            AppendHeaderFooterSemanticBlock(markdown, section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default), options, cancellationToken, sectionIndex, "default", isHeader: false);
            AppendHeaderFooterSemanticBlock(markdown, section.PageSetup.GetFooter(OfficeHeaderFooterKind.First), options, cancellationToken, sectionIndex, "first", isHeader: false);
            AppendHeaderFooterSemanticBlock(markdown, section.PageSetup.GetFooter(OfficeHeaderFooterKind.Even), options, cancellationToken, sectionIndex, "even", isHeader: false);
        }

        private void AppendHeaderFooterSemanticBlock(
            MarkdownDocument markdown,
            WordHeaderFooter? headerFooter,
            WordMarkdownExportOptions options,
            CancellationToken cancellationToken,
            int sectionIndex,
            string slot,
            bool isHeader) {
            if (headerFooter == null) {
                return;
            }

            var blocks = new List<IMarkdownBlock>();
            AppendBlocksFromElements(
                headerFooter.Elements,
                block => blocks.Add(block),
                options,
                null,
                cancellationToken,
                allowQuoteHeuristic: true,
                trimBoundaryWhitespace: false);

            if (blocks.Count == 0) {
                return;
            }

            var infoString = BuildHeaderFooterFenceInfoString(isHeader, sectionIndex + 1, slot);
            var semanticKind = isHeader
                ? WordMarkdownSemanticBlocks.HeaderSemanticKind
                : WordMarkdownSemanticBlocks.FooterSemanticKind;

            markdown.Add(new SemanticFencedBlock(
                semanticKind,
                infoString,
                RenderMarkdownFragment(blocks)));
        }

        private static string BuildHeaderFooterFenceInfoString(bool isHeader, int sectionNumber, string slot) {
            var language = isHeader
                ? WordMarkdownSemanticBlocks.HeaderFenceLanguage
                : WordMarkdownSemanticBlocks.FooterFenceLanguage;
            return $"{language} section={sectionNumber} slot={slot}";
        }

        private static string RenderMarkdownFragment(IReadOnlyList<IMarkdownBlock> blocks) {
            var fragment = MarkdownDocument.Create();
            for (int i = 0; i < blocks.Count; i++) {
                fragment.Add(blocks[i]);
            }

            return NormalizeMarkdownLineEndings(fragment.ToMarkdown());
        }

        private void AddListParagraph(
            Action<IMarkdownBlock> addRootBlock,
            List<PendingListFrame> listStack,
            WordParagraph paragraph,
            WordDocumentTraversal.ListInfo listInfo,
            WordMarkdownExportOptions options,
            IReadOnlyDictionary<WordParagraph, (int Level, int Index)>? listIndices,
            bool hasCheckbox,
            bool checkboxChecked,
            bool trimBoundaryWhitespace,
            int renderLevel) {
            ValidateListLevel(listInfo.Level, options.MaxListNestingDepth);
            var paragraphBlocks = BuildParagraphBlocks(paragraph, options, hasCheckbox, checkboxChecked, allowQuoteHeuristic: false, trimBoundaryWhitespace: trimBoundaryWhitespace);
            paragraphBlocks = LiftLeadingPageBreakBlocks(addRootBlock, listStack, paragraphBlocks);

            IReadOnlyList<IMarkdownBlock> unsupportedContentBlocks = CreateUnsupportedParagraphContentBlocks(paragraph, options);
            if (unsupportedContentBlocks.Count > 0) {
                var extendedBlocks = new List<IMarkdownBlock>(paragraphBlocks.Count + unsupportedContentBlocks.Count);
                extendedBlocks.AddRange(paragraphBlocks);
                extendedBlocks.AddRange(unsupportedContentBlocks);
                paragraphBlocks = extendedBlocks;
            }

            if (!IsListItem(listInfo)) {
                // Markdown has no markerless list syntax. Keep nested content under its
                // visible parent instead of inventing a bullet or detaching the subtree.
                int parentDepth = Math.Min(renderLevel, listStack.Count);
                if (listStack.Count > parentDepth) {
                    listStack.RemoveRange(parentDepth, listStack.Count - parentDepth);
                }
                PendingListFrame? parent = listStack.Count > 0 ? listStack[listStack.Count - 1] : null;
                foreach (IMarkdownBlock block in paragraphBlocks) {
                    if (parent?.LastItem != null) parent.LastItem.AddNestedBlock(block);
                    else addRootBlock(block);
                }
                return;
            }

            EnsureListFrame(addRootBlock, listStack, listInfo, GetListStartForCurrentItem(paragraph, listInfo, listIndices), options.MaxListNestingDepth, renderLevel);
            var item = CreateListItem(paragraphBlocks, renderLevel, hasCheckbox, checkboxChecked);
            listStack[listStack.Count - 1].AddItem(item);
        }

        private static int GetListStartForCurrentItem(
            WordParagraph paragraph,
            WordDocumentTraversal.ListInfo listInfo,
            IReadOnlyDictionary<WordParagraph, (int Level, int Index)>? listIndices) {
            if (!listInfo.Ordered || listIndices == null) {
                return listInfo.Start;
            }

            return listIndices.TryGetValue(paragraph, out var current) && current.Level == listInfo.Level
                ? current.Index
                : listInfo.Start;
        }

        private static IReadOnlyList<IMarkdownBlock> LiftLeadingPageBreakBlocks(
            Action<IMarkdownBlock> addRootBlock,
            List<PendingListFrame> listStack,
            IReadOnlyList<IMarkdownBlock> paragraphBlocks) {
            int firstContentIndex = 0;
            while (firstContentIndex < paragraphBlocks.Count && IsPageBreakBlock(paragraphBlocks[firstContentIndex])) {
                firstContentIndex++;
            }

            if (firstContentIndex == 0) {
                return paragraphBlocks;
            }

            listStack.Clear();
            for (int i = 0; i < firstContentIndex; i++) {
                addRootBlock(paragraphBlocks[i]);
            }

            if (firstContentIndex == paragraphBlocks.Count) {
                return Array.Empty<IMarkdownBlock>();
            }

            var remainingBlocks = new List<IMarkdownBlock>(paragraphBlocks.Count - firstContentIndex);
            for (int i = firstContentIndex; i < paragraphBlocks.Count; i++) {
                remainingBlocks.Add(paragraphBlocks[i]);
            }

            return remainingBlocks;
        }

        private static bool IsPageBreakBlock(IMarkdownBlock block) {
            if (block is SemanticFencedBlock semanticBlock) {
                return string.Equals(semanticBlock.SemanticKind, WordMarkdownSemanticBlocks.PageBreakSemanticKind, StringComparison.Ordinal);
            }

            if (block is HtmlRawBlock htmlBlock) {
                return string.Equals(htmlBlock.Html, "<div style=\"page-break-after: always;\"></div>", StringComparison.OrdinalIgnoreCase);
            }

            return block is HorizontalRuleBlock;
        }

        private static void EnsureListFrame(Action<IMarkdownBlock> addRootBlock, List<PendingListFrame> listStack, WordDocumentTraversal.ListInfo listInfo, int start, int maximumDepth, int renderLevel) {
            int boundedLevel = ValidateListLevel(renderLevel, maximumDepth);

            int targetDepth = boundedLevel + 1;

            while (listStack.Count > targetDepth) {
                listStack.RemoveAt(listStack.Count - 1);
            }

            if (listStack.Count == targetDepth && listStack[targetDepth - 1].Ordered != listInfo.Ordered) {
                listStack.RemoveRange(targetDepth - 1, listStack.Count - (targetDepth - 1));
            }

            while (listStack.Count < targetDepth) {
                bool ordered = listInfo.Ordered;
                IMarkdownListBlock block = ordered ? new OrderedListBlock() : new UnorderedListBlock();
                if (block is OrderedListBlock orderedList && listStack.Count == targetDepth - 1) {
                    orderedList.Start = start;
                }

                if (listStack.Count == 0) {
                    addRootBlock((IMarkdownBlock)block);
                } else {
                    var parentFrame = listStack[listStack.Count - 1];
                    if (parentFrame.LastItem == null) {
                        var placeholder = new OmdListItem(new InlineSequence());
                        placeholder.Level = parentFrame.Level;
                        parentFrame.AddItem(placeholder);
                    }

                    parentFrame.LastItem!.AddNestedBlock((IMarkdownBlock)block);
                }

                listStack.Add(new PendingListFrame(listStack.Count, ordered, block));
            }
        }

        private static int ValidateListLevel(int level, int maximumDepth) {
            if (maximumDepth <= 0) {
                throw new ArgumentOutOfRangeException(nameof(WordMarkdownExportOptions.MaxListNestingDepth), "MaxListNestingDepth must be greater than zero.");
            }
            if (level < 0) throw new InvalidDataException("The Word list level is negative.");
            if (level >= maximumDepth) {
                throw new OfficeLimitExceededException("markdown", nameof(WordMarkdownExportOptions.MaxListNestingDepth), maximumDepth, message: $"The Word list level exceeds the {maximumDepth}-level Markdown nesting limit.");
            }
            return level;
        }

        private static OmdListItem CreateListItem(
            IReadOnlyList<IMarkdownBlock> paragraphBlocks,
            int level,
            bool hasCheckbox,
            bool checkboxChecked) {
            OmdListItem item;
            if (paragraphBlocks.Count > 0 && paragraphBlocks[0] is ParagraphBlock paragraphBlock) {
                item = hasCheckbox
                    ? OmdListItem.TaskInlines(paragraphBlock.Inlines, checkboxChecked)
                    : new OmdListItem(paragraphBlock.Inlines);

                bool requiresOrderedChildBlocks = paragraphBlocks
                    .Skip(1)
                    .Any(block => block is not ParagraphBlock);
                for (int i = 1; i < paragraphBlocks.Count; i++) {
                    if (!requiresOrderedChildBlocks && paragraphBlocks[i] is ParagraphBlock additionalParagraph) {
                        item.AddAdditionalParagraph(additionalParagraph.Inlines);
                    } else {
                        item.AddNestedBlock(paragraphBlocks[i]);
                    }
                }
            } else {
                item = hasCheckbox
                    ? OmdListItem.TaskInlines(new InlineSequence(), checkboxChecked)
                    : new OmdListItem(new InlineSequence());

                for (int i = 0; i < paragraphBlocks.Count; i++) {
                    item.AddNestedBlock(paragraphBlocks[i]);
                }
            }

            item.Level = Math.Max(0, level);
            return item;
        }

        // Runs whose text box becomes blocks of its own, so the paragraph around it does not repeat the text.
        private readonly HashSet<OfficeXmlNode> _separateTextBoxRuns = new();

        internal void MarkSeparateTextBoxes(IReadOnlyList<WordElement> elements) {
            foreach (WordParagraph box in elements.OfType<WordParagraph>().Where(item => item.IsTextBox)) {
                if (box.RunNode() is { Exists: true } run) _separateTextBoxRuns.Add(run);
            }
        }

        private IReadOnlyList<(string? Text, WordImage? Image, WordNoteMark? Note)> OrderedContent(WordParagraph run) =>
            run.GetOrderedContent(textBoxes: !_separateTextBoxRuns.Contains(run.RunNode()));

        private string CodeText(WordParagraph run) => string.Concat(OrderedContent(run).Select(item => item.Text));

        private bool HasContentBesideTextBoxes(WordParagraph paragraph) =>
            paragraph.GetRuns(WordContentControlExpansion.TextControls).Any(run => run.IsCheckBox
                || OrderedContent(run).Any(item => item.Text == null || !string.IsNullOrWhiteSpace(item.Text)));

        internal static IReadOnlyList<WordElement> ExpandBlockControls(IReadOnlyList<WordElement> elements, WordMarkdownExportOptions options, CancellationToken cancellationToken) {
            var projected = WordDocumentTraversal.ExpandBlockContentControls(elements, cancellationToken);
            if (!ReferenceEquals(projected, elements)) {
                const string message = "Word block content controls were exported as static content. Their editing behavior is not represented in Markdown.";
                options.DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(OfficeDiagnosticCodes.WordToMarkdownWarning,
                    message, OfficeConversionLossKind.Approximation, location: "BlockContentControl", format: "Word"));
                options.Warn(message);
            }
            return projected;
        }

        /// <summary>The element as Markdown text, for a chunk that holds part of the document; empty when its paragraph is already converted.</summary>
        internal string RenderElement(WordElement element, HashSet<OfficeXmlNode> convertedParagraphs, WordMarkdownExportOptions options, CancellationToken cancellationToken) {
            var blocks = new List<IMarkdownBlock>();
            AppendBlocksFromElements(new[] { element }, blocks.Add, options, null, cancellationToken, allowQuoteHeuristic: true, trimBoundaryWhitespace: false,
                convertedParagraphs: convertedParagraphs);
            return RenderMarkdownFragment(blocks);
        }

        private void AppendBlocksFromElements(
            IReadOnlyList<WordElement> elements,
            Action<IMarkdownBlock> addRootBlock,
            WordMarkdownExportOptions options,
            IReadOnlyDictionary<WordParagraph, (int Level, int Index)>? listIndices,
            CancellationToken cancellationToken,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace,
            IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker>? listMarkers = null,
            HashSet<OfficeXmlNode>? convertedParagraphs = null) {
            var projectedElements = ExpandBlockControls(elements, options, cancellationToken);
            MarkSeparateTextBoxes(projectedElements);

            var listStack = new List<PendingListFrame>();
            var markerlessAncestorLevels = new List<int>();
            convertedParagraphs ??= new HashSet<OfficeXmlNode>();

            for (int i = 0; i < projectedElements.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                var element = projectedElements[i];

                if (element is WordParagraph paragraph) {
                    if (paragraph.IsTextBox && paragraph.TextBox != null) {
                        if (HasContentBesideTextBoxes(paragraph)) AppendParagraph(paragraph);
                        listStack.Clear();
                        markerlessAncestorLevels.Clear();
                        AppendBlocksFromElements(
                            paragraph.TextBox.Elements,
                            addRootBlock,
                            options,
                            listIndices,
                            cancellationToken,
                            allowQuoteHeuristic: allowQuoteHeuristic,
                            trimBoundaryWhitespace: true,
                            listMarkers: listMarkers);
                        continue;
                    }

                    AppendParagraph(paragraph);
                    continue;
                }

                listStack.Clear();
                markerlessAncestorLevels.Clear();

                if (element is WordTableOfContents tableOfContent) {
                    addRootBlock(BuildTableOfContentsMarkerBlock(tableOfContent));
                    ReportRebuiltTableOfContents(options, tableOfContent.ListsMoreThanHeadings || tableOfContent.ListsOtherThanHeadings);
                    continue;
                }

                if (element is WordTable table) {
                    addRootBlock(BuildTableBlock(table, options, cancellationToken));
                    continue;
                }

                if (element is WordEmbeddedDocument embeddedDocument) {
                    var html = embeddedDocument.GetHtml();
                    if (!string.IsNullOrWhiteSpace(html)) {
                        addRootBlock(new HtmlRawBlock(html!.TrimEnd()));
                    } else {
                        AddUnsupportedContentBlock(addRootBlock, options, "embedded document");
                    }
                    continue;
                }

                AddUnsupportedContentBlock(addRootBlock, options, element.GetType().Name);
            }

            void AppendParagraph(WordParagraph paragraph) {
                bool hasRuns = false;
                try {
                    hasRuns = paragraph.GetRuns(WordContentControlExpansion.TextControls).Any();
                } catch (InvalidOperationException ex) {
                    Debug.WriteLine($"GetRuns() failed for paragraph during Markdown AST conversion: {ex.Message}");
                    hasRuns = false;
                }

                // A paragraph with runs is represented once per run. Only the first of them needs
                // conversion; skipping the remaining wrappers before grouping avoids repeatedly
                // rescanning an attacker-controlled run group.
                if (hasRuns && !convertedParagraphs.Add(paragraph.Node())) {
                    return;
                }

                ResolveParagraphCheckboxState(paragraph, out bool hasCheckbox, out bool checkboxChecked);

                WordDocumentTraversal.ListInfo? listInfo = listMarkers != null
                    ? listMarkers.TryGetValue(paragraph, out var marker) ? marker.Info : null
                    : WordDocumentTraversal.GetListInfo(paragraph);
                if (listInfo != null && !IsHeading(paragraph)) {
                    markerlessAncestorLevels.RemoveAll(level => level >= listInfo.Value.Level);
                    int renderLevel = Math.Max(0, listInfo.Value.Level - markerlessAncestorLevels.Count);
                    if (!IsListItem(listInfo.Value)) markerlessAncestorLevels.Add(listInfo.Value.Level);
                    AddListParagraph(addRootBlock, listStack, paragraph, listInfo.Value, options, listIndices, hasCheckbox, checkboxChecked, trimBoundaryWhitespace, renderLevel);
                    return;
                }

                listStack.Clear();
                markerlessAncestorLevels.Clear();
                var paragraphBlocks = BuildParagraphBlocks(paragraph, options, hasCheckbox, checkboxChecked, allowQuoteHeuristic, trimBoundaryWhitespace);
                foreach (var block in paragraphBlocks) {
                    addRootBlock(block);
                }

                foreach (IMarkdownBlock unsupportedContentBlock in CreateUnsupportedParagraphContentBlocks(paragraph, options)) {
                    addRootBlock(unsupportedContentBlock);
                }
            }
        }

        private IReadOnlyList<IMarkdownBlock> BuildParagraphBlocks(
            WordParagraph paragraph,
            WordMarkdownExportOptions options,
            bool hasCheckbox,
            bool checkboxChecked,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace = false) {
            const string codeLangPrefix = "CodeLang_";
            var blocks = new List<IMarkdownBlock>();

            IReadOnlyList<WordEquationOccurrence> equations = paragraph._document.EquationOccurrences(paragraph.Node());
            if (equations.Count > 0) {
                return BuildParagraphBlocksWithOrderedEquations(
                    paragraph,
                    equations,
                    options,
                    hasCheckbox,
                    allowQuoteHeuristic,
                    trimBoundaryWhitespace);
            }

            // An empty paragraph whose only visible content is a bottom border is how Word (and Markdown to
            // Word) draws a horizontal rule.
            if (!hasCheckbox && GetWrittenLabel(paragraph) == null && IsHorizontalRuleParagraph(paragraph)) {
                blocks.Add(new HorizontalRuleBlock());
                return blocks;
            }

            string? styleId = paragraph.StyleId;
            if (styleId is { Length: > 0 } sid && sid.StartsWith(codeLangPrefix, StringComparison.Ordinal)) {
                var runs = paragraph.GetRuns(WordContentControlExpansion.TextControls)
                    .Where(run => !run.IsCheckBox)
                    .Select(CodeText)
                    .Where(text => text.Length > 0)
                    .ToList();

                if (runs.Count > 0) {
                    string language = sid.Substring(codeLangPrefix.Length);
                    if (ParagraphContainsPageBreak(paragraph)) {
                        return BuildCodeParagraphBlocksWithPageBreaks(paragraph, options, language);
                    }

                    string code = string.Concat(runs);
                    blocks.Add(new CodeBlock(language, code));
                    return blocks;
                }
            }

            if (ParagraphContainsPageBreak(paragraph)) {
                return BuildParagraphBlocksWithPageBreaks(
                    paragraph,
                    options,
                    hasCheckbox,
                    allowQuoteHeuristic,
                    trimBoundaryWhitespace);
            }

            var inlines = BuildParagraphInlines(paragraph, options, trimBoundaryWhitespace);
            string? label = GetWrittenLabel(paragraph);
            return BuildParagraphBlocksFromInlines(
                paragraph,
                inlines,
                hasCheckbox,
                ref label,
                allowQuoteHeuristic,
                trimBoundaryWhitespace,
                labelAlone: true);
        }

        private static bool IsHorizontalRuleParagraph(WordParagraph paragraph) {
            OfficeXmlNode paragraphElement = paragraph.Node();
            string? bottom = paragraphElement.ModelChild("pPr").ModelChild("pBdr").ModelChild("bottom").WVal();
            if (bottom == null
                || !WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(bottom, out WordBorderStyle bottomStyle)
                || bottomStyle is WordBorderStyle.None or WordBorderStyle.Nil) return false;
            if (paragraphElement.ModelDescendants("t").Any(text => !string.IsNullOrWhiteSpace(text.InnerText))) return false;
            return !HasModelDescendant(paragraphElement, WordXml.W, "drawing")
                && !HasModelDescendant(paragraphElement, WordXml.W, "pict")
                && !HasModelDescendant(paragraphElement, WordXml.W, "object")
                && !HasModelDescendant(paragraphElement, WordXml.W, "fldChar")
                && !paragraphElement.ModelDescendants("fldSimple").Any(field => !IsRubyContent(field))
                && !paragraphElement.ModelDescendants("sdt").Any(WordConverterNodes.IsInlineContentControl)
                && !HasModelDescendant(paragraphElement, WordXml.M, "oMath");
        }

        private IReadOnlyList<IMarkdownBlock> BuildParagraphBlocksWithOrderedEquations(
            WordParagraph paragraph,
            IReadOnlyList<WordEquationOccurrence> equations,
            WordMarkdownExportOptions options,
            bool hasCheckbox,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace) {
            var blocks = new List<IMarkdownBlock>();
            InlineSequence inlines = CreateInlineSequence();
            string? preferredCodeFont = ResolveConfiguredCodeFont(options.CodeFontFamily);
            string? implicitCodeFont = ResolveImplicitCodeFont();
            bool checkboxPending = hasCheckbox;
            string? pendingLabel = GetWrittenLabel(paragraph);

            void FlushInlines(bool labelAlone) {
                IReadOnlyList<IMarkdownBlock> inlineBlocks = BuildParagraphBlocksFromInlines(
                    paragraph,
                    inlines,
                    checkboxPending,
                    ref pendingLabel,
                    allowQuoteHeuristic,
                    trimBoundaryWhitespace,
                    labelAlone);
                foreach (IMarkdownBlock block in inlineBlocks) {
                    blocks.Add(block);
                }
                if (inlineBlocks.Count > 0) {
                    checkboxPending = false;
                }
                inlines = CreateInlineSequence();
            }

            void AppendStandaloneBlock(IMarkdownBlock block) {
                if (allowQuoteHeuristic) {
                    int depth = GetBlockquoteDepth(paragraph);
                    if (depth > 0) {
                        block = WrapQuotedBlock(block, depth);
                    }
                }
                blocks.Add(block);
            }

            if (paragraph.PageBreakBefore) {
                IMarkdownBlock? pageBreakBefore = CreatePageBreakBlock(options);
                if (pageBreakBefore != null) {
                    AppendStandaloneBlock(pageBreakBefore);
                }
            }

            foreach (WordEquationContentSegment segment in WordConverterNodes.VisibleEquationContentSegments(paragraph.Node(), equations)) {
                if (segment.Equation != null) {
                    // The label stands before an equation that begins the paragraph.
                    FlushInlines(labelAlone: true);
                    string latex = segment.Equation.ToLatex();
                    if (!string.IsNullOrWhiteSpace(latex)) {
                        AppendStandaloneBlock(new CodeBlock("math", latex));
                    }
                    continue;
                }

                WordParagraph sourceRun = segment.CreateSourceParagraph(paragraph);
                if (segment.IsRunArtifact) {
                    if (IsBreakArtifact(segment.ArtifactNode()) &&
                        sourceRun.PageBreak != null) {
                        FlushInlines(labelAlone: false);
                        IMarkdownBlock? pageBreak = CreatePageBreakBlock(options);
                        if (pageBreak != null) {
                            AppendStandaloneBlock(pageBreak);
                        }
                    } else {
                        AppendEquationArtifact(
                            inlines,
                            sourceRun,
                            segment,
                            options,
                            preferredCodeFont,
                            implicitCodeFont);
                    }
                    continue;
                }

                if (!string.IsNullOrEmpty(segment.Text)) {
                    AppendRunInlines(
                        inlines,
                        sourceRun,
                        options,
                        preferredCodeFont,
                        implicitCodeFont,
                        segment.Text);
                }
            }

            FlushInlines(labelAlone: true);
            return blocks;
        }

        private IReadOnlyList<IMarkdownBlock> BuildCodeParagraphBlocksWithPageBreaks(
            WordParagraph paragraph,
            WordMarkdownExportOptions options,
            string language) {
            var blocks = new List<IMarkdownBlock>();
            var code = new StringBuilder();

            if (paragraph.PageBreakBefore) {
                AddCodeBlockIfNeeded(blocks, language, code);
                AddPageBreakBlock(blocks, options);
            }

            foreach (var run in paragraph.GetRuns(WordContentControlExpansion.TextControls)) {
                if (run.IsCheckBox) {
                    continue;
                }

                bool containsPageBreak = RunContainsPageBreak(run);
                string text = CodeText(run);
                if (text.Length == 0) {
                    if (containsPageBreak) {
                        AddCodeBlockIfNeeded(blocks, language, code);
                        AddPageBreakBlock(blocks, options);
                    }

                    continue;
                }

                if (containsPageBreak && text.IndexOf('\u2028') >= 0) {
                    int start = 0;
                    for (int i = 0; i < text.Length; i++) {
                        if (text[i] != '\u2028') {
                            continue;
                        }

                        if (i > start) {
                            code.Append(text.Substring(start, i - start));
                        }

                        AddCodeBlockIfNeeded(blocks, language, code);
                        AddPageBreakBlock(blocks, options);
                        start = i + 1;
                    }

                    if (start < text.Length) {
                        code.Append(text.Substring(start));
                    }

                    continue;
                }

                if (containsPageBreak) {
                    AddCodeBlockIfNeeded(blocks, language, code);
                    AddPageBreakBlock(blocks, options);
                    text = text.Replace("\u2028", string.Empty);
                }

                code.Append(text);
            }

            AddCodeBlockIfNeeded(blocks, language, code);
            return blocks;
        }

        private static void AddCodeBlockIfNeeded(List<IMarkdownBlock> blocks, string language, StringBuilder code) {
            if (code.Length == 0) {
                return;
            }

            blocks.Add(new CodeBlock(language, code.ToString()));
            code.Clear();
        }

        private static void AddPageBreakBlock(List<IMarkdownBlock> blocks, WordMarkdownExportOptions options) {
            var pageBreakBlock = CreatePageBreakBlock(options);
            if (pageBreakBlock != null) {
                blocks.Add(pageBreakBlock);
            }
        }

        private IReadOnlyList<IMarkdownBlock> BuildParagraphBlocksWithPageBreaks(
            WordParagraph paragraph,
            WordMarkdownExportOptions options,
            bool hasCheckbox,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace) {
            var blocks = new List<IMarkdownBlock>();
            var segment = CreateInlineSequence();
            string? preferredCodeFont = ResolveConfiguredCodeFont(options.CodeFontFamily);
            string? implicitCodeFont = ResolveImplicitCodeFont();
            bool checkboxPending = hasCheckbox;
            string? pendingLabel = GetWrittenLabel(paragraph);
            List<OfficeXmlNode> paragraphChildren = WordConverterNodes.ChildNodesIncludingMarkup(paragraph.Node());
            IReadOnlyList<WordEquationOccurrence> equations = paragraph._document.EquationOccurrences(paragraph.Node());
            var expandedEquationContainers = new HashSet<OfficeXmlNode>();

            if (paragraph.PageBreakBefore) {
                var pageBreakBlock = CreatePageBreakBlock(options);
                if (pageBreakBlock != null) {
                    blocks.Add(pageBreakBlock);
                }
            }

            foreach (var run in paragraph.GetRuns(WordContentControlExpansion.TextControls)) {
                if (run.IsCheckBox) {
                    continue;
                }

                OfficeXmlNode runContentContainer = RunContentContainer(run);
                OfficeXmlNode runContainer = WordConverterNodes.GetDirectParagraphChild(run.Node(), runContentContainer);
                int runIndex = runContainer.IsNone ? -1 : paragraphChildren.IndexOf(runContainer);
                if (runIndex >= 0) {
                    AppendUnexpandedEquationContainersBefore(
                        segment, paragraph, paragraphChildren, equations, expandedEquationContainers,
                        runIndex, run, options, preferredCodeFont, implicitCodeFont);
                }
                List<WordEquationOccurrence> coveringEquations = equations
                    .Where(equation => equation.ContainsChildIndex(runIndex))
                    .ToList();
                if (coveringEquations.Count > 0) {
                    if (runContainer.Exists &&
                        coveringEquations.Any(equation => equation.StartChildIndex == runIndex) &&
                        expandedEquationContainers.Add(runContainer)) {
                        AppendEquationContainerText(
                            segment,
                            paragraph,
                            runContainer,
                            coveringEquations,
                            run,
                            options,
                            preferredCodeFont,
                            implicitCodeFont);
                    }
                    continue;
                }

                if (RunContainsPageBreak(run)) {
                    if (TryAppendRunWithEmbeddedPageBreaks(
                        blocks,
                        paragraph,
                        ref segment,
                        run,
                        options,
                        preferredCodeFont,
                        implicitCodeFont,
                        ref checkboxPending,
                        ref pendingLabel,
                        allowQuoteHeuristic,
                        trimBoundaryWhitespace)) {
                        continue;
                    }

                    AppendParagraphBlocksFromSegment(
                        blocks,
                        paragraph,
                        segment,
                        checkboxPending,
                        ref pendingLabel,
                        allowQuoteHeuristic,
                        trimBoundaryWhitespace);
                    checkboxPending = false;
                    segment = CreateInlineSequence();

                    var pageBreakBlock = CreatePageBreakBlock(options);
                    if (pageBreakBlock != null) {
                        blocks.Add(pageBreakBlock);
                    }
                }

                AppendRunInlines(segment, run, options, preferredCodeFont, implicitCodeFont);
            }

            AppendUnexpandedEquationContainersBefore(
                segment, paragraph, paragraphChildren, equations, expandedEquationContainers,
                int.MaxValue, paragraph, options, preferredCodeFont, implicitCodeFont);

            AppendParagraphBlocksFromSegment(
                blocks,
                paragraph,
                segment,
                checkboxPending,
                ref pendingLabel,
                allowQuoteHeuristic,
                trimBoundaryWhitespace,
                labelAlone: true);

            if (blocks.Count == 0 && hasCheckbox) {
                blocks.Add(new ParagraphBlock(new InlineSequence { AutoSpacing = false }));
            }

            return blocks;
        }

        private bool TryAppendRunWithEmbeddedPageBreaks(
            List<IMarkdownBlock> blocks,
            WordParagraph paragraph,
            ref InlineSequence segment,
            WordParagraph run,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont,
            ref bool checkboxPending,
            ref string? pendingLabel,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace) {
            if (run.Text is not { } runText || runText.IndexOf('\u2028') < 0) {
                return false;
            }

            foreach ((string? text, WordImage? image, WordNoteMark? note) in OrderedContent(run)) {
                if (text == null) {
                    AppendImageOrNote(segment, image, note, options);
                    continue;
                }

                string[] pages = text.Split('\u2028');
                for (int page = 0; page < pages.Length; page++) {
                    if (page > 0) {
                        AppendParagraphBlocksFromSegment(
                            blocks,
                            paragraph,
                            segment,
                            checkboxPending,
                            ref pendingLabel,
                            allowQuoteHeuristic,
                            trimBoundaryWhitespace);
                        checkboxPending = false;
                        segment = CreateInlineSequence();

                        var pageBreakBlock = CreatePageBreakBlock(options);
                        if (pageBreakBlock != null) {
                            blocks.Add(pageBreakBlock);
                        }
                    }

                    if (pages[page].Length > 0) {
                        AppendTextRun(segment, run, pages[page], options, preferredCodeFont, implicitCodeFont);
                    }
                }
            }

            return true;
        }

        private static InlineSequence CreateInlineSequence() {
            return new InlineSequence { AutoSpacing = false };
        }

        private static bool ParagraphContainsPageBreak(WordParagraph paragraph) {
            if (paragraph.PageBreakBefore) {
                return true;
            }

            foreach (var run in paragraph.GetRuns(WordContentControlExpansion.TextControls)) {
                if (RunContainsPageBreak(run)) {
                    return true;
                }
            }

            return false;
        }

        private static bool RunContainsPageBreak(WordParagraph run) {
            if (run.PageBreak != null) {
                return true;
            }

            OfficeXmlNode visibleRun = run.VisibleRunNode;
            if (visibleRun.IsNone) visibleRun = run.RunNode();
            return visibleRun.ModelDescendants("br").Any(br => br.WAttr("type") == "page");
        }

        private void AppendParagraphBlocksFromSegment(
            List<IMarkdownBlock> blocks,
            WordParagraph paragraph,
            InlineSequence segment,
            bool hasCheckbox,
            ref string? pendingLabel,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace,
            bool labelAlone = false) {
            foreach (var block in BuildParagraphBlocksFromInlines(
                paragraph,
                segment,
                hasCheckbox,
                ref pendingLabel,
                allowQuoteHeuristic,
                trimBoundaryWhitespace,
                labelAlone)) {
                blocks.Add(block);
            }
        }

        // The first block takes the label of a paragraph that is split into several. Without content the label waits for the
        // next block, unless it has to stand alone because none follows.
        private IReadOnlyList<IMarkdownBlock> BuildParagraphBlocksFromInlines(
            WordParagraph paragraph,
            InlineSequence inlines,
            bool hasCheckbox,
            ref string? pendingLabel,
            bool allowQuoteHeuristic,
            bool trimBoundaryWhitespace,
            bool labelAlone) {
            var blocks = new List<IMarkdownBlock>();
            if (inlines.Nodes.Count == 0 && !hasCheckbox && !(labelAlone && pendingLabel != null)) {
                return blocks;
            }

            if (trimBoundaryWhitespace) {
                TrimBoundaryWhitespace(inlines);
            }

            int headingLevel = paragraph.Style.HasValue
                ? WordHeadingStyleMapper.GetLevelForHeadingStyle(paragraph.Style.Value)
                : 0;

            if (pendingLabel != null) {
                string label = pendingLabel;
                string[] plain = inlines.Nodes.TakeWhile(node => node is MarkdownTextRun).Select(node => ((MarkdownTextRun)node).Text).ToArray();
                string text = label + string.Concat(plain);
                // Alone or with the text behind it, a label can look like a Markdown marker. "Note: text" stays as it is.
                bool marker = headingLevel == 0 && !HoldsHtmlSyntax(label) && MarkdownEscaper.EscapeRenderedListItemLineStarts(text) != text;
                inlines.ReplaceItems(marker
                    ? new IMarkdownInline[] { new LineStartEscapedTextRun(text) }.Concat(inlines.Nodes.Skip(plain.Length)).ToArray()
                    : new[] { CreateLabelInline(label) }.Concat(inlines.Nodes).ToArray());
                pendingLabel = null;
            }

            IMarkdownBlock block = headingLevel > 0
                ? new HeadingBlock(headingLevel, inlines)
                : new ParagraphBlock(inlines);

            if (allowQuoteHeuristic) {
                int depth = GetBlockquoteDepth(paragraph);
                if (depth > 0) {
                    block = WrapQuotedBlock(block, depth);
                }
            }

            blocks.Add(block);
            return blocks;
        }

        private InlineSequence BuildParagraphInlines(WordParagraph paragraph, WordMarkdownExportOptions options, bool trimBoundaryWhitespace = false) {
            var sequence = CreateInlineSequence();
            string? preferredCodeFont = ResolveConfiguredCodeFont(options.CodeFontFamily);
            string? implicitCodeFont = ResolveImplicitCodeFont();
            List<OfficeXmlNode> paragraphChildren = WordConverterNodes.ChildNodesIncludingMarkup(paragraph.Node());
            IReadOnlyList<WordEquationOccurrence> equations = paragraph._document.EquationOccurrences(paragraph.Node());
            var expandedEquationContainers = new HashSet<OfficeXmlNode>();

            foreach (var run in paragraph.GetRuns(WordContentControlExpansion.TextControls)) {
                OfficeXmlNode runContentContainer = RunContentContainer(run);
                OfficeXmlNode runContainer = WordConverterNodes.GetDirectParagraphChild(run.Node(), runContentContainer);
                int runIndex = runContainer.IsNone ? -1 : paragraphChildren.IndexOf(runContainer);
                if (runIndex >= 0) {
                    AppendUnexpandedEquationContainersBefore(
                        sequence, paragraph, paragraphChildren, equations, expandedEquationContainers,
                        runIndex, run, options, preferredCodeFont, implicitCodeFont);
                }
                List<WordEquationOccurrence> coveringEquations = equations
                    .Where(equation => equation.ContainsChildIndex(runIndex))
                    .ToList();
                if (coveringEquations.Count > 0) {
                    if (runContainer.Exists &&
                        coveringEquations.Any(equation => equation.StartChildIndex == runIndex) &&
                        expandedEquationContainers.Add(runContainer)) {
                        AppendEquationContainerText(
                            sequence,
                            paragraph,
                            runContainer,
                            coveringEquations,
                            run,
                            options,
                            preferredCodeFont,
                            implicitCodeFont);
                    }
                    continue;
                }

                AppendRunInlines(sequence, run, options, preferredCodeFont, implicitCodeFont);
            }

            AppendUnexpandedEquationContainersBefore(
                sequence, paragraph, paragraphChildren, equations, expandedEquationContainers,
                int.MaxValue, paragraph, options, preferredCodeFont, implicitCodeFont);

            if (trimBoundaryWhitespace) {
                TrimBoundaryWhitespace(sequence);
            }

            return sequence;
        }

        private void AppendUnexpandedEquationContainersBefore(
            InlineSequence sequence,
            WordParagraph paragraph,
            IReadOnlyList<OfficeXmlNode> paragraphChildren,
            IReadOnlyList<WordEquationOccurrence> equations,
            ISet<OfficeXmlNode> expandedEquationContainers,
            int childIndex,
            WordParagraph fallbackRun,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            foreach (WordEquationOccurrence occurrence in equations.Where(equation => equation.StartChildIndex < childIndex)) {
                int equationChildIndex = occurrence.StartChildIndex;
                if (equationChildIndex < 0 || equationChildIndex >= paragraphChildren.Count) continue;
                OfficeXmlNode container = paragraphChildren[equationChildIndex];
                if (!WordConverterNodes.IsVisibleEquationContentContainer(container) ||
                    !expandedEquationContainers.Add(container)) {
                    continue;
                }

                IReadOnlyList<WordEquationOccurrence> coveringEquations = equations
                    .Where(equation => equation.ContainsChildIndex(equationChildIndex))
                    .ToList();
                AppendEquationContainerText(
                    sequence,
                    paragraph,
                    container,
                    coveringEquations,
                    fallbackRun,
                    options,
                    preferredCodeFont,
                    implicitCodeFont);
            }
        }

        private void AppendEquationContainerText(
            InlineSequence sequence,
            WordParagraph paragraph,
            OfficeXmlNode container,
            IReadOnlyList<WordEquationOccurrence> coveringEquations,
            WordParagraph fallbackRun,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            foreach (WordEquationContentSegment segment in WordConverterNodes.VisibleEquationContentSegments(container, coveringEquations)) {
                if (segment.Equation != null) continue;
                WordParagraph sourceRun = segment.CreateSourceParagraph(paragraph._document, paragraph.Node(), fallbackRun);
                if (segment.IsRunArtifact) {
                    AppendEquationArtifact(
                        sequence,
                        sourceRun,
                        segment,
                        options,
                        preferredCodeFont,
                        implicitCodeFont);
                    continue;
                }
                if (string.IsNullOrEmpty(segment.Text)) continue;
                AppendRunInlines(
                    sequence,
                    sourceRun,
                    options,
                    preferredCodeFont,
                    implicitCodeFont,
                    segment.Text);
            }
        }

        private void AppendRunInlines(
            InlineSequence sequence,
            WordParagraph run,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont,
            string? textOverride = null) {
            if (run.IsCheckBox) {
                return;
            }

            if (run.Break != null && run.PageBreak == null && !HasTextLineBreaks(run)) {
                sequence.HardBreak();
            }

            // The caller that names the text also writes the run's pictures and notes itself.
            if (textOverride != null) {
                AppendRunText(textOverride);
                return;
            }

            foreach ((string? text, WordImage? image, WordNoteMark? note) in OrderedContent(run)) {
                if (text != null) AppendRunText(text);
                else AppendImageOrNote(sequence, image, note, options);
            }

            void AppendRunText(string text) {
                if (run.PageBreak != null) text = text.Replace("\u2028", string.Empty);
                if (text.Length > 0) AppendTextRun(sequence, run, text, options, preferredCodeFont, implicitCodeFont);
            }
        }

        private void AppendImageOrNote(InlineSequence sequence, WordImage? image, WordNoteMark? note, WordMarkdownExportOptions options) {
            if (image != null) sequence.AddRaw(CreateImageInline(image, options));
            else if (note is { } reference) sequence.FootnoteRef(NoteLabel(reference.Id, reference.IsEndnote));
        }

        /// <summary>The Markdown label of a note. Endnote labels carry a prefix, so they never clash with footnote numbers.</summary>
        internal static string NoteLabel(long id, bool endnote) =>
            (endnote ? "endnote-" : string.Empty) + id.ToString(System.Globalization.CultureInfo.InvariantCulture);

        private void AppendEquationArtifact(
            InlineSequence sequence,
            WordParagraph sourceRun,
            WordEquationContentSegment segment,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            OfficeXmlNode artifact = segment.ArtifactNode();
            if (IsBreakArtifact(artifact)) {
                if (sourceRun.PageBreak == null) sequence.HardBreak();
                return;
            }

            if (artifact.IsW("footnoteReference") &&
                sourceRun.Footnote?.ReferenceId is long footnoteId) {
                sequence.FootnoteRef(NoteLabel(footnoteId, endnote: false));
                return;
            }

            if (artifact.IsW("endnoteReference") &&
                sourceRun.Endnote?.ReferenceId is long endnoteId) {
                sequence.FootnoteRef(NoteLabel(endnoteId, endnote: true));
                return;
            }

            // A content control or VML text box Markdown has no element for keeps its text.
            if ((WordConverterNodes.IsInlineContentControl(artifact) || artifact.NamespaceId == WordXml.V) &&
                !string.IsNullOrEmpty(segment.ArtifactVisibleText) && !_separateTextBoxRuns.Contains(sourceRun.RunNode())) {
                AppendRunInlines(
                    sequence,
                    sourceRun,
                    options,
                    preferredCodeFont,
                    implicitCodeFont,
                    segment.ArtifactVisibleText);
                return;
            }

            if ((artifact.IsW("drawing") || artifact.Is(WordXml.V, "imagedata")) &&
                sourceRun.Image != null) {
                sequence.AddRaw(CreateImageInline(sourceRun.Image, options));
            }
        }

        private static bool IsBreakArtifact(OfficeXmlNode artifact) => artifact.IsW("br") || artifact.IsW("cr");

        /// <summary>The paragraph child that holds the run's content: its hyperlink, inline content control or run.</summary>
        private static OfficeXmlNode RunContentContainer(WordParagraph run) {
            OfficeXmlNode container = run.HyperlinkNode();
            if (container.IsNone) container = run.SdtRunNode();
            if (container.IsNone) container = run.RunNode();
            return container;
        }

        private static IMarkdownBlock? CreatePageBreakBlock(WordMarkdownExportOptions options) {
            switch (options.PageBreakMode) {
                case WordMarkdownPageBreakMode.SemanticBlock:
                    return new SemanticFencedBlock(
                        WordMarkdownSemanticBlocks.PageBreakSemanticKind,
                        WordMarkdownSemanticBlocks.PageBreakFenceLanguage,
                        string.Empty);
                case WordMarkdownPageBreakMode.Html:
                    return new HtmlRawBlock("<div style=\"page-break-after: always;\"></div>");
                case WordMarkdownPageBreakMode.HorizontalRule:
                    return new HorizontalRuleBlock();
                case WordMarkdownPageBreakMode.Omit:
                    ReportOmission(options, "A Word page break was omitted from Markdown.", "PageBreak");
                    return null;
                default:
                    options.Warn($"Unsupported page break mode '{options.PageBreakMode}'. Emitting a semantic page-break block.");
                    return new SemanticFencedBlock(
                        WordMarkdownSemanticBlocks.PageBreakSemanticKind,
                        WordMarkdownSemanticBlocks.PageBreakFenceLanguage,
                        string.Empty);
            }
        }

        private static TocMarkerBlock BuildTableOfContentsMarkerBlock(WordTableOfContents tableOfContent) {
            var block = new TocMarkerBlock {
                IncludeTitle = false,
                MinLevel = NormalizeTableOfContentsLevel(tableOfContent.MinLevel, MarkdownTocOptions.DefaultMinLevel),
                MaxLevel = NormalizeTableOfContentsLevel(tableOfContent.MaxLevel, MarkdownTocOptions.DefaultMaxLevel)
            };

            if (block.MaxLevel < block.MinLevel) {
                block.MaxLevel = block.MinLevel;
            }

            string title = tableOfContent.Text?.Trim() ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(title)) {
                block.IncludeTitle = true;
                block.Title = title;
            }

            return block;
        }

        private static int NormalizeTableOfContentsLevel(int level, int fallback) {
            int normalized = level <= 0 ? fallback : level;
            if (normalized < 1) {
                return 1;
            }

            return normalized > 9 ? 9 : normalized;
        }

        // Name-matched walks also reach elements held untyped inside unknown markup; the model's typed walks never did.
        // A w:fldSimple held in w:rt or w:rubyBase, directly or through ruby-level containers and compatibility
        // branches, is a ruby field, which isn't a simple field; anything else between them (a run, math) makes it an
        // ordinary one again.
        private static bool IsRubyContent(OfficeXmlNode element) {
            foreach (OfficeXmlNode ancestor in element.Ancestors()) {
                if (ancestor.IsW("rt") || ancestor.IsW("rubyBase")) return true;
                if (IsCompatibilityMarkup(ancestor)) continue;
                if (!(ancestor.IsW("fldSimple") || ancestor.IsW("hyperlink") || ancestor.IsW("sdt") || ancestor.IsW("sdtContent")
                      || ancestor.IsW("customXml") || ancestor.IsW("smartTag"))) return false;
            }
            return false;
        }

        // A c:chart inside embedded c:chartSpace data, directly or in a compatibility branch, is the chart itself;
        // anywhere else it references a chart part.
        private static bool IsChartReference(OfficeXmlNode chart) =>
            chart.IsModelElement()
            && !(chart.Ancestors().SkipWhile(IsCompatibilityMarkup).FirstOrDefault() is { IsNone: false } container
                 && container.Is(WordXml.C, "chartSpace"));

        private static bool IsCompatibilityMarkup(OfficeXmlNode element) =>
            element.Is(WordXml.Mc, "AlternateContent") || element.Is(WordXml.Mc, "Choice") || element.Is(WordXml.Mc, "Fallback");

        private static bool HasModelDescendant(OfficeXmlNode element, int namespaceId, string localName) =>
            element.DescendantElements(namespaceId, localName).Any(WordConverterNodes.IsModelElement);

        private static bool HasModelDescendant(OfficeXmlNode element, string namespaceUri, string localName) =>
            element.DescendantElements(namespaceUri, localName).Any(WordConverterNodes.IsModelElement);

        private static bool TryGetUnsupportedParagraphContentKind(WordParagraph paragraph, out string kind) {
            OfficeXmlNode element = paragraph.Node();
            if (paragraph.IsChart || element.DescendantElements(WordXml.C, "chart").Any(IsChartReference)) {
                kind = "chart";
                return true;
            }

            if (paragraph.IsSmartArt || element.DescendantElements(WordXml.A, "graphicData").Any(data => data.IsModelElement() && string.Equals(data.Attr("uri"), "http://schemas.openxmlformats.org/drawingml/2006/diagram", StringComparison.Ordinal))) {
                kind = "SmartArt";
                return true;
            }

            if (paragraph.IsShape ||
                HasModelDescendant(element, WordXml.Wps, "wsp") ||
                HasModelDescendant(element, WordXml.V, "shape") ||
                HasModelDescendant(element, WordXml.V, "rect") ||
                HasModelDescendant(element, WordXml.V, "roundrect") ||
                HasModelDescendant(element, WordXml.V, "oval") ||
                HasModelDescendant(element, WordXml.V, "line") ||
                HasModelDescendant(element, WordXml.V, "polyline")) {
                kind = "shape";
                return true;
            }

            if (paragraph.IsEmbeddedObject || HasModelDescendant(element, WordXml.O, "OLEObject")) {
                kind = "embedded object";
                return true;
            }

            if (paragraph.IsEquation || HasModelDescendant(element, WordXml.M, "oMath") || HasModelDescendant(element, WordXml.M, "oMathPara")) {
                kind = "equation";
                return true;
            }

            kind = string.Empty;
            return false;
        }

        private static void AddUnsupportedContentBlock(
            Action<IMarkdownBlock> addRootBlock,
            WordMarkdownExportOptions options,
            string contentKind) {
            var block = CreateUnsupportedContentBlock(options, contentKind);
            if (block != null) {
                addRootBlock(block);
            }
        }

        private IReadOnlyList<IMarkdownBlock> CreateUnsupportedParagraphContentBlocks(WordParagraph paragraph, WordMarkdownExportOptions options) {
            var blocks = new List<IMarkdownBlock>();
            IReadOnlyList<WordGraphicText> graphics = Array.Empty<WordGraphicText>();
            if (WordGraphicText.IsIn(paragraph)) graphics = WordGraphicText.Read(paragraph);
            string unsupportedParagraphKind = string.Empty;
            if (graphics.Count == 0 && !TryGetUnsupportedParagraphContentKind(paragraph, out unsupportedParagraphKind)) {
                return blocks;
            }

            if (string.Equals(unsupportedParagraphKind, "equation", StringComparison.OrdinalIgnoreCase) &&
                paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0) {
                return blocks;
            }

            bool damagedChart = graphics.Any(graphic => graphic.Kind == "chart" && graphic.Chart == null);
            if (!damagedChart && TryCreateVisualFallbackBlock(paragraph, options, out var visualBlock)) {
                blocks.Add(visualBlock);
                // The image shows the first chart; the other graphics of the paragraph keep their words.
                WordGraphicText? drawn = graphics.FirstOrDefault(graphic => graphic.Kind == "chart");
                foreach (WordGraphicText graphic in graphics.Where(graphic => graphic != drawn)) AddGraphicWords(blocks, graphic, options);
                return blocks;
            }

            foreach (WordGraphicText graphic in graphics) AddGraphicWords(blocks, graphic, options);
            if (graphics.Count > 0) return blocks;

            IMarkdownBlock? unsupportedBlock = CreateUnsupportedContentBlock(options, unsupportedParagraphKind);
            if (unsupportedBlock != null) {
                blocks.Add(unsupportedBlock);
            }

            return blocks;
        }

        private static IMarkdownBlock? CreateUnsupportedContentBlock(WordMarkdownExportOptions options, string contentKind) {
            string normalizedKind = string.IsNullOrWhiteSpace(contentKind) ? "content" : contentKind.Trim();
            string message = $"Unsupported Word {normalizedKind} has no native Markdown representation.";
            ReportOmission(options, message, normalizedKind);

            return options.UnsupportedContent == OfficeUnsupportedContentMode.Keep
                ? new ParagraphBlock(CreateInlineSequence().Text($"Unsupported Word content: {normalizedKind}"))
                : null;
        }

        private bool TryCreateVisualFallbackBlock(
            WordParagraph paragraph,
            WordMarkdownExportOptions options,
            out IMarkdownBlock block) {
            block = null!;

            switch (options.VisualFallbackMode) {
                case WordMarkdownVisualFallbackMode.None:
                    return false;
                case WordMarkdownVisualFallbackMode.SvgDataUri:
                    if (paragraph.Chart != null && TryCreateChartSvgFallbackBlock(paragraph.Chart, options, out block)) {
                        return true;
                    }

                    return false;
                case WordMarkdownVisualFallbackMode.SvgFile:
                    if (paragraph.Chart != null && TryCreateChartSvgFallbackBlock(paragraph.Chart, options, out block)) {
                        return true;
                    }

                    return false;
                default:
                    options.Warn($"Unsupported visual fallback mode '{options.VisualFallbackMode}'. Falling back to unsupported-content handling.");
                    return false;
            }
        }

        private string WriteVisualFallbackSvgResource(byte[] svgBytes, string displayName, WordMarkdownExportOptions options) {
            string directory = string.IsNullOrWhiteSpace(options.VisualFallbackDirectory)
                ? Directory.GetCurrentDirectory()
                : options.VisualFallbackDirectory!;

            int index = ++_visualFallbackResourceIndex;
            string slug = CreateResourceSlug(displayName);
            if (string.IsNullOrEmpty(slug)) {
                slug = "visual-fallback";
            }

            string fileName = options.VisualFallbackFileNamePrefix + index.ToString("00", System.Globalization.CultureInfo.InvariantCulture) + "-" + slug + ".svg";
            string targetPath = Path.Combine(directory, fileName);
            OfficeConversionAssets.WriteFile(targetPath, output => output.Write(svgBytes, 0, svgBytes.Length));

            string prefix = NormalizeMarkdownPath(options.VisualFallbackPathPrefix);
            return string.IsNullOrEmpty(prefix) ? OfficeMarkdownLinkPath.Encode(fileName) : prefix + "/" + OfficeMarkdownLinkPath.Encode(fileName);
        }

        private static string CreateResourceSlug(string value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return string.Empty;
            }

            var builder = new System.Text.StringBuilder(value.Length);
            bool previousWasSeparator = false;
            foreach (char c in value.Trim().ToLowerInvariant()) {
                if (c >= 'a' && c <= 'z' || c >= '0' && c <= '9') {
                    builder.Append(c);
                    previousWasSeparator = false;
                } else if (!previousWasSeparator) {
                    builder.Append('-');
                    previousWasSeparator = true;
                }
            }

            return builder.ToString().Trim('-');
        }

        private static string NormalizeMarkdownPath(string? path) {
            if (string.IsNullOrWhiteSpace(path)) {
                return string.Empty;
            }

            return path!.Trim().TrimEnd('/', '\\').Replace('\\', '/');
        }

        private static string FormatQualityIssues(OfficeDrawingQualityReport qualityReport) {
            return string.Join("; ", qualityReport.Issues.Select(issue => issue.ToString()));
        }

        private static string GetChartDisplayName(OfficeChartSnapshot snapshot) {
            if (!string.IsNullOrWhiteSpace(snapshot.Title)) {
                return snapshot.Title!;
            }

            return string.IsNullOrWhiteSpace(snapshot.Name) ? "Chart" : snapshot.Name;
        }

        private static void ResolveParagraphCheckboxState(WordParagraph paragraph, out bool hasCheckbox, out bool checkboxChecked) {
            hasCheckbox = paragraph.IsCheckBox;
            checkboxChecked = paragraph.CheckBox?.IsChecked == true;

            if (hasCheckbox) {
                return;
            }

            try {
                foreach (var run in paragraph.GetRuns(WordContentControlExpansion.TextControls)) {
                    if (!run.IsCheckBox) {
                        continue;
                    }

                    hasCheckbox = true;
                    checkboxChecked = run.CheckBox?.IsChecked == true;
                    return;
                }
            } catch (InvalidOperationException ex) {
                Debug.WriteLine($"GetRuns() failed while resolving checkbox state for Markdown AST conversion: {ex.Message}");
            }
        }

        private static void TrimBoundaryWhitespace(InlineSequence sequence) {
            if (sequence.Nodes.Count == 0) {
                return;
            }

            var nodes = sequence.Nodes.ToList();

            while (nodes.Count > 0 && nodes[0] is HardBreakInline) {
                nodes.RemoveAt(0);
            }

            while (nodes.Count > 0 && nodes[nodes.Count - 1] is HardBreakInline) {
                nodes.RemoveAt(nodes.Count - 1);
            }

            if (nodes.Count > 0 && nodes[0] is MarkdownTextRun leadingText) {
                string trimmed = leadingText.Text.TrimStart();
                if (trimmed.Length == 0) {
                    nodes.RemoveAt(0);
                } else if (!string.Equals(trimmed, leadingText.Text, StringComparison.Ordinal)) {
                    nodes[0] = MarkdownTextRun.CreateLiteral(trimmed);
                }
            }

            if (nodes.Count > 0 && nodes[nodes.Count - 1] is MarkdownTextRun trailingText) {
                string trimmed = trailingText.Text.TrimEnd();
                if (trimmed.Length == 0) {
                    nodes.RemoveAt(nodes.Count - 1);
                } else if (!string.Equals(trimmed, trailingText.Text, StringComparison.Ordinal)) {
                    nodes[nodes.Count - 1] = MarkdownTextRun.CreateLiteral(trimmed);
                }
            }

            sequence.ReplaceItems(nodes);
        }

        /// <summary>Whether the run's text has its line breaks in place. A newline that is only a character of the text is not a break.</summary>
        private static bool HasTextLineBreaks(WordParagraph run) {
            if (run.Text.IndexOf('\n') < 0) return false;
            if (run.Break != null) return true;
            OfficeXmlNode node = run.VisibleRunNode;
            if (node.IsNone) node = run.RunNode();
            return node.ModelDescendants("cr").Any();
        }

        private void AppendTextRun(
            InlineSequence target,
            WordParagraph run,
            string text,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            if (!HasTextLineBreaks(run)) {
                AppendFormattedTextRun(target, run, text, options, preferredCodeFont, implicitCodeFont);
                return;
            }

            string[] lines = text.Split('\n');
            for (int line = 0; line < lines.Length; line++) {
                if (line > 0) target.HardBreak();
                AppendFormattedTextRun(target, run, lines[line], options, preferredCodeFont, implicitCodeFont);
            }
        }

        private void AppendFormattedTextRun(
            InlineSequence target,
            WordParagraph run,
            string text,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            if (string.IsNullOrEmpty(text)) {
                return;
            }

            bool hasSemanticFormatting = RunHasSemanticFormatting(run, options, preferredCodeFont, implicitCodeFont);
            if (!hasSemanticFormatting) {
                target.AddRaw(MarkdownTextRun.CreateLiteral(text));
                return;
            }

            SplitBoundaryWhitespace(text, out var leadingWhitespace, out var coreText, out var trailingWhitespace);
            if (!string.IsNullOrEmpty(leadingWhitespace)) {
                target.AddRaw(MarkdownTextRun.CreateLiteral(leadingWhitespace));
            }

            if (!string.IsNullOrEmpty(coreText)) {
                var formatted = BuildFormattedRunInline(run, coreText, options, preferredCodeFont, implicitCodeFont);
                string? url = run.IsHyperlink ? GetHyperlinkTarget(run.Hyperlink) : null;
                if (url != null) {
                    var label = new InlineSequence { AutoSpacing = false }.AddRaw(formatted);
                    formatted = new LinkInline(label, url, title: null);
                }

                target.AddRaw(formatted);
            }

            if (!string.IsNullOrEmpty(trailingWhitespace)) {
                target.AddRaw(MarkdownTextRun.CreateLiteral(trailingWhitespace));
            }
        }

        private static bool RunHasSemanticFormatting(
            WordParagraph run,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            return run.Bold
                || run.Italic
                || run.Strikethrough
                || run.VerticalTextAlignment == WordVerticalTextPosition.Superscript
                || run.VerticalTextAlignment == WordVerticalTextPosition.Subscript
                || (options.IncludeUnderline && run.Underline)
                || (options.IncludeHighlight && run.Highlight.HasValue && run.Highlight.Value != WordHighlightColor.None)
                || IsCodeRun(run, preferredCodeFont, implicitCodeFont)
                || (run.IsHyperlink && GetHyperlinkTarget(run.Hyperlink) != null);
        }

        private static IMarkdownInline BuildFormattedRunInline(
            WordParagraph run,
            string text,
            WordMarkdownExportOptions options,
            string? preferredCodeFont,
            string? implicitCodeFont) {
            IMarkdownInline node = IsCodeRun(run, preferredCodeFont, implicitCodeFont)
                ? new CodeSpanInline(text)
                : MarkdownTextRun.CreateLiteral(text);

            if (run.VerticalTextAlignment == WordVerticalTextPosition.Superscript) {
                node = WrapInline("sup", node);
            } else if (run.VerticalTextAlignment == WordVerticalTextPosition.Subscript) {
                node = WrapInline("sub", node);
            }

            if (options.IncludeUnderline && run.Underline) {
                node = WrapInline("u", node);
            }

            if (run.Strikethrough) {
                node = new StrikethroughSequenceInline(WrapInlineSequence(node));
            }

            if (options.IncludeHighlight && run.Highlight.HasValue && run.Highlight.Value != WordHighlightColor.None) {
                node = new HighlightSequenceInline(WrapInlineSequence(node));
            }

            if (run.Bold && run.Italic) {
                node = new BoldItalicSequenceInline(WrapInlineSequence(node));
            } else if (run.Bold) {
                node = new BoldSequenceInline(WrapInlineSequence(node));
            } else if (run.Italic) {
                node = new ItalicSequenceInline(WrapInlineSequence(node));
            }

            return node;
        }

        private static IMarkdownInline WrapInline(string tagName, IMarkdownInline node) =>
            new HtmlTagSequenceInline(tagName, WrapInlineSequence(node));

        private static InlineSequence WrapInlineSequence(IMarkdownInline node) {
            var sequence = new InlineSequence { AutoSpacing = false };
            sequence.AddRaw(node);
            return sequence;
        }

        private static void SplitBoundaryWhitespace(string text, out string leadingWhitespace, out string coreText, out string trailingWhitespace) {
            int start = 0;
            int end = text.Length - 1;

            while (start <= end && char.IsWhiteSpace(text[start])) {
                start++;
            }

            while (end >= start && char.IsWhiteSpace(text[end])) {
                end--;
            }

            if (start > end) {
                leadingWhitespace = text;
                coreText = string.Empty;
                trailingWhitespace = string.Empty;
                return;
            }

            leadingWhitespace = start == 0 ? string.Empty : text.Substring(0, start);
            coreText = text.Substring(start, end - start + 1);
            trailingWhitespace = end == text.Length - 1 ? string.Empty : text.Substring(end + 1);
        }

        private static string BuildHyperlinkUrl(Uri uri) {
            if (uri.IsAbsoluteUri) {
                string url = uri.GetComponents(UriComponents.AbsoluteUri, UriFormat.UriEscaped);
                var original = uri.OriginalString;
                if (!string.IsNullOrEmpty(original)
                    && !original.EndsWith("/", StringComparison.Ordinal)
                    && uri.AbsolutePath == "/"
                    && url.EndsWith("/", StringComparison.Ordinal)) {
                    url = url.TrimEnd('/');
                }

                return url;
            }

            return uri.ToString();
        }

        private static bool IsCodeRun(WordParagraph run, string? preferredCodeFont, string? implicitCodeFont) {
            string? runFont = run.FontFamily;
            if (string.IsNullOrEmpty(runFont)) {
                return false;
            }

            if (!string.IsNullOrEmpty(preferredCodeFont) && string.Equals(runFont, preferredCodeFont, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            if (!string.IsNullOrEmpty(implicitCodeFont) && string.Equals(runFont, implicitCodeFont, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            string resolvedRunFont = runFont ?? string.Empty;
            if (resolvedRunFont.Length == 0) {
                return false;
            }

            return KnownMonospaceFonts.Contains(resolvedRunFont)
                || resolvedRunFont.IndexOf("Mono", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private ImageInline CreateImageInline(WordImage image, WordMarkdownExportOptions options) {
            if (image == null) {
                return new ImageInline(string.Empty, string.Empty);
            }

            string alt = image.AltText ?? string.Empty;
            string title = image.AltTextTitle ?? string.Empty;
            string source = BuildImageSource(image, options);
            return new ImageInline(alt, source, string.IsNullOrEmpty(title) ? null : title);
        }

        private string BuildImageSource(WordImage image, WordMarkdownExportOptions options) {
            if (TryGetExternalImageSource(image, options, out var externalSource)) {
                return externalSource;
            }

            if (options.ImageExportMode == OfficeImageExportMode.Files) {
                string directory = options.ImageDirectory ?? Directory.GetCurrentDirectory();
                using Stream content = image.OpenRead();
                OfficeImageInfo info = IdentifyImage(image, content);
                string fileName = BuildSafeImageFileName(image.FileName, OfficeImageInfo.GetDefaultExtension(info.Format), options.ImageFileNamePrefix);

                string targetPath = Path.Combine(directory, fileName);
                WriteImageFile(image, targetPath);
                ReportChangedImage(image, info, options);

                return BuildImageLink(fileName, options);
            }

            byte[] bytes = ReadEmbeddedImageBytes(image, options);
            OfficeImageInfo embedded = IdentifyImage(image, new MemoryStream(bytes, writable: false));
            ReportChangedImage(image, embedded, options);
            string base64 = System.Convert.ToBase64String(bytes);
            return $"data:{OfficeImageInfo.GetContentType(embedded.Format)};base64,{base64}";
        }

        /// <summary>The type and own size of an embedded picture. When its content isn't recognized, the document states the type.</summary>
        private static OfficeImageInfo IdentifyImage(WordImage image, Stream content) =>
            OfficeImageReader.TryIdentifyByContent(content, null, out OfficeImageInfo info) && info.Format != OfficeImageFormat.Unknown
                ? info : new OfficeImageInfo(OfficeImageInfo.FromContentType(image.ContentType), 0, 0);

        /// <summary>Reports a picture that Markdown shows uncropped or in another size, since a picture in text has no size there.</summary>
        private static void ReportChangedImage(WordImage image, OfficeImageInfo info, WordMarkdownExportOptions options) {
            if (ReportCrop(image, options)) return;

            if (OfficePictureSize.Differs(info, image.Width, image.Height)) {
                options.Warn($"Markdown shows the image '{image.FileName}' in its own size instead of the size the document gives it.");
            }
        }

        private static bool ReportCrop(WordImage image, WordMarkdownExportOptions options) {
            if (!image.Crop.HasCrop) return false;
            options.Warn($"Markdown shows the whole image '{image.FileName}' instead of its cropped part.");
            return true;
        }

        private const string MissingImageWarning = "The document refers to an image that it does not contain, so the image was emitted without a source.";

        private static bool TryGetExternalImageSource(WordImage image, WordMarkdownExportOptions options, out string source) {
            source = string.Empty;
            if (!image.IsExternal) {
                if (image.HasContent) return false;
                options.Warn(MissingImageWarning);
                return true;
            }

            if (!options.FallbackExternalImagesToLinks) {
                return false;
            }

            source = image.ExternalUri?.ToString() ?? image.FilePath;
            bool hasAddress = !string.IsNullOrWhiteSpace(source);
            if (!hasAddress) {
                source = image.ExternalRelationshipId ?? string.Empty;
            }

            // The picture is a link in the Word document too, so only a missing address is a loss.
            string message = $"Externally linked image '{source}' was emitted as a Markdown image reference because the binary payload is not stored in the Word package.";
            if (hasAddress) {
                options.DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(OfficeDiagnosticCodes.WordToMarkdownWarning, message,
                    OfficeConversionLossKind.None, OfficeDiagnosticSeverity.Information));
            } else {
                options.Warn(message);
            }
            ReportCrop(image, options);
            return true;
        }

        private TableBlock BuildTableBlock(WordTable table, WordMarkdownExportOptions options, CancellationToken cancellationToken) {
            var markdownTable = new TableBlock();
            var structuredHeaders = new List<OmdTableCell>();
            var structuredRows = new List<IReadOnlyList<OmdTableCell>>();

            if (table.Rows.Count == 0) {
                return markdownTable;
            }

            bool hasMergedCells = table.Rows.Any(row => row.Cells.Any(cell =>
                cell.ColumnSpan > 1 || cell.RowSpan > 1 ||
                cell.HasHorizontalMerge || cell.HasVerticalMerge));
            bool hasCellBorders = table.Rows.Any(row => row.Cells.Any(cell =>
                HasChildrenIncludingMarkup(cell.Node().ModelChild("tcPr").ModelChild("tcBorders"))));
            bool hasTableBorders = HasAuthoredTableBorders(table);
            if (hasMergedCells)
                options.Warn("Word table cell merges cannot be represented by a Markdown table; cell layout was flattened.");
            if (table.HasNestedTables)
                options.Warn("A table inside a Word table cell cannot be represented by a Markdown table; it was written as text in the cell.");
            if (hasCellBorders || hasTableBorders)
                options.Warn("Word table borders cannot be represented by a Markdown table; border formatting was omitted.");

            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
                var row = table.Rows[rowIndex];
                var structuredCells = new List<OmdTableCell>(row.Cells.Count);
                var markdownCells = new List<string>(row.Cells.Count);

                for (int cellIndex = 0; cellIndex < row.Cells.Count; cellIndex++) {
                    var cell = row.Cells[cellIndex];
                    var cellBlock = BuildTableCell(cell, options, cancellationToken);
                    structuredCells.Add(cellBlock);
                    markdownCells.Add(cellBlock.Markdown);

                    if (rowIndex == 0) {
                        markdownTable.AlignmentList.Add(GetAlignment(cell));
                    }
                }

                if (rowIndex == 0) {
                    for (int i = 0; i < markdownCells.Count; i++) {
                        markdownTable.HeaderList.Add(markdownCells[i]);
                    }
                    structuredHeaders.AddRange(structuredCells);
                } else {
                    markdownTable.RowList.Add(markdownCells);
                    structuredRows.Add(structuredCells);
                }
            }

            markdownTable.SetStructuredCells(structuredHeaders, structuredRows, markdownTable.ComputeContentSignature());
            return markdownTable;
        }

        /// <summary>Whether the element has any child, an XML comment or processing instruction included, as the model counts them.</summary>
        private static bool HasChildrenIncludingMarkup(OfficeXmlNode element) =>
            element.Exists && (WordConverterNodes.FirstChildIncludingMarkup(element).Exists || WordConverterNodes.HasMarkupInside(element));

        private static bool HasAuthoredTableBorders(WordTable table) {
            OfficeXmlNode tableProperties = table.PropertiesNode();
            if (HasChildrenIncludingMarkup(tableProperties.ModelChild("tblBorders"))) return true;

            WordStyleCatalog styles = WordStyleCatalog.For(table.Document);
            string? styleId = tableProperties.ModelChild("tblStyle").WVal() ?? styles.DefaultStyleId("table");
            var visited = new HashSet<string>(StringComparer.Ordinal);
            while (!string.IsNullOrWhiteSpace(styleId) && visited.Add(styleId!)) {
                OfficeXmlNode style = styles.FindStyleNodeById(styleId);
                if (style.IsNone) break;
                if (HasChildrenIncludingMarkup(style.ModelChild("tblPr").ModelChild("tblBorders")))
                    return true;
                if (style.ModelChildren("tblStylePr").Any(properties =>
                    IsActiveConditionalTableStyle(properties.WAttr("type"), table) &&
                    (properties.ModelDescendants("tblBorders").Any(HasChildrenIncludingMarkup) ||
                     properties.ModelDescendants("tcBorders").Any(HasChildrenIncludingMarkup))))
                    return true;
                styleId = style.ModelChild("basedOn").WVal();
            }
            return false;
        }

        private static bool IsActiveConditionalTableStyle(string? type, WordTable table) {
            if (type == "wholeTable") return true;
            if (type == "firstRow") return table.ConditionalFormattingFirstRow == true;
            if (type == "lastRow") return table.ConditionalFormattingLastRow == true;
            if (type == "firstCol") return table.ConditionalFormattingFirstColumn == true;
            if (type == "lastCol") return table.ConditionalFormattingLastColumn == true;
            if (type == "band1Horz") return table.ConditionalFormattingNoHorizontalBand != true;
            if (type == "band2Horz") return table.ConditionalFormattingNoHorizontalBand != true && table.Rows.Count > 1;
            if (type == "band1Vert") return table.ConditionalFormattingNoVerticalBand != true;
            if (type == "band2Vert") return table.ConditionalFormattingNoVerticalBand != true && table.Rows.Any(row => row.Cells.Count > 1);
            if (type == "nwCell") return table.ConditionalFormattingFirstRow == true && table.ConditionalFormattingFirstColumn == true;
            if (type == "neCell") return table.ConditionalFormattingFirstRow == true && table.ConditionalFormattingLastColumn == true;
            if (type == "swCell") return table.ConditionalFormattingLastRow == true && table.ConditionalFormattingFirstColumn == true;
            if (type == "seCell") return table.ConditionalFormattingLastRow == true && table.ConditionalFormattingLastColumn == true;
            return false;
        }

        private OmdTableCell BuildTableCell(WordTableCell cell, WordMarkdownExportOptions options, CancellationToken cancellationToken) {
            var blocks = new List<IMarkdownBlock>();
            var elements = cell.Elements;
            AppendBlocksFromElements(elements, block => blocks.Add(block), options, null, cancellationToken, allowQuoteHeuristic: true, trimBoundaryWhitespace: false);

            return new OmdTableCell(blocks);
        }

        private static OfficeAlignment? GetAlignment(WordTableCell cell) {
            var alignment = cell.Paragraphs.FirstOrDefault()?.Alignment;
            if (alignment == OfficeAlignment.Center) {
                return OfficeAlignment.Center;
            }

            if (alignment == OfficeAlignment.Right || alignment == OfficeAlignment.End) {
                return OfficeAlignment.Right;
            }

            if (alignment == OfficeAlignment.Left || alignment == OfficeAlignment.Start) {
                return OfficeAlignment.Left;
            }

            return null;
        }

        private static IMarkdownBlock WrapQuotedBlock(IMarkdownBlock block, int depth) {
            IMarkdownBlock current = block;
            for (int i = 0; i < depth; i++) {
                var quote = new QuoteBlock();
                quote.AddChildBlock(current);
                current = quote;
            }

            return current;
        }

        private void AppendFootnotes(WordDocument document, MarkdownDocument markdown, WordMarkdownExportOptions options) {
            foreach (FootnoteDefinitionBlock note in BuildNotes(document, options)) markdown.Add(note);
        }

        /// <summary>The definitions of the footnotes, then of the endnotes, each in reference order.</summary>
        internal IEnumerable<FootnoteDefinitionBlock> BuildNotes(WordDocument document, WordMarkdownExportOptions options) {
            IEnumerable<(long? Id, IReadOnlyList<WordParagraph>? Paragraphs, bool Endnote)> notes =
                document.Footnotes.OrderBy(note => note.ReferenceId).Select(note => (note.ReferenceId, note.ContentParagraphs, false))
                    .Concat(document.Endnotes.OrderBy(note => note.ReferenceId).Select(note => (note.ReferenceId, note.ContentParagraphs, true)));
            foreach ((long? id, IReadOnlyList<WordParagraph>? paragraphs, bool endnote) in notes) {
                if (!id.HasValue) {
                    continue;
                }

                var blocks = new List<IMarkdownBlock>();
                var convertedParagraphs = new HashSet<OfficeXmlNode>();
                foreach (var paragraph in paragraphs ?? Enumerable.Empty<WordParagraph>()) {
                    bool hasRuns = false;
                    try {
                        hasRuns = paragraph.GetRuns(WordContentControlExpansion.TextControls).Any();
                    } catch (InvalidOperationException ex) {
                        Debug.WriteLine($"GetRuns() failed for footnote paragraph during Markdown AST conversion: {ex.Message}");
                        hasRuns = false;
                    }

                    if (hasRuns && !convertedParagraphs.Add(paragraph.Node())) {
                        continue;
                    }

                    var paragraphBlocks = BuildParagraphBlocks(paragraph, options, hasCheckbox: false, checkboxChecked: false, allowQuoteHeuristic: false, trimBoundaryWhitespace: false);
                    for (int i = 0; i < paragraphBlocks.Count; i++) {
                        blocks.Add(paragraphBlocks[i]);
                    }
                }

                if (blocks.Count == 0) {
                    continue;
                }

                string label = NoteLabel(id.Value, endnote);
                string text = string.Join("\n\n", blocks.Select(block => block.RenderMarkdown()));
                if (paragraphs!.Any(paragraph => paragraph.Node().Ancestor(WordXml.W, "tc").Exists))
                    options.Warn("A table in a Word note was exported as the paragraphs of its cells.");
                yield return new FootnoteDefinitionBlock(label, text, blocks, syntaxChildren: null);
            }
        }
    }
}
