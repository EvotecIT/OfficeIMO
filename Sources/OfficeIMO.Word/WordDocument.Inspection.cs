using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const int MaximumInspectionNoteDepth = 32;
        private const int MaximumReaderTableDepth = 32;

        /// <summary>Creates an independent snapshot of document metadata, sections, stories, paragraphs, tables, notes, and images.</summary>
        /// <returns>A snapshot suitable for inspection or serialization without retaining live Open XML elements.</returns>
        /// <exception cref="InvalidDataException">Generated list markers exceed the supported marker length or document character budget.</exception>
        public WordDocumentInfo Inspect() => Inspect(includeImageBytes: true, CancellationToken.None);

        /// <summary>Creates the native semantic snapshot, optionally retaining image descriptors without copying their payload bytes.</summary>
        /// <param name="includeImageBytes">When false, image payloads are not read or copied; image metadata remains available.</param>
        /// <param name="cancellationToken">Cancellation checked between source sections, paragraphs, table cells and notes.</param>
        public WordDocumentInfo Inspect(bool includeImageBytes, CancellationToken cancellationToken = default) =>
            Inspect(includeImageBytes, textStructureOnly: false, forReader: false, cancellationToken);

        /// <summary>
        /// Creates the snapshot a format converter reads: plain and rich text controls are listed as the runs they hold,
        /// so their formatting survives, while other controls stay one run. Equations are runs of text on one line.
        /// </summary>
        internal WordDocumentInfo InspectForConversion(WordContentControlExpansion contentControls = WordContentControlExpansion.TextControls, bool equations = true) =>
            Inspect(includeImageBytes: true, textStructureOnly: false, forReader: false, CancellationToken.None, contentControls, equations, keepSource: true);

        /// <summary>Inspects text and metadata without resolving formatting, tab stops, images or statistics.</summary>
        internal WordDocumentInfo InspectTextStructure(CancellationToken cancellationToken = default) =>
            Inspect(includeImageBytes: false, textStructureOnly: true, forReader: false, cancellationToken);

        /// <summary>
        /// Creates the Reader snapshot with authored hierarchy and nested table content.
        /// It has no statistics; text-only structure also skips formatting, tab stops and images.
        /// </summary>
        internal WordDocumentInfo InspectForReader(bool textStructureOnly, CancellationToken cancellationToken) =>
            Inspect(includeImageBytes: !textStructureOnly, textStructureOnly, forReader: true, cancellationToken, WordContentControlExpansion.Pictures);

        private WordDocumentInfo Inspect(bool includeImageBytes, bool textStructureOnly, bool forReader, CancellationToken cancellationToken,
            WordContentControlExpansion contentControls = WordContentControlExpansion.None, bool equations = false, bool keepSource = false) {
            cancellationToken.ThrowIfCancellationRequested();
            using var bodySections = UseBodySectionSnapshot();
            using var storyScope = WordHeaderFooterResolutionSnapshot.Begin(this, cancellationToken);
            using var visibilityScope = WordComplexFieldRunVisibility.BeginConversionScope();
            using var styleCatalogScope = WordListNumberingResolver.BeginReadOnlyPass(this);
            using var formattingScope = forReader ? WordRunFormatting.BeginConversionScope(cancellationToken) : null;
            var snapshot = new WordDocumentInfo {
                FilePath = string.IsNullOrWhiteSpace(FilePath) ? null : FilePath,
                Title = Properties?.Title,
                Author = Properties?.Author,
                Subject = Properties?.Subject,
                Keywords = Properties?.Keywords,
            };
            // Statistics walk the whole document several times; the text-structure and Reader snapshots stay internal and never read them.
            if (!textStructureOnly && !forReader) snapshot.Statistics = new WordDocumentStatisticsInfo(Statistics);
            var expansionContext = new InspectionExpansionContext(BuildParagraphStyleNameLookup(),
                WordDocumentTraversal.BuildResolvedListMarkers(this, cancellationToken)) {
                IncludeImageBytes = includeImageBytes,
                TextStructureOnly = textStructureOnly,
                ContentControls = contentControls,
                ReaderStyles = forReader ? GetStyleDefinitionsRoot() : null,
                Equations = equations || forReader,
                KeepSource = keepSource,
                CancellationToken = cancellationToken
            };

            for (int sectionIndex = 0; sectionIndex < Sections.Count; sectionIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                var section = Sections[sectionIndex];
                OfficeXmlNode properties = section.SectionNode;
                OfficeXmlNode pageSize = WordSection.FindSectionChild(properties, "pgSz");
                OfficeXmlNode pageMargins = WordSection.FindSectionChild(properties, "pgMar");
                var sectionSnapshot = new WordSectionInfo {
                    Index = sectionIndex,
                    SectionBreakType = ResolveSectionBreakType(section, sectionIndex),
                    Orientation = NormalizeInspectionToken(pageSize.WAttr("orient")) ?? section.PageSetup.Orientation.ToString(),
                    PageWidth = ReadTwipLength(pageSize.WUInt32("w")),
                    PageHeight = ReadTwipLength(pageSize.WUInt32("h")),
                    MarginTop = ReadTwipLength(pageMargins.WInt32("top")),
                    MarginBottom = ReadTwipLength(pageMargins.WInt32("bottom")),
                    MarginLeft = ReadTwipLength(pageMargins.WUInt32("left")),
                    MarginRight = ReadTwipLength(pageMargins.WUInt32("right")),
                    HeaderMargin = ReadTwipLength(pageMargins.WUInt32("header")),
                    FooterMargin = ReadTwipLength(pageMargins.WUInt32("footer")),
                    ColumnCount = section.ColumnCount,
                    ColumnSpacing = section.ColumnsSpace,
                    HasColumnSeparator = WordSection.FindSectionChild(properties, "cols").OnOffAttr(W, "sep") ?? false,
                    PageNumberStart = WordSection.FindSectionChild(properties, "pgNumType").WInt32("start"),
                    HeaderCount = CountHeaderParts(section.Headers),
                    FooterCount = CountFooterParts(section.Footers),
                    DifferentFirstPage = section.PageSetup.DifferentFirstPage,
                    DifferentOddAndEvenPages = section.PageSetup.DifferentOddAndEvenPages,
                    DocumentOddEvenSettingEnabled = section.DocumentOddEvenSettingEnabled,
                    HasExplicitDefaultHeader = HasStoryReference(properties, "headerReference", "default"),
                    HasExplicitDefaultFooter = HasStoryReference(properties, "footerReference", "default"),
                    HasExplicitFirstHeader = HasStoryReference(properties, "headerReference", "first"),
                    HasExplicitFirstFooter = HasStoryReference(properties, "footerReference", "first"),
                    HasExplicitEvenHeader = HasStoryReference(properties, "headerReference", "even"),
                    HasExplicitEvenFooter = HasStoryReference(properties, "footerReference", "even"),
                    DefaultHeader = BuildHeaderFooterSnapshot(section.Headers?.Default, "header", "default", expansionContext),
                    DefaultFooter = BuildHeaderFooterSnapshot(section.Footers?.Default, "footer", "default", expansionContext),
                    FirstHeader = BuildHeaderFooterSnapshot(section.Headers?.First, "header", "first", expansionContext),
                    FirstFooter = BuildHeaderFooterSnapshot(section.Footers?.First, "footer", "first", expansionContext),
                    EvenHeader = BuildHeaderFooterSnapshot(section.ResolveEvenHeader(), "header", "even", expansionContext),
                    EvenFooter = BuildHeaderFooterSnapshot(section.ResolveEvenFooter(), "footer", "even", expansionContext),
                };

                int order = 0;
                IEnumerable<OfficeXmlNode> blocks = WordInlineCollections.SectionBlocks(section, this);
                if (blocks is IReadOnlyCollection<OfficeXmlNode> known) sectionSnapshot.ReserveElements(known.Count);
                foreach (OfficeXmlNode block in WordInlineCollections.FlattenBlocks(blocks, expandControls: true)) {
                    if (!block.IsModelElement()) continue;
                    if (block.Is(W, "p")) {
                        if (WordSection.IsPureSectionBreakParagraph(block)) continue;
                        // A paragraph of plain runs always has content for the model; others are projected to find out.
                        bool plainRuns = WordOwnedText.HoldsOnlyPlainRuns(block);
                        if (!plainRuns && this.ConvertParagraphNodeToWordParagraphs(block, cancellationToken).Count == 0) continue;
                        var paragraphSnapshot = BuildParagraphSnapshot(block, expansionContext, plainRuns);
                        paragraphSnapshot.Order = order++;
                        sectionSnapshot.AddElement(paragraphSnapshot);
                    } else if (block.Is(W, "tbl")) {
                        var tableSnapshot = BuildTableSnapshot(new WordTable(this, block), expansionContext);
                        tableSnapshot.Order = order++;
                        sectionSnapshot.AddElement(tableSnapshot);
                    } else if (expansionContext.ReaderStyles.HasValue && block.Is(W, "altChunk")) {
                        OfficeXmlNode altChunk = block;
                        sectionSnapshot.AddElement(new WordEmbeddedDocumentInfo(() => new WordEmbeddedDocument(this, altChunk)) { Order = order++ });
                    }
                }

                snapshot.AddSection(sectionSnapshot);
            }

            return snapshot;
        }

        private static int CountHeaderParts(WordHeaders? collection) {
            if (collection == null) {
                return 0;
            }

            int count = 0;
            if (collection.Default != null) count++;
            if (collection.Even != null) count++;
            if (collection.First != null) count++;
            return count;
        }

        private static int CountFooterParts(WordFooters? collection) {
            if (collection == null) {
                return 0;
            }

            int count = 0;
            if (collection.Default != null) count++;
            if (collection.Even != null) count++;
            if (collection.First != null) count++;
            return count;
        }

        private static string? ResolveSectionBreakType(WordSection section, int sectionIndex) {
            if (section == null || sectionIndex <= 0) {
                return null;
            }

            string? sectionType = WordSection.FindSectionChild(section.SectionNode, "type").WVal();
            return NormalizeInspectionToken(sectionType) ?? "NextPage";
        }

        private static bool HasStoryReference(OfficeXmlNode properties, string referenceName, string type) =>
            properties.ModelChildren(referenceName).Any(reference => reference.WAttr("type") == type);

        private WordHeaderFooterInfo? BuildHeaderFooterSnapshot(
            WordHeaderFooter? headerFooter,
            string kind,
            string variant,
            InspectionExpansionContext expansionContext) {
            if (headerFooter == null) {
                return null;
            }

            var snapshot = new WordHeaderFooterInfo {
                Kind = kind,
                Variant = variant,
            };

            int order = 0;
            foreach (OfficeXmlNode child in WordInlineCollections.FlattenBlocks(headerFooter.StoryRoot.Elements(), expandControls: true)) {
                if (!child.IsModelElement()) continue;
                if (child.Is(W, "p")) {
                    var paragraph = BuildParagraphSnapshot(child, expansionContext);
                    paragraph.Order = order++;
                    snapshot.AddElement(paragraph);
                } else if (child.Is(W, "tbl")) {
                    var table = BuildTableSnapshot(new WordTable(this, child), expansionContext);
                    table.Order = order++;
                    snapshot.AddElement(table);
                    snapshot.TableCount++;
                }
            }

            return snapshot;
        }

        private WordParagraphInfo BuildParagraphSnapshot(OfficeXmlNode paragraphNode, InspectionExpansionContext expansionContext) =>
            BuildParagraphSnapshot(paragraphNode, expansionContext, WordOwnedText.HoldsOnlyPlainRuns(paragraphNode));

        private WordParagraphInfo BuildParagraphSnapshot(OfficeXmlNode paragraphNode, InspectionExpansionContext expansionContext, bool plainRuns) {
            expansionContext.CancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode bookmarkStart = paragraphNode.ModelChild("bookmarkStart");
            var snapshot = new WordParagraphInfo {
                StyleId = paragraphNode.Child(W, "pPr").Child(W, "pStyle").WVal(),
                BookmarkName = bookmarkStart.WAttr("name"),
                BookmarkId = bookmarkStart.WInt32("id"),
            };
            if (expansionContext.KeepSource || expansionContext.ReaderStyles.HasValue) snapshot.Source = paragraphNode;
            snapshot.StyleName = ResolveParagraphStyleName(paragraphNode, snapshot.StyleId, expansionContext);
            if (WordListNumberingResolver.TryResolve(paragraphNode, this, out WordListNumberingResolver.ResolvedNumbering numbering)) {
                WordParagraph listParagraph = WordParagraph.Wrap(this, paragraphNode);
                snapshot.IsListItem = true;
                WordDocumentTraversal.ListInfo? list = WordDocumentTraversal.GetListInfo(listParagraph);
                snapshot.IsOrderedList = list?.Ordered;
                if (expansionContext.KeepSource) snapshot.NumberingLevel = list;
                snapshot.ListLevel = numbering.Level;
                snapshot.ListStyleName = expansionContext.ListStyleNameFor(listParagraph);
                if (expansionContext.ListMarkers.TryGetValue(listParagraph, out WordDocumentTraversal.ResolvedListMarker listMarker)) {
                    snapshot.CounterFormat = WordDocumentTraversal.EffectiveCounterFormat(listMarker.Info.NumberFormat, listMarker.Info.LegalNumbering);
                    snapshot.CounterPattern = listMarker.Info.LevelText;
                    snapshot.CounterSeparator = listMarker.Info.LevelSuffix;
                    snapshot.ListMarker = listMarker.Marker;
                    snapshot.ListIndex = listMarker.Info.Ordered ? listMarker.Index : null;
                }
            }
            if (expansionContext.ReaderStyles is { } styles) {
                snapshot.AuthoredHeadingLevel = expansionContext.HeadingLevelFor(paragraphNode, snapshot.StyleId, styles);
            }
            if (plainRuns && expansionContext.TextStructureOnly && TryReadPlainRuns(paragraphNode, snapshot, listRuns: !expansionContext.ReaderStyles.HasValue)) {
                return snapshot;
            }
            AddParagraphContent(snapshot, paragraphNode, expansionContext);
            return snapshot;
        }

        /// <summary>Reads the paragraph's formatting, runs, fields and tab stops through the paragraph model.</summary>
        private void AddParagraphContent(WordParagraphInfo snapshot, OfficeXmlNode paragraphNode, InspectionExpansionContext expansionContext) {
            WordParagraph paragraph = WordParagraph.Wrap(this, paragraphNode);
            WordReaderText? readerText = expansionContext.ReaderStyles.HasValue ? new WordReaderText() : null;
            if (readerText == null) snapshot.Text = string.Concat(paragraph.GetRuns().Select(run => run.Text));
            if (!expansionContext.TextStructureOnly) {
                // A border view reads the paragraph's live properties, so one view serves all sixteen reads.
                WordParagraphBorders borders = paragraph.Borders;
                snapshot.Alignment = paragraph.Alignment;
                snapshot.JustificationVariant = paragraph.JustificationVariant;
                snapshot.IndentStart = paragraph.IndentStart;
                snapshot.IndentEnd = paragraph.IndentEnd;
                snapshot.FirstLineIndent = paragraph.FirstLineIndent;
                snapshot.HangingIndent = paragraph.HangingIndent;
                snapshot.SpaceAbove = paragraph.SpacingBefore;
                snapshot.SpaceBelow = paragraph.SpacingAfter;
                snapshot.LineSpacing = paragraph.LineSpacing;
                snapshot.LineSpacingValue = paragraph.NativeLineSpacingValue;
                snapshot.LineSpacingRule = paragraph.NativeLineSpacingRule?.ToString()
                    ?? paragraph.ParagraphNode.WChild("pPr").WChild("spacing").WAttr("lineRule");
                snapshot.ParagraphFillColor = paragraph.ParagraphFillColor;
                snapshot.ShadingPattern = paragraph.ShadingPattern;
                snapshot.LeftBorder = BuildParagraphBorderSnapshot(
                    borders.LeftStyle,
                    borders.LeftColorValue,
                    borders.LeftSize,
                    borders.LeftSpace);
                snapshot.RightBorder = BuildParagraphBorderSnapshot(
                    borders.RightStyle,
                    borders.RightColorValue,
                    borders.RightSize,
                    borders.RightSpace);
                snapshot.TopBorder = BuildParagraphBorderSnapshot(
                    borders.TopStyle,
                    borders.TopColorValue,
                    borders.TopSize,
                    borders.TopSpace);
                snapshot.BottomBorder = BuildParagraphBorderSnapshot(
                    borders.BottomStyle,
                    borders.BottomColorValue,
                    borders.BottomSize,
                    borders.BottomSpace);
                snapshot.IsRightToLeft = paragraph.RightToLeft;
                snapshot.KeepWithNext = paragraph.KeepWithNext;
                snapshot.KeepLinesTogether = paragraph.KeepLinesTogether;
                snapshot.AvoidWidowAndOrphan = paragraph.AvoidWidowAndOrphan;
                snapshot.PageBreakBefore = paragraph.PageBreakBefore;
            }

            // Walk runs and simple fields together so a field's insertion index uses the
            // same run sequence that is stored in the inspection snapshot.
            int runIndex = 0;
            var fieldVisibility = WordComplexFieldRunVisibility.ForParagraph(paragraph.ParagraphNode);
            bool readEquations = expansionContext.Equations;
            bool hasEquation = false;
            foreach (OfficeXmlNode item in EnumerateInspectionInlineItems(paragraphNode, expansionContext.ContentControls, readEquations)) {
                OfficeXmlNode containingLink = item.Ancestor(W, "hyperlink");
                if (item.Is(W, "fldSimple")) {
                    bool nestedInUnsupportedContainer = containingLink.Exists;
                    for (OfficeXmlNode parent = item.Parent; !nestedInUnsupportedContainer && parent.Exists && parent != paragraphNode; parent = parent.Parent) {
                        nestedInUnsupportedContainer = parent.NamespaceId == W && parent.LocalName is "customXml" or "sdt";
                    }
                    AddInlineField(item, runIndex, nestedInUnsupportedContainer, containingLink);
                    continue;
                }

                if (ReadRun(item) is not { } run) continue;
                snapshot.AddRun(run);
                runIndex++;
            }
            if (readerText != null) snapshot.Text = readerText.Complete();
            else if (hasEquation) snapshot.Text = string.Concat(snapshot.RunsWithFieldResults.Select(run => run.Text));
            if (expansionContext.ReaderStyles.HasValue && WordGraphicText.IsIn(paragraph, textBoxes: true)) {
                // The Reader gets the words of the paragraph's charts and SmartArt, also those in its text boxes, after its text.
                snapshot.Graphics = WordGraphicText.Read(paragraph, textBoxes: true);
                foreach (WordGraphicText graphic in snapshot.Graphics) {
                    string words = string.Join("\n", (graphic.Chart?.Title is { } title ? new[] { title } : Array.Empty<string>()).Concat(graphic.Lines));
                    if (words.Length == 0) continue;
                    if (!string.IsNullOrEmpty(snapshot.Text)) words = "\n" + words;
                    snapshot.AddRun(new WordRunInfo { Text = words });
                    snapshot.Text += words;
                }
            }

            WordRunInfo? ReadRun(OfficeXmlNode item) {
                readerText?.StartRun();
                WordComplexFieldRunVisibility.FieldState? fieldsBefore = fieldVisibility.CurrentState;
                if (item.NamespaceId == WordXml.M) {
                    if (!fieldVisibility.IsVisible) return null;
                    hasEquation = true;
                    string equation = OfficeMathText.GetText(item);
                    readerText?.Append(equation);
                    return Track(new WordRunInfo {
                        Text = equation,
                        EquationCount = item.Is(WordXml.M, "oMath") ? 1 : item.Descendants(WordXml.M, "oMath").Count
                    });
                }
                WordParagraph run;
                if (item.Is(W, "r")) {
                    readerText?.AppendRun(item, fieldVisibility.CurrentState);
                    OfficeXmlNode visible = fieldVisibility.GetVisibleRun(item, out IReadOnlyList<OfficeXmlNode>? sourceChildren);
                    if (visible.IsNone) return readerText?.RunHasText == true ? Track(new WordRunInfo()) : null;
                    run = WordParagraph.Wrap(this, paragraphNode, item);
                    if (visible != item) run.VisibleRunNode = visible;
                    run.VisibleRunSourceChildren = sourceChildren;
                } else {
                    if (!fieldVisibility.IsVisible) return null;
                    readerText?.Append(item);
                    run = WordParagraph.WrapContentControl(this, paragraphNode, item);
                }

                // Read the content control before attaching metadata for the whole enclosing hyperlink.
                string runText = readerText == null ? run.Text : string.Empty;
                var nonTextBreaks = readerText == null ? run.GetNonTextBreakPositions() : null;
                run.SetInlineHyperlink(item.Ancestor(W, "hyperlink"));
                var hyperlink = run.Hyperlink;
                (string? Uri, string? Anchor)? fieldLink = hyperlink == null && expansionContext.ReaderStyles.HasValue
                    ? expansionContext.FieldLinkFor(item, fieldsBefore) ?? expansionContext.FieldLinkFor(default, fieldVisibility.CurrentState) : null;
                if (expansionContext.TextStructureOnly) {
                    return Track(new WordRunInfo {
                        Text = runText,
                        NonTextBreaks = nonTextBreaks,
                        IsHyperlink = hyperlink != null || fieldLink != null,
                        HyperlinkUri = hyperlink?.UriText ?? fieldLink?.Uri,
                        HyperlinkAnchor = hyperlink?.Anchor ?? fieldLink?.Anchor,
                        Footnote = BuildFootnoteSnapshot(run.Footnote, expansionContext),
                        Endnote = BuildEndnoteSnapshot(run.Endnote, expansionContext),
                    });
                }

                var images = run.GetPositionedImages().Select(positionedImage =>
                    new WordPositionedImageSnapshot(positionedImage.Offset,
                        BuildInlineImageSnapshot(positionedImage.Image, expansionContext))).ToArray();
                OfficeColor? authoredColor = run.Color;
                return Track(new WordRunInfo {
                    Source = expansionContext.KeepSource ? run : null,
                    Text = runText,
                    NonTextBreaks = nonTextBreaks,
                    Bold = run.Bold,
                    Italic = run.Italic,
                    Underline = run.Underline,
                    UnderlineStyle = run.UnderlineStyle,
                    StrikethroughStyle = run.StrikethroughStyle,
                    FontSize = run.FontSize,
                    FontFamily = run.FontFamily,
                    Color = authoredColor,
                    ResolvedColor = authoredColor is OfficeColor color ? WordRunColor.Resolve(color, this) : null,
                    Highlight = run.Highlight,
                    BackgroundColor = run.BackgroundColor,
                    RunShadingPattern = ReadInspectionShading(hyperlink?.PropertiesNode ?? run.DirectRunPropertiesNode),
                    Baseline = run.Baseline,
                    Capitalization = WordTextFormattingMaps.ToOffice(expansionContext.CapsStyleFor(run)),
                    IsHyperlink = hyperlink != null || fieldLink != null,
                    HyperlinkUri = hyperlink?.UriText ?? fieldLink?.Uri,
                    HyperlinkAnchor = hyperlink?.Anchor ?? fieldLink?.Anchor,
                    Footnote = BuildFootnoteSnapshot(run.Footnote, expansionContext),
                    Endnote = BuildEndnoteSnapshot(run.Endnote, expansionContext),
                    InlineImage = images.FirstOrDefault()?.Image,
                    PositionedImages = images,
                });
            }

            WordRunInfo Track(WordRunInfo run) => readerText?.SetRun(run) ?? run;

            List<WordRunInfo> ReadFieldResult(OfficeXmlNode field) {
                var runs = new List<WordRunInfo>();
                foreach (OfficeXmlNode item in EnumerateInspectionInlineItems(field, expansionContext.ContentControls, readEquations)) {
                    if (item.Is(W, "fldSimple")) runs.AddRange(ReadFieldResult(item));
                    else if (ReadRun(item) is { } run) runs.Add(run);
                }
                return runs;
            }

            void AddInlineField(OfficeXmlNode field, int index, bool nestedInUnsupportedContainer, OfficeXmlNode containingLink) {
                WordHyperlink? link = containingLink.Exists ? new WordHyperlink(this, paragraphNode, containingLink) : null;
                OfficeXmlNode[] resultRuns = field.DescendantElements(excludeUnknownContent: true).Where(node => node.Is(W, "r")).ToArray();
                // A hidden field is read too: a marker inside it can end the field that hides the text after it.
                bool hidden = !fieldVisibility.IsVisible, hasOpenField = fieldVisibility.HasOpenField;
                int start = readerText?.Length ?? 0;
                List<WordRunInfo> result = ReadFieldResult(field);
                if (hidden) readerText?.RemoveSince(start);
                bool hasFormat = resultRuns.Any(resultRun => resultRun.WChild("rPr").Elements().Any(child => !child.Is(W, "noProof")));
                bool onlyText = !field.ModelDescendants("fldSimple").Any() && field.Elements().All(child => child.Is(W, "r")) &&
                    resultRuns.All(resultRun => resultRun.Elements().All(child => child.Is(W, "rPr") || child.Is(W, "t")));
                snapshot.AddInlineField(new WordInlineFieldInfo {
                    RunIndex = index,
                    Instruction = field.WAttr("instr") ?? string.Empty,
                    ResultText = WordParagraph.ReadVisibleText(field),
                    IsLocked = field.OnOffAttr(W, "fldLock") ?? false,
                    IsDirty = field.OnOffAttr(W, "dirty") ?? false,
                    HasUnsupportedContainer = nestedInUnsupportedContainer || hasOpenField,
                    HyperlinkUri = link?.UriText,
                    HyperlinkAnchor = link?.Anchor,
                    IsHiddenInstructionContent = hidden,
                    ResultRuns = hidden ? Array.Empty<WordRunInfo>() : result,
                    HasFormattedResult = hasFormat,
                    HasUnsupportedResultContent = hasFormat || !onlyText,
                    HasOnlyTextResult = onlyText
                });
            }

            if (expansionContext.TextStructureOnly) return;

            foreach (var tabStop in paragraph.TabStops) {
                snapshot.AddTabStop(new WordTabStopInfo {
                    Alignment = tabStop.Alignment,
                    Leader = tabStop.Leader,
                    Position = tabStop.Position,
                });
            }
        }

        /// <summary>
        /// Reads a paragraph that <see cref="WordOwnedText.HoldsOnlyPlainRuns"/> from its XML, without a paragraph object for each run. A Reader
        /// snapshot leaves such runs out, because the Reader takes only links, notes and formatting from runs.
        /// </summary>
        /// <returns>False when an open field hides the paragraph's text or a run needs the full run walk.</returns>
        private static bool TryReadPlainRuns(OfficeXmlNode paragraph, WordParagraphInfo snapshot, bool listRuns) {
            if (WordComplexFieldRunVisibility.StateBefore(paragraph) is { HiddenCount: > 0 }) return false;
            string? single = null;
            System.Text.StringBuilder? joined = null;
            foreach (OfficeXmlNode run in paragraph.Children(W, "r")) {
                if (!WordOwnedText.TryRead(run.Tree!, run.Node, out string text)) return false;
                if (single == null) single = text;
                else if (text.Length > 0) (joined ??= new System.Text.StringBuilder(single)).Append(text);
            }
            snapshot.Text = joined?.ToString() ?? single ?? string.Empty;
            if (!listRuns) return true;
            foreach (OfficeXmlNode run in paragraph.Children(W, "r")) {
                WordOwnedText.TryRead(run.Tree!, run.Node, out string text);
                snapshot.AddRun(new WordRunInfo { Text = text });
            }
            return true;
        }

        private static IEnumerable<OfficeXmlNode> EnumerateInspectionInlineItems(OfficeXmlNode container, WordContentControlExpansion contentControls, bool equations) {
            foreach (OfficeXmlNode item in container.Children()) {
                if (equations && item.NamespaceId == WordXml.M && item.LocalName is "oMath" or "oMathPara" && item.IsModelElement()) {
                    yield return item;
                    continue;
                }
                if (item.NamespaceId != W || !item.IsModelElement()) continue;
                switch (item.LocalName) {
                    case "fldSimple": case "r":
                        yield return item;
                        break;
                    case "sdt":
                        if (WordContentControlExpansions.Expands(contentControls, item) ||
                            item.DescendantElements(excludeUnknownContent: true).Any(node => node.NamespaceId == W && node.LocalName is "fldSimple" or "fldChar")) {
                            foreach (OfficeXmlNode nested in EnumerateInspectionInlineItems(item.WChild("sdtContent"), contentControls, equations)) yield return nested;
                        } else {
                            yield return item;
                        }
                        break;
                    case "hyperlink": case "customXml": case "smartTag": case "bdo": case "dir": case "sdtContent": case "ins": case "moveTo":
                        foreach (OfficeXmlNode nested in EnumerateInspectionInlineItems(item, contentControls, equations)) yield return nested;
                        break;
                }
            }
        }

        private static WordShadingPattern? ReadInspectionShading(OfficeXmlNode properties) {
            string? token = properties.WChild("shd").WVal();
            return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordShadingPattern pattern), pattern, token);
        }

        private static WordInlineImageInfo BuildInlineImageSnapshot(WordImage image, InspectionExpansionContext context) => new WordInlineImageInfo {
            FilePath = string.IsNullOrWhiteSpace(image.FilePath) ? null : image.FilePath,
            FileName = image.FileName,
            ContentType = ResolveImageContentType(image),
            Bytes = !context.IncludeImageBytes || !image.HasContent ? null : image.ToBytes(),
            AltText = image.AltText,
            AltTextTitle = image.AltTextTitle,
            Width = image.Width,
            Height = image.Height,
            IsInline = image.WrapText == WordTextWrapping.InLineWithText,
            WrapText = image.WrapText?.ToString(),
            Source = context.KeepSource || context.ReaderStyles.HasValue ? image : null,
        };

        private IReadOnlyDictionary<string, string?> BuildParagraphStyleNameLookup() {
            var lookup = new Dictionary<string, string?>(StringComparer.Ordinal);
            OfficeXmlNode styles = WordPackageView.For(this).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            foreach (OfficeXmlNode candidate in styles.ModelChildren("style")) {
                string? styleId = candidate.WAttr("styleId");
                if (!string.IsNullOrWhiteSpace(styleId) && !lookup.ContainsKey(styleId!)) {
                    lookup.Add(styleId!, candidate.WChild("name").WVal());
                }
            }
            return lookup;
        }

        private string? ResolveParagraphStyleName(OfficeXmlNode paragraph, string? styleId, InspectionExpansionContext expansionContext) {
            // The name depends on the style identifier only, so each identifier is resolved once.
            if (styleId == null) return null;
            if (!expansionContext.ResolvedStyleNames.TryGetValue(styleId, out string? name)) {
                WordParagraphStyle? style = WordParagraph.Wrap(this, paragraph).Style;
                name = style == WordParagraphStyle.Custom && !string.IsNullOrWhiteSpace(styleId)
                    && expansionContext.ParagraphStyleNames.TryGetValue(styleId, out string? authored)
                        ? authored ?? style?.ToString()
                        : style?.ToString();
                expansionContext.ResolvedStyleNames.Add(styleId, name);
            }
            return name;
        }

        private WordTableInfo BuildTableSnapshot(WordTable table, InspectionExpansionContext expansionContext, int depth = 1) {
            expansionContext.CancellationToken.ThrowIfCancellationRequested();
            // Rows and Cells build a new list on each access, so read them once.
            IReadOnlyList<WordTableRow> rows = table.Rows;
            var rowCells = new List<IReadOnlyList<WordTableCell>>(rows.Count);
            foreach (WordTableRow row in rows) {
                rowCells.Add(row.Cells);
            }
            var snapshot = new WordTableInfo {
                Source = expansionContext.KeepSource ? table : null,
                RowCount = rows.Count,
                ColumnCount = rows.Count == 0 ? 0 : rowCells.Max(cells => cells.Count),
                LogicalColumnCount = rows.Count == 0 ? 0 : WordTableXml.DeclaredGridColumnCount(table.TableNode),
                StyleName = table.Style?.ToString(),
                Title = table.Title,
                Description = table.Description,
                RepeatHeaderRow = rows.Count > 0 && table.RepeatHeaderRow,
            };

            if (!expansionContext.TextStructureOnly) {
                var gridColumnWidths = table.GridColumnWidths;
                if (gridColumnWidths.Count > 0) {
                    foreach (var width in gridColumnWidths) {
                        snapshot.AddColumnWidth(width);
                    }
                } else if (rows.Count > 0) {
                    foreach (var cell in rowCells[0]) {
                        // Snapshot columns are physical lengths. Zero marks an unresolved preference
                        // for destination adapters; percentages are never interpreted as twips.
                        snapshot.AddColumnWidth(OfficeLength.Points(WordTableWidthNative.AbsoluteCellPoints(cell) ?? 0D));
                    }
                }
            }

            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> cells = rowCells[rowIndex];
                OfficeXmlNode row = rows[rowIndex].RowNode;
                long logicalColumn = Math.Max(0, WordTableXml.GridBefore(row));
                var rowSnapshot = new WordTableRowInfo {
                    RowIndex = rowIndex,
                };

                for (int columnIndex = 0; columnIndex < cells.Count; columnIndex++) {
                    var cell = cells[columnIndex];
                    var cellSnapshot = new WordTableCellInfo {
                        Source = expansionContext.KeepSource ? cell : null,
                        ColumnIndex = columnIndex,
                        LogicalColumnIndex = logicalColumn,
                        HasHorizontalMerge = cell.HasHorizontalMerge,
                        HasVerticalMerge = cell.HasVerticalMerge,
                    };
                    int gridSpan = WordTableXml.GridSpan(cell.CellNode);
                    logicalColumn += gridSpan;
                    snapshot.HasGridSpans |= gridSpan > 1;
                    cellSnapshot.ColumnSpan = cell.ColumnSpan;
                    if (!expansionContext.TextStructureOnly) {
                        cellSnapshot.FillColor = cell.FillColor;
                        cellSnapshot.LeftBorder = BuildBorderSnapshot(
                            cell.Borders.LeftStyle,
                            cell.Borders.LeftColorValue,
                            cell.Borders.LeftSize);
                        cellSnapshot.RightBorder = BuildBorderSnapshot(
                            cell.Borders.RightStyle,
                            cell.Borders.RightColorValue,
                            cell.Borders.RightSize);
                        cellSnapshot.TopBorder = BuildBorderSnapshot(
                            cell.Borders.TopStyle,
                            cell.Borders.TopColorValue,
                            cell.Borders.TopSize);
                        cellSnapshot.BottomBorder = BuildBorderSnapshot(
                            cell.Borders.BottomStyle,
                            cell.Borders.BottomColorValue,
                            cell.Borders.BottomSize);
                    }

                    snapshot.HasHorizontalMerges |= cellSnapshot.HasHorizontalMerge;
                    snapshot.HasVerticalMerges |= cellSnapshot.HasVerticalMerge;

                    BuildCellContentSnapshot(cell, cellSnapshot, expansionContext, depth);

                    rowSnapshot.AddCell(cellSnapshot);
                }

                snapshot.LogicalColumnCount = Math.Max(snapshot.LogicalColumnCount, logicalColumn + Math.Max(0, WordTableXml.GridAfter(row)));
                snapshot.AddRow(rowSnapshot);
            }

            if (snapshot.HasVerticalMerges) SetRowSpans(snapshot, rowCells);
            return snapshot;
        }

        // Gives each cell the RowSpan of its WordTableCell. Reading that property looks through the rows for every cell.
        private static void SetRowSpans(WordTableInfo table, List<IReadOnlyList<WordTableCell>> cells) {
            var below = new Dictionary<long, (int Cell, int Run)>();
            for (int row = table.Rows.Count - 1; row >= 0; row--) {
                IReadOnlyList<WordTableCellInfo> above = row > 0 ? table.Rows[row - 1].Cells : Array.Empty<WordTableCellInfo>();
                var runs = new Dictionary<long, (int Cell, int Run)>();
                int aboveIndex = 0;
                for (int index = 0; index < cells[row].Count; index++) {
                    WordTableCellInfo cell = table.Rows[row].Cells[index];
                    if (!cell.HasVerticalMerge) continue;
                    int run = 1;
                    if (below.TryGetValue(cell.LogicalColumnIndex, out (int Cell, int Run) next)
                        && cells[row + 1][next.Cell].VerticalMerge == WordCellMerge.Continue
                        && table.Rows[row + 1].Cells[next.Cell].ColumnSpan == cell.ColumnSpan) run += next.Run;
                    runs[cell.LogicalColumnIndex] = (index, run);
                    while (aboveIndex < above.Count && above[aboveIndex].LogicalColumnIndex < cell.LogicalColumnIndex) aboveIndex++;
                    // Word starts a merge at a continuation without a merged cell of the same columns right above.
                    bool continues = cells[row][index].VerticalMerge == WordCellMerge.Continue && aboveIndex < above.Count
                        && above[aboveIndex].LogicalColumnIndex == cell.LogicalColumnIndex
                        && above[aboveIndex].HasVerticalMerge && above[aboveIndex].ColumnSpan == cell.ColumnSpan;
                    if (!continues) cell.RowSpan = run;
                }
                below = runs;
            }
        }

        private void BuildCellContentSnapshot(WordTableCell cell, WordTableCellInfo snapshot,
            InspectionExpansionContext expansionContext, int depth) {
            foreach (OfficeXmlNode block in WordInlineCollections.FlattenBlocks(cell.CellNode.SelectedChildren(), expandControls: true)) {
                if (!block.IsModelElement()) continue;
                if (block.Is(W, "p")) {
                    snapshot.AddParagraph(BuildParagraphSnapshot(block, expansionContext));
                } else if (block.Is(W, "tbl")) {
                    if (depth >= MaximumReaderTableDepth)
                        throw OfficeInspectionLimit.Exceeded("word", nameof(MaximumReaderTableDepth), MaximumReaderTableDepth);
                    snapshot.AddNestedTable(BuildTableSnapshot(new WordTable(this, block), expansionContext, depth + 1));
                }
            }
        }

        private WordFootnoteInfo? BuildFootnoteSnapshot(WordFootnote? footNote, InspectionExpansionContext expansionContext) {
            expansionContext.CancellationToken.ThrowIfCancellationRequested();
            if (footNote == null) {
                return null;
            }

            string noteKey = "F:" + (footNote.ReferenceId?.ToString() ?? "unknown");
            if (expansionContext.ActiveNoteKeys.Count >= MaximumInspectionNoteDepth
                || !expansionContext.ActiveNoteKeys.Add(noteKey)) {
                return null;
            }

            try {
                var paragraphs = footNote.ContentParagraphs;
                if (paragraphs == null || paragraphs.Count == 0) {
                    return null;
                }

                var snapshot = new WordFootnoteInfo {
                    ReferenceId = footNote.ReferenceId,
                };

                foreach (var paragraphGroup in GroupParagraphs(paragraphs).Where(paragraph =>
                    !paragraph.GetRuns().Any() || paragraph.GetRuns().Any(run => run.Footnote == null))) {
                    snapshot.AddParagraph(BuildParagraphSnapshot(paragraphGroup.ParagraphNode, expansionContext));
                }

                return snapshot.Paragraphs.Count > 0 ? snapshot : null;
            } finally {
                expansionContext.ActiveNoteKeys.Remove(noteKey);
            }
        }

        private WordEndnoteInfo? BuildEndnoteSnapshot(WordEndnote? endnote, InspectionExpansionContext expansionContext) {
            expansionContext.CancellationToken.ThrowIfCancellationRequested();
            if (endnote == null) {
                return null;
            }

            string noteKey = "E:" + (endnote.ReferenceId?.ToString() ?? "unknown");
            if (expansionContext.ActiveNoteKeys.Count >= MaximumInspectionNoteDepth
                || !expansionContext.ActiveNoteKeys.Add(noteKey)) {
                return null;
            }

            try {
                var paragraphs = endnote.ContentParagraphs;
                if (paragraphs == null || paragraphs.Count == 0) {
                    return null;
                }

                var snapshot = new WordEndnoteInfo {
                    ReferenceId = endnote.ReferenceId,
                };

                foreach (var paragraphGroup in GroupParagraphs(paragraphs).Where(paragraph =>
                    !paragraph.GetRuns().Any() || paragraph.GetRuns().Any(run => run.Endnote == null))) {
                    snapshot.AddParagraph(BuildParagraphSnapshot(paragraphGroup.ParagraphNode, expansionContext));
                }

                return snapshot.Paragraphs.Count > 0 ? snapshot : null;
            } finally {
                expansionContext.ActiveNoteKeys.Remove(noteKey);
            }
        }

        private IEnumerable<WordParagraph> GroupParagraphs(IEnumerable<WordParagraph> paragraphParts) {
            OfficeXmlNode currentParagraph = default;

            foreach (var paragraphPart in paragraphParts) {
                if (currentParagraph != paragraphPart.ParagraphNode) {
                    currentParagraph = paragraphPart.ParagraphNode;
                    yield return WordParagraph.Wrap(this, paragraphPart.ParagraphNode);
                }
            }
        }

        private static WordTableCellBorderInfo? BuildBorderSnapshot(
            WordBorderStyle? style,
            string? colorValue,
            OfficeLength? size) {
            if (!style.HasValue && string.IsNullOrWhiteSpace(colorValue) && !size.HasValue) {
                return null;
            }

            return new WordTableCellBorderInfo {
                Style = style,
                Color = Helpers.ParseNativeColor(colorValue),
                Size = size,
            };
        }

        private static WordParagraphBorderInfo? BuildParagraphBorderSnapshot(
            WordBorderStyle? style,
            string? colorValue,
            OfficeLength? size,
            OfficeLength? space) {
            if (!style.HasValue && string.IsNullOrWhiteSpace(colorValue) && !size.HasValue && !space.HasValue) {
                return null;
            }

            return new WordParagraphBorderInfo {
                Style = style,
                Color = Helpers.ParseNativeColor(colorValue),
                Size = size,
                Space = space,
            };
        }

        private static string? ResolveImageContentType(WordImage image) {
            if (image == null) {
                return null;
            }

            var fileName = image.FileName ?? image.FilePath;
            if (string.IsNullOrWhiteSpace(fileName)) {
                return null;
            }

            OfficeIMO.OfficeImageFormat format = OfficeIMO.OfficeImageReader.FromExtension(fileName);
            return format == OfficeIMO.OfficeImageFormat.Unknown
                ? null
                : OfficeIMO.OfficeImageInfo.GetContentType(format);
        }

        private static string? NormalizeInspectionToken(string? value) => string.IsNullOrWhiteSpace(value)
            ? null : char.ToUpperInvariant(value![0]) + value.Substring(1);

        private static OfficeLength? ReadTwipLength(uint? twips) {
            if (!twips.HasValue) {
                return null;
            }

            return OfficeLength.Points(twips.Value / 20D);
        }

        private static OfficeLength? ReadTwipLength(int? twips) {
            if (!twips.HasValue) {
                return null;
            }

            return OfficeLength.Points(twips.Value / 20D);
        }
    }
}
