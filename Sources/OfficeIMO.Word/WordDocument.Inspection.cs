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
        /// so their formatting survives, while other controls stay one run.
        /// </summary>
        internal WordDocumentInfo InspectForConversion() =>
            Inspect(includeImageBytes: true, textStructureOnly: false, forReader: false, CancellationToken.None, WordContentControlExpansion.TextControls);

        /// <summary>Inspects text and metadata without resolving formatting, tab stops, images or statistics.</summary>
        internal WordDocumentInfo InspectTextStructure(CancellationToken cancellationToken = default) =>
            Inspect(includeImageBytes: false, textStructureOnly: true, forReader: false, cancellationToken);

        /// <summary>
        /// Creates the Reader snapshot with authored hierarchy and nested table content.
        /// Text-only structure skips formatting, tab stops, images and statistics.
        /// </summary>
        internal WordDocumentInfo InspectForReader(bool textStructureOnly, CancellationToken cancellationToken) =>
            Inspect(includeImageBytes: !textStructureOnly, textStructureOnly, forReader: true, cancellationToken);

        private WordDocumentInfo Inspect(bool includeImageBytes, bool textStructureOnly, bool forReader, CancellationToken cancellationToken,
            WordContentControlExpansion contentControls = WordContentControlExpansion.None) {
            cancellationToken.ThrowIfCancellationRequested();
            using var bodySections = UseBodySectionSnapshot();
            using var storyScope = WordHeaderFooterResolutionSnapshot.Begin(this, cancellationToken);
            using var visibilityScope = WordComplexFieldRunVisibility.BeginConversionScope();
            using var styleCatalogScope = WordListNumberingResolver.BeginReadOnlyPass(this);
            using var formattingScope = forReader ? WordRunFormatting.BeginConversionScope(cancellationToken) : null;
            var snapshot = new WordDocumentInfo {
                FilePath = string.IsNullOrWhiteSpace(FilePath) ? null : FilePath,
                Title = Properties?.Title,
                Author = Properties?.Creator,
                Subject = Properties?.Subject,
                Keywords = Properties?.Keywords,
            };
            // Statistics walk the whole document several times; the text-structure snapshot stays internal and never reads them.
            if (!textStructureOnly) snapshot.Statistics = new WordDocumentStatisticsInfo(Statistics);
            var expansionContext = new InspectionExpansionContext(BuildParagraphStyleNameLookup(),
                WordDocumentTraversal.BuildResolvedListMarkers(this, cancellationToken)) {
                IncludeImageBytes = includeImageBytes,
                TextStructureOnly = textStructureOnly,
                ContentControls = contentControls,
                ReaderStyles = forReader ? GetStyleDefinitionsRoot() : null,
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
                foreach (OfficeXmlNode block in WordInlineCollections.SectionBlocks(section, this)) {
                    if (!block.IsModelElement()) continue;
                    if (block.Is(W, "p") && !WordSection.IsPureSectionBreakParagraph(block) &&
                        this.ConvertParagraphNodeToWordParagraphs(block, cancellationToken).Count != 0) {
                        var paragraphSnapshot = BuildParagraphSnapshot(WordParagraph.Wrap(this, block), expansionContext);
                        paragraphSnapshot.Order = order++;
                        sectionSnapshot.AddElement(paragraphSnapshot);
                    } else if (block.Is(W, "tbl")) {
                        var tableSnapshot = BuildTableSnapshot(new WordTable(this, block), expansionContext);
                        tableSnapshot.Order = order++;
                        sectionSnapshot.AddElement(tableSnapshot);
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
                TableCount = headerFooter.Tables.Count,
            };

            int order = 0;
            foreach (OfficeXmlNode child in headerFooter.StoryRoot.Children()) {
                if (!child.IsModelElement()) continue;
                if (child.Is(W, "p")) {
                    var paragraph = BuildParagraphSnapshot(WordParagraph.Wrap(this, child), expansionContext);
                    paragraph.Order = order++;
                    snapshot.AddElement(paragraph);
                } else if (child.Is(W, "tbl")) {
                    var table = BuildTableSnapshot(new WordTable(this, child), expansionContext);
                    table.Order = order++;
                    snapshot.AddElement(table);
                }
            }

            return snapshot;
        }

        private WordParagraphInfo BuildParagraphSnapshot(WordParagraph paragraph, InspectionExpansionContext expansionContext) {
            expansionContext.CancellationToken.ThrowIfCancellationRequested();
            var bookmark = paragraph.Bookmark;
            OfficeXmlNode bookmarkStart = paragraph.ParagraphNode.ModelChildren("bookmarkStart").FirstOrDefault();
            bool hasListMarker = expansionContext.ListMarkers.TryGetValue(paragraph, out WordDocumentTraversal.ResolvedListMarker listMarker);
            var snapshot = new WordParagraphInfo {
                Text = string.Concat(paragraph.GetRuns().Select(run => run.Text)),
                StyleId = paragraph.StyleId,
                StyleName = ResolveParagraphStyleName(paragraph, expansionContext.ParagraphStyleNames),
                IsListItem = paragraph.IsListItem,
                IsOrderedList = ResolveOrderedList(paragraph),
                ListLevel = paragraph.ListItemLevel,
                CounterFormat = hasListMarker
                    ? WordDocumentTraversal.EffectiveCounterFormat(listMarker.Info.NumberFormat, listMarker.Info.LegalNumbering)
                    : null,
                CounterPattern = hasListMarker ? listMarker.Info.LevelText : null,
                CounterSeparator = hasListMarker ? listMarker.Info.LevelSuffix : null,
                ListMarker = hasListMarker ? listMarker.Marker : null,
                ListIndex = hasListMarker && listMarker.Info.Ordered ? listMarker.Index : null,
                ListStyleName = expansionContext.ListStyleNameFor(paragraph),
                BookmarkName = bookmark?.Name ?? bookmarkStart.WAttr("name"),
                BookmarkId = bookmark != null
                    ? bookmark.Id
                    : bookmarkStart.WInt32("id"),
            };
            if (expansionContext.ReaderStyles is { } styles
                && ResolveAuthoredParagraphRole(paragraph.ParagraphNode, styles) is ThemeTextRole role
                && role >= ThemeTextRole.Heading1 && role <= ThemeTextRole.Heading9) {
                snapshot.AuthoredHeadingLevel = (int)role;
            }
            if (!expansionContext.TextStructureOnly) {
                // A border view reads the paragraph's live properties, so one view serves all sixteen reads.
                WordParagraphBorders borders = paragraph.Borders;
                snapshot.Alignment = NormalizeInspectionToken(paragraph.ParagraphNode.WChild("pPr").WChild("jc").WVal());
                snapshot.IndentStart = paragraph.IndentationBefore;
                snapshot.IndentEnd = paragraph.IndentationAfter;
                snapshot.IndentFirstLine = ResolveIndentFirstLine(paragraph);
                snapshot.SpaceAbove = paragraph.LineSpacingBefore;
                snapshot.SpaceBelow = paragraph.LineSpacingAfter;
                snapshot.LineSpacing = paragraph.LineSpacing;
                snapshot.LineSpacingValue = paragraph.NativeLineSpacingValue;
                snapshot.LineSpacingRule = paragraph.NativeLineSpacingRule?.ToString()
                    ?? paragraph.ParagraphNode.WChild("pPr").WChild("spacing").WAttr("lineRule");
                snapshot.ShadingFillColor = paragraph.ShadingFillColor;
                snapshot.ShadingPattern = paragraph.ShadingPattern;
                snapshot.LeftBorder = BuildParagraphBorderSnapshot(
                    NormalizeInspectionToken(borders.LeftStyle?.ToString()),
                    borders.LeftColorValue,
                    borders.LeftSize,
                    borders.LeftSpace);
                snapshot.RightBorder = BuildParagraphBorderSnapshot(
                    NormalizeInspectionToken(borders.RightStyle?.ToString()),
                    borders.RightColorValue,
                    borders.RightSize,
                    borders.RightSpace);
                snapshot.TopBorder = BuildParagraphBorderSnapshot(
                    NormalizeInspectionToken(borders.TopStyle?.ToString()),
                    borders.TopColorValue,
                    borders.TopSize,
                    borders.TopSpace);
                snapshot.BottomBorder = BuildParagraphBorderSnapshot(
                    NormalizeInspectionToken(borders.BottomStyle?.ToString()),
                    borders.BottomColorValue,
                    borders.BottomSize,
                    borders.BottomSpace);
                snapshot.IsRightToLeft = paragraph.BiDi;
                snapshot.KeepWithNext = paragraph.KeepWithNext;
                snapshot.KeepLinesTogether = paragraph.KeepLinesTogether;
                snapshot.AvoidWidowAndOrphan = paragraph.AvoidWidowAndOrphan;
                snapshot.PageBreakBefore = paragraph.PageBreakBefore;
            }

            // Walk runs and simple fields together so a field's insertion index uses the
            // same run sequence that is stored in the inspection snapshot.
            int runIndex = 0;
            var fieldVisibility = WordComplexFieldRunVisibility.ForParagraph(paragraph.ParagraphNode);
            OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
            foreach (OfficeXmlNode item in EnumerateInspectionInlineItems(paragraphNode, expansionContext.ContentControls)) {
                OfficeXmlNode containingLink = item.Ancestor(W, "hyperlink");
                if (item.Is(W, "fldSimple")) {
                    bool nestedInUnsupportedContainer = containingLink.Exists;
                    for (OfficeXmlNode parent = item.Parent; !nestedInUnsupportedContainer && parent.Exists && parent != paragraphNode; parent = parent.Parent) {
                        nestedInUnsupportedContainer = parent.NamespaceId == W && parent.LocalName is "customXml" or "sdt";
                    }
                    AddInlineField(item, runIndex, nestedInUnsupportedContainer, containingLink);
                    continue;
                }

                WordParagraph run;
                if (item.Is(W, "r")) {
                    OfficeXmlNode visible = fieldVisibility.GetVisibleRun(item, out IReadOnlyList<OfficeXmlNode>? sourceChildren);
                    if (visible.IsNone) continue;
                    run = WordParagraph.Wrap(this, paragraphNode, item);
                    if (visible != item) run.VisibleRunNode = visible;
                    run.VisibleRunSourceChildren = sourceChildren;
                } else {
                    if (!fieldVisibility.IsVisible) continue;
                    run = WordParagraph.WrapContentControl(this, paragraphNode, item);
                }

                // Read the content control before attaching metadata for the whole enclosing hyperlink.
                string runText = run.Text;
                var nonTextBreaks = run.GetNonTextBreakPositions();
                run.SetInlineHyperlink(containingLink);
                var hyperlink = run.Hyperlink;
                if (expansionContext.TextStructureOnly) {
                    snapshot.AddRun(new WordRunInfo {
                        Text = runText,
                        NonTextBreaks = nonTextBreaks,
                        IsHyperlink = hyperlink != null,
                        HyperlinkUri = hyperlink?.UriText,
                        HyperlinkAnchor = hyperlink?.Anchor,
                        Footnote = BuildFootnoteSnapshot(run.FootNote, expansionContext),
                        Endnote = BuildEndnoteSnapshot(run.EndNote, expansionContext),
                    });
                    runIndex++;
                    continue;
                }

                var images = run.GetPositionedImages().Select(positionedImage =>
                    new WordPositionedImageSnapshot(positionedImage.Offset,
                        BuildInlineImageSnapshot(positionedImage.Image, expansionContext.IncludeImageBytes))).ToArray();
                snapshot.AddRun(new WordRunInfo {
                    Text = runText,
                    NonTextBreaks = nonTextBreaks,
                    Bold = run.Bold,
                    Italic = run.Italic,
                    Underline = run.Underline.HasValue && run.Underline.Value != WordUnderlineStyle.None,
                    UnderlineStyle = run.Underline,
                    Strikethrough = run.Strikethrough || run.DoubleStrikethrough,
                    DoubleStrikethrough = run.DoubleStrikethrough,
                    FontSize = run.FontSize,
                    FontFamily = run.FontFamily,
                    Color = run.Color,
                    HighlightColor = NormalizeInspectionToken(run.Highlight?.ToString()),
                    BackgroundColor = run.BackgroundColor,
                    RunShadingPattern = ReadInspectionShading(hyperlink?.PropertiesNode ?? run.DirectRunPropertiesNode),
                    VerticalTextAlignment = NormalizeInspectionToken(run.VerticalTextAlignment?.ToString()),
                    CapsStyle = expansionContext.CapsStyleFor(run) is WordCapsStyle effectiveCaps
                        && effectiveCaps != WordCapsStyle.None
                            ? effectiveCaps.ToString()
                            : null,
                    IsHyperlink = hyperlink != null,
                    HyperlinkUri = hyperlink?.UriText,
                    HyperlinkAnchor = hyperlink?.Anchor,
                    Footnote = BuildFootnoteSnapshot(run.FootNote, expansionContext),
                    Endnote = BuildEndnoteSnapshot(run.EndNote, expansionContext),
                    InlineImage = images.FirstOrDefault()?.Image,
                    PositionedImages = images,
                });
                runIndex++;
            }

            void AddInlineField(OfficeXmlNode field, int index, bool nestedInUnsupportedContainer, OfficeXmlNode containingLink) {
                WordHyperlink? link = containingLink.Exists ? new WordHyperlink(this, paragraphNode, containingLink) : null;
                OfficeXmlNode[] resultRuns = field.DescendantElements(excludeUnknownContent: true).Where(node => node.Is(W, "r")).ToArray();
                bool hasFormat = resultRuns.Any(resultRun => resultRun.WChild("rPr").Elements().Any(child => !child.Is(W, "noProof")));
                snapshot.AddInlineField(new WordInlineFieldInfo {
                    RunIndex = index,
                    Instruction = field.WAttr("instr") ?? string.Empty,
                    ResultText = WordParagraph.ReadVisibleText(field),
                    IsLocked = field.OnOffAttr(W, "fldLock") ?? false,
                    IsDirty = field.OnOffAttr(W, "dirty") ?? false,
                    HasUnsupportedContainer = nestedInUnsupportedContainer || fieldVisibility.HasOpenField,
                    HyperlinkUri = link?.UriText,
                    HyperlinkAnchor = link?.Anchor,
                    IsHiddenInstructionContent = !fieldVisibility.IsVisible,
                    HasFormattedResult = hasFormat,
                    HasUnsupportedResultContent = hasFormat || field.ModelDescendants("fldSimple").Any() ||
                        field.Elements().Any(child => !child.Is(W, "r")) ||
                        resultRuns.Any(resultRun => resultRun.Elements().Any(child => !child.Is(W, "rPr") && !child.Is(W, "t")))
                });
            }

            if (expansionContext.TextStructureOnly) return snapshot;

            foreach (var tabStop in paragraph.TabStops) {
                snapshot.AddTabStop(new WordTabStopInfo {
                    Alignment = tabStop.Alignment.ToString(),
                    Leader = tabStop.Leader.ToString(),
                    Position = tabStop.Position,
                });
            }

            return snapshot;
        }

        private static IEnumerable<OfficeXmlNode> EnumerateInspectionInlineItems(OfficeXmlNode container, WordContentControlExpansion contentControls) {
            foreach (OfficeXmlNode item in container.Children()) {
                if (item.NamespaceId != W || !item.IsModelElement()) continue;
                switch (item.LocalName) {
                    case "fldSimple": case "r":
                        yield return item;
                        break;
                    case "sdt":
                        if (WordContentControlExpansions.Expands(contentControls, item) ||
                            item.DescendantElements(excludeUnknownContent: true).Any(node => node.NamespaceId == W && node.LocalName is "fldSimple" or "fldChar")) {
                            foreach (OfficeXmlNode nested in EnumerateInspectionInlineItems(item.WChild("sdtContent"), contentControls)) yield return nested;
                        } else {
                            yield return item;
                        }
                        break;
                    case "hyperlink": case "customXml": case "smartTag": case "sdtContent":
                        foreach (OfficeXmlNode nested in EnumerateInspectionInlineItems(item, contentControls)) yield return nested;
                        break;
                }
            }
        }

        private static WordShadingPattern? ReadInspectionShading(OfficeXmlNode properties) {
            string? token = properties.WChild("shd").WVal();
            return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordShadingPattern pattern), pattern, token);
        }

        private static WordInlineImageInfo BuildInlineImageSnapshot(WordImage image, bool includeImageBytes) => new WordInlineImageInfo {
            FilePath = string.IsNullOrWhiteSpace(image.FilePath) ? null : image.FilePath,
            FileName = image.FileName,
            ContentType = ResolveImageContentType(image),
            Bytes = !includeImageBytes || image.IsExternal ? null : image.ToBytes(),
            AltText = image.AltText,
            Title = image.Title,
            Width = image.Width,
            Height = image.Height,
            IsInline = image.WrapText == WordImageTextWrapping.InLineWithText,
            WrapText = image.WrapText?.ToString(),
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

        private static string? ResolveParagraphStyleName(
            WordParagraph paragraph,
            IReadOnlyDictionary<string, string?> paragraphStyleNames) {
            WordParagraphStyles? style = paragraph.Style;
            if (style != WordParagraphStyles.Custom) return style?.ToString();
            string? styleId = paragraph.StyleId;
            if (string.IsNullOrWhiteSpace(styleId)) return style?.ToString();
            return paragraphStyleNames.TryGetValue(styleId!, out string? styleName)
                ? styleName ?? style?.ToString()
                : style?.ToString();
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
                RowCount = rows.Count,
                ColumnCount = rows.Count == 0 ? 0 : rowCells.Max(cells => cells.Count),
                LogicalColumnCount = rows.Count == 0 ? 0 : WordTableXml.DeclaredGridColumnCount(table.TableNode),
                StyleName = table.Style?.ToString(),
                Title = table.Title,
                Description = table.Description,
                RepeatHeaderRow = rows.Count > 0 && table.RepeatAsHeaderRowAtTheTopOfEachPage,
            };

            if (!expansionContext.TextStructureOnly) {
                var gridColumnWidths = table.GridColumnWidth;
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
                        ColumnIndex = columnIndex,
                        LogicalColumnIndex = logicalColumn,
                        HasHorizontalMerge = cell.HasHorizontalMerge,
                        HasVerticalMerge = cell.HasVerticalMerge,
                    };
                    int gridSpan = WordTableXml.GridSpan(cell.CellNode);
                    logicalColumn += gridSpan;
                    snapshot.HasGridSpans |= gridSpan > 1;
                    if (!expansionContext.TextStructureOnly) {
                        cellSnapshot.ColumnSpan = cell.ColumnSpan;
                        cellSnapshot.RowSpan = cell.RowSpan;
                        cellSnapshot.ShadingFillColor = cell.ShadingFillColor;
                        cellSnapshot.LeftBorder = BuildBorderSnapshot(
                            NormalizeInspectionToken(cell.Borders.LeftStyle?.ToString()),
                            cell.Borders.LeftColorValue,
                            cell.Borders.LeftSize);
                        cellSnapshot.RightBorder = BuildBorderSnapshot(
                            NormalizeInspectionToken(cell.Borders.RightStyle?.ToString()),
                            cell.Borders.RightColorValue,
                            cell.Borders.RightSize);
                        cellSnapshot.TopBorder = BuildBorderSnapshot(
                            NormalizeInspectionToken(cell.Borders.TopStyle?.ToString()),
                            cell.Borders.TopColorValue,
                            cell.Borders.TopSize);
                        cellSnapshot.BottomBorder = BuildBorderSnapshot(
                            NormalizeInspectionToken(cell.Borders.BottomStyle?.ToString()),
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

            return snapshot;
        }

        private void BuildCellContentSnapshot(WordTableCell cell, WordTableCellInfo snapshot,
            InspectionExpansionContext expansionContext, int depth) {
            if (!expansionContext.ReaderStyles.HasValue) {
                foreach (WordParagraph paragraph in GroupParagraphs(cell.Paragraphs))
                    snapshot.AddParagraph(BuildParagraphSnapshot(paragraph, expansionContext));
                return;
            }

            OfficeXmlNode previous = default;
            foreach (WordElement element in cell.Elements) {
                if (element is WordParagraph paragraph && paragraph.ParagraphNode != previous) {
                    previous = paragraph.ParagraphNode;
                    snapshot.AddParagraph(BuildParagraphSnapshot(WordParagraph.Wrap(this, previous), expansionContext));
                } else if (element is WordTable nested) {
                    if (depth >= MaximumReaderTableDepth)
                        throw OfficeInspectionLimit.Exceeded("word", nameof(MaximumReaderTableDepth), MaximumReaderTableDepth);
                    snapshot.AddNestedTable(BuildTableSnapshot(nested, expansionContext, depth + 1));
                }
            }
        }

        private WordFootnoteInfo? BuildFootnoteSnapshot(WordFootNote? footNote, InspectionExpansionContext expansionContext) {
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
                var paragraphs = footNote.Paragraphs;
                if (paragraphs == null || paragraphs.Count == 0) {
                    return null;
                }

                var snapshot = new WordFootnoteInfo {
                    ReferenceId = footNote.ReferenceId,
                };

                foreach (var paragraphGroup in GroupParagraphs(paragraphs).Where(paragraph =>
                    !paragraph.GetRuns().Any() || paragraph.GetRuns().Any(run => run.FootNote == null))) {
                    snapshot.AddParagraph(BuildParagraphSnapshot(paragraphGroup, expansionContext));
                }

                return snapshot.Paragraphs.Count > 0 ? snapshot : null;
            } finally {
                expansionContext.ActiveNoteKeys.Remove(noteKey);
            }
        }

        private WordEndnoteInfo? BuildEndnoteSnapshot(WordEndNote? endnote, InspectionExpansionContext expansionContext) {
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
                var paragraphs = endnote.Paragraphs;
                if (paragraphs == null || paragraphs.Count == 0) {
                    return null;
                }

                var snapshot = new WordEndnoteInfo {
                    ReferenceId = endnote.ReferenceId,
                };

                foreach (var paragraphGroup in GroupParagraphs(paragraphs).Where(paragraph =>
                    !paragraph.GetRuns().Any() || paragraph.GetRuns().Any(run => run.EndNote == null))) {
                    snapshot.AddParagraph(BuildParagraphSnapshot(paragraphGroup, expansionContext));
                }

                return snapshot.Paragraphs.Count > 0 ? snapshot : null;
            } finally {
                expansionContext.ActiveNoteKeys.Remove(noteKey);
            }
        }

        private static OfficeLength? ResolveIndentFirstLine(WordParagraph paragraph) {
            if (paragraph.IndentationFirstLine.HasValue) {
                return paragraph.IndentationFirstLine.Value;
            }

            if (paragraph.IndentationHanging.HasValue) {
                return OfficeLength.Zero - paragraph.IndentationHanging.Value;
            }

            return null;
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
            string? style,
            string? colorValue,
            OfficeLength? size) {
            if (string.IsNullOrWhiteSpace(style) && string.IsNullOrWhiteSpace(colorValue) && !size.HasValue) {
                return null;
            }

            return new WordTableCellBorderInfo {
                Style = style,
                Color = Helpers.ParseNativeColor(colorValue),
                Size = size,
            };
        }

        private static WordParagraphBorderInfo? BuildParagraphBorderSnapshot(
            string? style,
            string? colorValue,
            OfficeLength? size,
            OfficeLength? space) {
            if (string.IsNullOrWhiteSpace(style) && string.IsNullOrWhiteSpace(colorValue) && !size.HasValue && !space.HasValue) {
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

            OfficeIMO.Drawing.OfficeImageFormat format = OfficeIMO.Drawing.OfficeImageReader.FromExtension(fileName);
            return format == OfficeIMO.Drawing.OfficeImageFormat.Unknown
                ? null
                : OfficeIMO.Drawing.OfficeImageInfo.GetMimeType(format);
        }

        private static bool? ResolveOrderedList(WordParagraph paragraph) {
            if (paragraph == null || !paragraph.IsListItem) {
                return null;
            }

            return WordDocumentTraversal.GetListInfo(paragraph)?.Ordered;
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
