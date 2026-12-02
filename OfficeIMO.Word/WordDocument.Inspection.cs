using OfficeIMO.OpenXml.Internal;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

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
        /// Creates the Reader snapshot with authored hierarchy and nested table content.
        /// Text-only structure skips formatting, tab stops, images and statistics.
        /// </summary>
        internal WordDocumentInfo InspectForReader(bool textStructureOnly, CancellationToken cancellationToken) =>
            Inspect(includeImageBytes: !textStructureOnly, textStructureOnly, forReader: true, cancellationToken);

        private WordDocumentInfo Inspect(bool includeImageBytes, bool textStructureOnly, bool forReader, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            using var storyScope = WordHeaderFooterResolutionSnapshot.Begin(this, cancellationToken);
            using var visibilityScope = WordComplexFieldRunVisibility.BeginConversionScope();
            using var styleCatalogScope = WordListNumberingResolver.BeginReadOnlyPass(this);
            var expansionContext = new InspectionExpansionContext(BuildParagraphStyleNameLookup(),
                WordDocumentTraversal.BuildResolvedListMarkers(this)) {
                IncludeImageBytes = includeImageBytes,
                TextStructureOnly = textStructureOnly,
                ReaderStyleCatalog = forReader ? WordStyleCatalog.ForLoaded(_wordprocessingDocument.MainDocumentPart?.StyleDefinitionsPart?.Styles) : null,
                CancellationToken = cancellationToken
            };
            var snapshot = new WordDocumentInfo {
                FilePath = string.IsNullOrWhiteSpace(FilePath) ? null : FilePath,
                Title = Properties?.Title,
                Author = Properties?.Creator,
                Subject = Properties?.Subject,
                Keywords = Properties?.Keywords,
            };
            // Statistics walk the whole document several times; the text-structure snapshot stays internal and never reads them.
            if (!textStructureOnly) snapshot.Statistics = new WordDocumentStatisticsInfo(Statistics);

            for (int sectionIndex = 0; sectionIndex < Sections.Count; sectionIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                var section = Sections[sectionIndex];
                var sectionSnapshot = new WordSectionInfo {
                    Index = sectionIndex,
                    SectionBreakType = ResolveSectionBreakType(section, sectionIndex),
                    Orientation = NormalizeOpenXmlEnumValue(section._sectionProperties?.GetFirstChild<PageSize>()?.Orient) ?? section.PageSetup.Orientation.ToString(),
                    PageWidth = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageSize>()?.Width?.Value),
                    PageHeight = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageSize>()?.Height?.Value),
                    MarginTop = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageMargin>()?.Top?.Value),
                    MarginBottom = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageMargin>()?.Bottom?.Value),
                    MarginLeft = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageMargin>()?.Left?.Value),
                    MarginRight = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageMargin>()?.Right?.Value),
                    HeaderMargin = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageMargin>()?.Header?.Value),
                    FooterMargin = ReadTwipLength(section._sectionProperties?.GetFirstChild<PageMargin>()?.Footer?.Value),
                    ColumnCount = section.ColumnCount,
                    ColumnSpacing = section.ColumnsSpace,
                    HasColumnSeparator = section._sectionProperties?.GetFirstChild<Columns>()?.Separator?.Value ?? false,
                    PageNumberStart = section._sectionProperties?.GetFirstChild<PageNumberType>()?.Start?.Value,
                    HeaderCount = CountHeaderParts(section.Headers),
                    FooterCount = CountFooterParts(section.Footers),
                    DifferentFirstPage = section.PageSetup.DifferentFirstPage,
                    DifferentOddAndEvenPages = section.PageSetup.DifferentOddAndEvenPages,
                    DocumentOddEvenSettingEnabled = section.DocumentOddEvenSettingEnabled,
                    HasExplicitDefaultHeader = section._sectionProperties?.Elements<HeaderReference>()
                        .Any(reference => reference.Type?.Value == HeaderFooterValues.Default) == true,
                    HasExplicitDefaultFooter = section._sectionProperties?.Elements<FooterReference>()
                        .Any(reference => reference.Type?.Value == HeaderFooterValues.Default) == true,
                    HasExplicitFirstHeader = section._sectionProperties?.Elements<HeaderReference>()
                        .Any(reference => reference.Type?.Value == HeaderFooterValues.First) == true,
                    HasExplicitFirstFooter = section._sectionProperties?.Elements<FooterReference>()
                        .Any(reference => reference.Type?.Value == HeaderFooterValues.First) == true,
                    HasExplicitEvenHeader = section._sectionProperties?.Elements<HeaderReference>()
                        .Any(reference => reference.Type?.Value == HeaderFooterValues.Even) == true,
                    HasExplicitEvenFooter = section._sectionProperties?.Elements<FooterReference>()
                        .Any(reference => reference.Type?.Value == HeaderFooterValues.Even) == true,
                    DefaultHeader = BuildHeaderFooterSnapshot(section.Headers?.Default, "header", "default", expansionContext),
                    DefaultFooter = BuildHeaderFooterSnapshot(section.Footers?.Default, "footer", "default", expansionContext),
                    FirstHeader = BuildHeaderFooterSnapshot(section.Headers?.First, "header", "first", expansionContext),
                    FirstFooter = BuildHeaderFooterSnapshot(section.Footers?.First, "footer", "first", expansionContext),
                    EvenHeader = BuildHeaderFooterSnapshot(section.ResolveEvenHeader(), "header", "even", expansionContext),
                    EvenFooter = BuildHeaderFooterSnapshot(section.ResolveEvenFooter(), "footer", "even", expansionContext),
                };

                int order = 0;
                var elements = section.Elements;
                for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
                    var element = elements[elementIndex];
                    if (element is WordParagraph paragraphPart) {
                        while (elementIndex + 1 < elements.Count
                               && elements[elementIndex + 1] is WordParagraph nextParagraph
                               && ReferenceEquals(nextParagraph._paragraph, paragraphPart._paragraph)) {
                            elementIndex++;
                        }

                        var paragraphSnapshot = BuildParagraphSnapshot(new WordParagraph(this, paragraphPart._paragraph), expansionContext);
                        paragraphSnapshot.Order = order++;
                        sectionSnapshot.AddElement(paragraphSnapshot);
                    } else if (element is WordTable table) {
                        var tableSnapshot = BuildTableSnapshot(table, expansionContext);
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

            var sectionType = section._sectionProperties?.GetFirstChild<SectionType>()?.Val;
            var normalizedType = NormalizeOpenXmlEnumValue(sectionType);
            return string.IsNullOrWhiteSpace(normalizedType) ? "NextPage" : normalizedType;
        }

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
            foreach (var child in EnumerateHeaderFooterBlocks(headerFooter)) {
                switch (child) {
                    case Paragraph paragraph:
                        var paragraphSnapshot = BuildParagraphSnapshot(new WordParagraph(this, paragraph), expansionContext);
                        paragraphSnapshot.Order = order++;
                        snapshot.AddElement(paragraphSnapshot);
                        break;
                    case Table table:
                        var tableSnapshot = BuildTableSnapshot(new WordTable(this, table), expansionContext);
                        tableSnapshot.Order = order++;
                        snapshot.AddElement(tableSnapshot);
                        break;
                }
            }

            return snapshot;
        }

        private WordParagraphInfo BuildParagraphSnapshot(WordParagraph paragraph, InspectionExpansionContext expansionContext) {
            expansionContext.CancellationToken.ThrowIfCancellationRequested();
            var bookmark = paragraph.Bookmark;
            var bookmarkStart = paragraph._paragraph.ChildElements.OfType<BookmarkStart>().FirstOrDefault();
            bool hasListMarker = expansionContext.ListMarkers.TryGetValue(paragraph, out WordDocumentTraversal.ResolvedListMarker listMarker);
            var snapshot = new WordParagraphInfo {
                Text = string.Concat(paragraph.GetRuns().Select(run => run.Text)),
                StyleId = paragraph.StyleId,
                StyleName = ResolveParagraphStyleName(paragraph, expansionContext.ParagraphStyleNames),
                IsListItem = paragraph.IsListItem,
                IsOrderedList = ResolveOrderedList(paragraph),
                ListLevel = paragraph.ListItemLevel,
                ListMarker = hasListMarker ? listMarker.Marker : null,
                ListIndex = hasListMarker && listMarker.Info.Ordered ? listMarker.Index : null,
                ListStyleName = expansionContext.ListStyleNameFor(paragraph),
                BookmarkName = bookmark?.Name ?? bookmarkStart?.Name,
                BookmarkId = bookmark != null
                    ? bookmark.Id
                    : int.TryParse(bookmarkStart?.Id?.Value, out var bookmarkId) ? bookmarkId : null,
            };
            if (expansionContext.ReaderStyleCatalog is { } catalog
                && ResolveAuthoredParagraphRole(paragraph._paragraph, catalog) is ThemeTextRole role
                && role >= ThemeTextRole.Heading1 && role <= ThemeTextRole.Heading9) {
                snapshot.AuthoredHeadingLevel = (int)role;
            }
            if (!expansionContext.TextStructureOnly) {
                // A border view reads the paragraph's live properties, so one view serves all sixteen reads.
                WordParagraphBorders borders = paragraph.Borders;
                snapshot.Alignment = NormalizeOpenXmlEnumValue(paragraph._paragraphProperties?.Justification?.Val);
                snapshot.IndentStart = paragraph.IndentationBefore;
                snapshot.IndentEnd = paragraph.IndentationAfter;
                snapshot.IndentFirstLine = ResolveIndentFirstLine(paragraph);
                snapshot.SpaceAbove = paragraph.LineSpacingBefore;
                snapshot.SpaceBelow = paragraph.LineSpacingAfter;
                snapshot.LineSpacing = paragraph.LineSpacing;
                snapshot.LineSpacingValue = paragraph.NativeLineSpacingValue;
                snapshot.LineSpacingRule = paragraph.NativeLineSpacingRule?.ToString()
                    ?? paragraph._paragraph.ParagraphProperties?.SpacingBetweenLines?.LineRule?.InnerText;
                snapshot.ShadingFillColor = paragraph.ShadingFillColor;
                snapshot.ShadingPattern = paragraph.ShadingPattern;
                snapshot.LeftBorder = BuildParagraphBorderSnapshot(
                    NormalizeOpenXmlEnumValue(borders.LeftStyle),
                    borders.LeftColorValue,
                    borders.LeftSize,
                    borders.LeftSpace);
                snapshot.RightBorder = BuildParagraphBorderSnapshot(
                    NormalizeOpenXmlEnumValue(borders.RightStyle),
                    borders.RightColorValue,
                    borders.RightSize,
                    borders.RightSpace);
                snapshot.TopBorder = BuildParagraphBorderSnapshot(
                    NormalizeOpenXmlEnumValue(borders.TopStyle),
                    borders.TopColorValue,
                    borders.TopSize,
                    borders.TopSpace);
                snapshot.BottomBorder = BuildParagraphBorderSnapshot(
                    NormalizeOpenXmlEnumValue(borders.BottomStyle),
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
            foreach (OpenXmlElement item in EnumerateInspectionInlineItems(paragraph._paragraph)) {
                if (item is SimpleField field) {
                    Hyperlink? containingLink = field.Ancestors<Hyperlink>().FirstOrDefault();
                    bool nestedInUnsupportedContainer = field.Ancestors().Any(ancestor =>
                        ancestor is Hyperlink or CustomXmlRun or SdtRun);
                    AddInlineField(field, runIndex, nestedInUnsupportedContainer, containingLink);
                    continue;
                }

                IReadOnlyList<OfficeXmlNode>? sourceChildren = null;
                Run? visibleRun = item is Run sourceRun
                    ? fieldVisibility.GetVisibleRun(OfficeXmlNode.FromSdk(sourceRun), out sourceChildren).SdkElement as Run : null;
                IReadOnlyList<OpenXmlElement>? visibleSourceChildren = sourceChildren?.Select(node => (OpenXmlElement)node.SdkElement!).ToArray();
                if (item is Run && visibleRun == null) continue;
                if (item is SdtRun && !fieldVisibility.IsVisible) continue;
                var run = visibleRun != null
                    ? new WordParagraph(this, paragraph._paragraph, (Run)item) {
                        VisibleRunNode = ReferenceEquals(visibleRun, item) ? default : OfficeXmlNode.FromSdk(visibleRun),
                        VisibleRunSourceChildren = visibleSourceChildren?.Select(OfficeXmlNode.FromSdk).ToArray()
                    }
                    : new WordParagraph(this, paragraph._paragraph, (SdtRun)item);
                // Read the content control itself before attaching hyperlink metadata;
                // WordParagraph.Text otherwise reads the entire enclosing hyperlink.
                string runText = run.Text;
                var nonTextBreaks = run.GetNonTextBreakPositions();
                run._hyperlink = item.Ancestors<Hyperlink>().FirstOrDefault();
                var hyperlink = run.Hyperlink;
                if (expansionContext.TextStructureOnly) {
                    snapshot.AddRun(new WordRunInfo {
                        Text = runText,
                        NonTextBreaks = nonTextBreaks,
                        IsHyperlink = hyperlink != null,
                        HyperlinkUri = hyperlink?.Uri?.ToString(),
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
                    HighlightColor = NormalizeOpenXmlEnumValue(run.Highlight),
                    BackgroundColor = run.BackgroundColor,
                    RunShadingPattern = ((run.IsHyperLink ? run.Hyperlink?._runProperties : run._runProperties)
                        ?.Shading?.Val?.Value).ToOfficeEnum(),
                    VerticalTextAlignment = NormalizeOpenXmlEnumValue(run.VerticalTextAlignment),
                    CapsStyle = expansionContext.CapsStyleFor(run) is WordCapsStyle effectiveCaps
                        && effectiveCaps != WordCapsStyle.None
                            ? effectiveCaps.ToString()
                            : null,
                    IsHyperlink = hyperlink != null,
                    HyperlinkUri = hyperlink?.Uri?.ToString(),
                    HyperlinkAnchor = hyperlink?.Anchor,
                    Footnote = BuildFootnoteSnapshot(run.FootNote, expansionContext),
                    Endnote = BuildEndnoteSnapshot(run.EndNote, expansionContext),
                    InlineImage = images.FirstOrDefault()?.Image,
                    PositionedImages = images,
                });
                runIndex++;
            }

            void AddInlineField(SimpleField field, int index, bool nestedInHyperlink, Hyperlink? containingLink = null) {
                WordHyperLink? link = containingLink == null ? null
                    : new WordHyperLink(paragraph._document, paragraph._paragraph, containingLink);
                snapshot.AddInlineField(new WordInlineFieldInfo {
                    RunIndex = index,
                    Instruction = field.Instruction?.Value ?? string.Empty,
                    ResultText = WordParagraph.ReadVisibleText(OfficeXmlNode.FromSdk(field)),
                    IsLocked = field.FieldLock?.Value ?? false,
                    IsDirty = field.Dirty?.Value ?? false,
                    HasUnsupportedContainer = nestedInHyperlink || fieldVisibility.HasOpenField,
                    HyperlinkUri = link?.Uri?.ToString(),
                    HyperlinkAnchor = link?.Anchor,
                    IsHiddenInstructionContent = !fieldVisibility.IsVisible,
                    HasFormattedResult = field.Descendants<Run>().Any(resultRun =>
                        resultRun.RunProperties?.ChildElements.Any(child => child is not NoProof) == true),
                    HasUnsupportedResultContent = field.Descendants<SimpleField>().Any() ||
                        field.ChildElements.Any(child => child is not Run) ||
                        field.Descendants<Run>().Any(resultRun => resultRun.ChildElements.Any(child =>
                            child is not RunProperties and not Text) ||
                            resultRun.RunProperties?.ChildElements.Any(child => child is not NoProof) == true)
                });
            }

            if (expansionContext.TextStructureOnly) return snapshot;

            foreach (var tabStop in paragraph.TabStops) {
                snapshot.AddTabStop(new WordTabStopInfo {
                    Alignment = NormalizeOpenXmlEnumValue(tabStop.Alignment),
                    Leader = NormalizeOpenXmlEnumValue(tabStop.Leader),
                    Position = tabStop.Position,
                });
            }

            return snapshot;
        }

        private static IEnumerable<OpenXmlElement> EnumerateInspectionInlineItems(OpenXmlCompositeElement container) {
            foreach (OpenXmlElement item in container.ChildElements) {
                if (item is SimpleField or Run) {
                    yield return item;
                } else if (item is SdtRun contentControl) {
                    if (contentControl.Descendants<SimpleField>().Any() ||
                        contentControl.Descendants<FieldChar>().Any()) {
                        foreach (OpenXmlElement nested in EnumerateInspectionInlineItems(contentControl))
                            yield return nested;
                    } else {
                        yield return contentControl;
                    }
                } else if (item is Hyperlink or CustomXmlRun or SdtContentRun) {
                    foreach (OpenXmlElement nested in EnumerateInspectionInlineItems((OpenXmlCompositeElement)item))
                        yield return nested;
                }
            }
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
            foreach (WordStyleDefinitionsReader.StyleDefinition candidate in WordStyleCatalog.For(this).Definitions) {
                string? styleId = candidate.StyleId;
                if (!string.IsNullOrWhiteSpace(styleId) && !lookup.ContainsKey(styleId!)) {
                    lookup.Add(styleId!, candidate.Name);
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
            List<WordTableRow> rows = table.Rows;
            var rowCells = new List<List<WordTableCell>>(rows.Count);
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
                List<WordTableCell> cells = rowCells[rowIndex];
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
                            NormalizeOpenXmlEnumValue(cell.Borders.LeftStyle),
                            cell.Borders.LeftColorValue,
                            cell.Borders.LeftSize);
                        cellSnapshot.RightBorder = BuildBorderSnapshot(
                            NormalizeOpenXmlEnumValue(cell.Borders.RightStyle),
                            cell.Borders.RightColorValue,
                            cell.Borders.RightSize);
                        cellSnapshot.TopBorder = BuildBorderSnapshot(
                            NormalizeOpenXmlEnumValue(cell.Borders.TopStyle),
                            cell.Borders.TopColorValue,
                            cell.Borders.TopSize);
                        cellSnapshot.BottomBorder = BuildBorderSnapshot(
                            NormalizeOpenXmlEnumValue(cell.Borders.BottomStyle),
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
            if (expansionContext.ReaderStyleCatalog == null) {
                foreach (WordParagraph paragraph in GroupParagraphs(cell.Paragraphs))
                    snapshot.AddParagraph(BuildParagraphSnapshot(paragraph, expansionContext));
                return;
            }

            Paragraph? previous = null;
            foreach (WordElement element in cell.Elements) {
                if (element is WordParagraph paragraph && !ReferenceEquals(paragraph._paragraph, previous)) {
                    previous = paragraph._paragraph;
                    snapshot.AddParagraph(BuildParagraphSnapshot(new WordParagraph(this, previous), expansionContext));
                } else if (element is WordTable nested) {
                    if (depth >= MaximumReaderTableDepth)
                        throw new OfficeInspectionResourceLimitException("word", nameof(MaximumReaderTableDepth), MaximumReaderTableDepth);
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
            Paragraph? currentParagraph = null;

            foreach (var paragraphPart in paragraphParts) {
                if (!ReferenceEquals(currentParagraph, paragraphPart._paragraph)) {
                    currentParagraph = paragraphPart._paragraph;
                    yield return new WordParagraph(this, paragraphPart._paragraph);
                }
            }
        }

        private IEnumerable<OpenXmlElement> EnumerateHeaderFooterBlocks(WordHeaderFooter headerFooter) {
            if (headerFooter._header != null) {
                foreach (var child in headerFooter._header.ChildElements) {
                    if (child is Paragraph || child is Table) {
                        yield return child;
                    }
                }

                yield break;
            }

            if (headerFooter._footer != null) {
                foreach (var child in headerFooter._footer.ChildElements) {
                    if (child is Paragraph || child is Table) {
                        yield return child;
                    }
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

        private static string? NormalizeOpenXmlEnumValue(object? value) {
            if (value == null) {
                return null;
            }

            if (value is IEnumValue enumValue && !string.IsNullOrWhiteSpace(enumValue.Value)) {
                string normalizedEnumValue = enumValue.Value;
                return char.ToUpperInvariant(normalizedEnumValue[0]) + normalizedEnumValue.Substring(1);
            }

            string? innerText = (value as OpenXmlSimpleType)?.InnerText;
            if (!string.IsNullOrWhiteSpace(innerText)) {
                string normalizedInnerText = innerText!;
                return char.ToUpperInvariant(normalizedInnerText[0]) + normalizedInnerText.Substring(1);
            }

            var text = value.ToString();
            if (string.IsNullOrWhiteSpace(text)) {
                return null;
            }

            if (text!.IndexOf("{", StringComparison.Ordinal) >= 0) {
                return text;
            }

            return char.ToUpperInvariant(text[0]) + text.Substring(1);
        }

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
