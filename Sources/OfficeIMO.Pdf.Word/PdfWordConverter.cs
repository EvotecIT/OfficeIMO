using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        private const string ConverterName = "OfficeIMO.Pdf.Word";
        private const double DefaultEditableTableFontSizePoints = 11D;
        private const double MinimumEditableFontSizePoints = 0.5D;
        private const double MaximumEditableFontSizePoints = 4000D;

        public static WordDocument Convert(PdfCore.PdfDocumentReadResult source, PdfWordExportOptions? options) {
            ArgumentNullException.ThrowIfNull(source);

            PdfWordExportOptions readOptions = options ?? new PdfWordExportOptions();
            readOptions.CancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalContentProjection.RequireComplete(source, readOptions.CancellationToken);
            WordDocument document = WordDocument.Create();
            try {
                ImportInto(source, document, readOptions);
                return document;
            } catch {
                document.Dispose();
                throw;
            }
        }

        public static void ImportInto(PdfCore.PdfDocumentReadResult source, WordDocument target, PdfWordExportOptions options) {
            ArgumentNullException.ThrowIfNull(source);

            ArgumentNullException.ThrowIfNull(target);

            ArgumentNullException.ThrowIfNull(options);

            if (options.IncludeMetadata) {
                CopyMetadata(source.Properties, target);
            }
            ReportDocumentReconstructionBoundaries(source, options);

            bool emittedContent = false;
            var sourceLists = new SourceListNumbering(target);
            ImportNavigationMap navigation = BuildNavigationMap(source, options);
            var imageOverlapBudget = new ImageOverlapBudget(options);
            var runningStories = new RunningStories(source, options, navigation);
            var pageItems = new List<ImportItem>[source.Pages.Count];
            for (int pageIndex = 0; pageIndex < source.Pages.Count; pageIndex++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfLogicalPage page = source.Pages[pageIndex];
                ReportPageReconstructionBoundaries(page, options, runningStories[pageIndex]?.ArtifactSpanCount ?? 0);
                List<ImportItem> pageImportItems = BuildImportItems(page, options, navigation, runningStories[pageIndex]);
                pageImportItems.Sort(CompareImportItems);
                MoveSideLabels(pageImportItems);
                JoinContinuedParagraphs(pageImportItems, page.Analysis.LineBreakWords);
                pageItems[pageIndex] = pageImportItems;
            }
            if (options.ImportParagraphs) PlaceFootnotes(source, pageItems, options);
            var pageRegions = new List<ColumnRegion>?[source.Pages.Count];
            if (options.PreservePageBreaks && options.PreserveSourcePageSize && options.ReadingOrder == PdfWordReadingOrder.Logical) {
                for (int pageIndex = 0; pageIndex < source.Pages.Count; pageIndex++) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    PdfCore.PdfLogicalPage page = source.Pages[pageIndex];
                    if (!TryGetEditablePageSizeTwips(page, out _, out _)) continue;
                    MoveItemsAcrossColumns(page, pageItems[pageIndex]);
                    pageRegions[pageIndex] = FindColumnRegions(page, pageItems[pageIndex]);
                    JoinParagraphsAcrossColumns(pageItems[pageIndex], pageRegions[pageIndex]!, page.Analysis.LineBreakWords);
                }
            }
            for (int pageIndex = 0; pageIndex < source.Pages.Count; pageIndex++) FindCenteredText(source.Pages[pageIndex], pageItems[pageIndex], pageRegions[pageIndex]);
            navigation = PlaceNavigationAnchors(source, pageItems, navigation);

            for (int pageIndex = 0; pageIndex < source.Pages.Count; pageIndex++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfLogicalPage page = source.Pages[pageIndex];
                List<ImportItem> items = pageItems[pageIndex];
                var imageContext = new ImageImportContext(page, imageOverlapBudget);
                bool hasNavigationAnchor = navigation.HasAnchorsForPage(page.PageNumber);
                // A page that prints only a header or footer keeps its place, so the page numbers stay right.
                bool keepEmptyPage = options.IncludeEmptyPages || runningStories[pageIndex] != null;
                bool hasPageOutputCandidate = items.Count > 0 || keepEmptyPage || hasNavigationAnchor;
                WordParagraph? provisionalPageBreak = null;
                WordSection? provisionalSection = null;
                bool sourcePageSizeApplied = false;
                if (emittedContent && options.PreservePageBreaks && hasPageOutputCandidate) {
                    if (options.PreserveSourcePageSize) {
                        provisionalSection = target.AddSection(WordSectionBreakType.NextPage);
                        sourcePageSizeApplied = ConfigureEditablePageSection(provisionalSection, page, options);
                    } else {
                        provisionalPageBreak = target.AddPageBreak();
                    }
                } else if (!emittedContent && options.PreserveSourcePageSize && hasPageOutputCandidate) {
                    sourcePageSizeApplied = ConfigureEditablePageSection(target.Sections[0], page, options);
                }
                double typographyScale = GetEditableTypographyScale(page, sourcePageSizeApplied);
                bool singleSpaced = sourcePageSizeApplied && IsSingleSpaced(items);
                List<ColumnRegion>? regions = sourcePageSizeApplied ? pageRegions[pageIndex] : null;
                if (sourcePageSizeApplied) ApplyColumns(target.Sections[target.Sections.Count - 1], regions?[0]);
                int nextRegion = 1;
                var pageSections = new List<WordSection> { provisionalSection ?? target.Sections[0] };

                bool pageEmitted = AddNavigationBookmarks(target, page, navigation);

                if (items.Count == 0) {
                    if (keepEmptyPage) {
                        target.AddParagraph();
                        pageEmitted = true;
                    }

                    if (!pageEmitted) {
                        provisionalPageBreak?.Remove();
                        provisionalSection?.Remove();
                    } else {
                        runningStories.Write(pageSections, pageIndex, sourcePageSizeApplied, options, navigation, typographyScale);
                    }
                    emittedContent |= pageEmitted;
                    continue;
                }

                WordParagraph? formRowParagraph = null;
                double formRowY = 0D;
                bool previousWasTable = false, headingGoesOn = false;
                for (int itemIndex = 0; itemIndex < items.Count; itemIndex++) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    ImportItem item = items[itemIndex];
                    if (regions != null && nextRegion < regions.Count && ReferenceEquals(regions[nextRegion].First, item)) {
                        WordSection columnSection = target.AddSection(WordSectionBreakType.Continuous);
                        ApplyColumns(columnSection, regions[nextRegion++]);
                        pageSections.Add(columnSection);
                        formRowParagraph = null;
                        previousWasTable = false;
                        sourceLists.End();
                    }
                    bool startsColumn = regions?[nextRegion - 1].ColumnBreaks.Contains(item) == true;
                    if (startsColumn && item.Lines.Count == 0 && item.Kind != ImportItemKind.ListItem) {
                        WordParagraph start = target.AddParagraph();
                        ApplyCompactSpacing(start);
                        BreakColumnBefore(start);
                        startsColumn = false;
                    }
                    bool itemEmitted = true;
                    WordParagraph? emittedParagraph = null;
                    switch (item.Kind) {
                        case ImportItemKind.Heading:
                            emittedParagraph = AddHeading(target, item, options, navigation, typographyScale);
                            break;
                        case ImportItemKind.Paragraph:
                            emittedParagraph = AddParagraph(target, item, options, navigation, typographyScale);
                            break;
                        case ImportItemKind.TextBlock:
                            emittedParagraph = AddTextBlock(target, item, options, navigation, typographyScale);
                            break;
                        case ImportItemKind.ListItem:
                            emittedParagraph = AddListItem(item, sourceLists, options, navigation, typographyScale);
                            break;
                        case ImportItemKind.Table:
                            // Word joins adjacent tables into one grid; a small empty paragraph keeps them apart.
                            if (previousWasTable) AddTableSeparator(target);
                            AddTable(target, item, page.Analysis.LineBreakWords, options, navigation, typographyScale);
                            break;
                        case ImportItemKind.Image:
                            itemEmitted = AddImage(target, page, item, sourcePageSizeApplied, options, navigation, imageContext);
                            // A picture that Word can't show leaves its link as text.
                            if (item.Link != null && !item.IsPictureLinked) {
                                // The target's internal name is no text for a reader.
                                if (item.Link.IsInternalDestinationLink && string.IsNullOrWhiteSpace(item.Link.Contents)) {
                                    ReportUncoveredInternalLink(item.Link, options);
                                } else {
                                    AddStandaloneLink(target, item.Link, item.LinkText, options, navigation);
                                    itemEmitted = true;
                                }
                            }
                            break;
                        case ImportItemKind.FormWidget:
                            PdfCore.PdfLogicalFormWidget widget = item.FormWidget!;
                            bool sameRow = formRowParagraph != null && Math.Abs(formRowY - widget.Y2) <= Math.Max(4D, widget.Height * 0.5D);
                            WordParagraph? widgetParagraph = AddFormWidget(target, widget, options, sameRow ? formRowParagraph : null);
                            itemEmitted = widgetParagraph != null;
                            if (widgetParagraph != null) {
                                formRowParagraph = widgetParagraph;
                                formRowY = widget.Y2;
                            }
                            break;
                        case ImportItemKind.Figure:
                            itemEmitted = AddVectorFigure(target, page, item.Figure!, options);
                            break;
                        case ImportItemKind.Link:
                            emittedParagraph = AddStandaloneLink(target, item.Link!, item.LinkText, options, navigation);
                            break;
                    }
                    if (emittedParagraph != null) {
                        if (item.IsCentered) emittedParagraph.Alignment = OfficeAlignment.Center;
                        // The document's default lines are looser and would push the end of a full page onto a page of its own.
                        if (singleSpaced) emittedParagraph.LineSpacing = OfficeLineSpacing.Multiple(1D);
                        if (!options.PreserveCompactSourceSpacing && item.Lines.Count > 0) {
                            ImportItem? next = itemIndex + 1 < items.Count ? items[itemIndex + 1] : null;
                            // The lines of a title can be headings of their own; the space above a heading would pull them apart.
                            if (headingGoesOn) emittedParagraph.SpacingBefore = OfficeLength.Zero;
                            headingGoesOn = ApplySourceSpacingAfter(emittedParagraph, item, next) && item.Kind == ImportItemKind.Heading && next!.Kind == ImportItemKind.Heading;
                        }
                    }
                    if (startsColumn && emittedParagraph != null) BreakColumnBefore(emittedParagraph);
                    if (item.Kind != ImportItemKind.FormWidget) formRowParagraph = null;
                    if (itemEmitted) previousWasTable = item.Kind == ImportItemKind.Table;
                    // Anything written between two list items ends the list; the next item starts a new one.
                    if (itemEmitted && item.Kind != ImportItemKind.ListItem) sourceLists.End();
                    if (emittedParagraph != null && navigation.TryGetItemAnchor(page.PageNumber, itemIndex, out string? itemAnchor)) {
                        emittedParagraph.AddBookmark(itemAnchor!);
                    }

                    pageEmitted |= itemEmitted;
                }
                if (!pageEmitted) {
                    provisionalPageBreak?.Remove();
                    provisionalSection?.Remove();
                } else {
                    runningStories.Write(pageSections, pageIndex, sourcePageSizeApplied, options, navigation, typographyScale);
                }
                emittedContent |= pageEmitted;
            }

            ReportNonReconstructedLinks(source, options, navigation);
            options.CancellationToken.ThrowIfCancellationRequested();
            if (!emittedContent) {
                target.AddParagraph(string.IsNullOrWhiteSpace(options.EmptyDocumentMessage)
                    ? "No supported PDF content detected."
                    : options.EmptyDocumentMessage);
            }
        }

        private static List<ImportItem> BuildImportItems(PdfCore.PdfLogicalPage page, PdfWordExportOptions options, ImportNavigationMap navigation, RunningStory? runningStory) {
            var items = new List<ImportItem>();
            // Links drawn over the page's header or footer are written there.
            var consumedLinks = new HashSet<PdfCore.PdfLogicalLinkAnnotation>();
            if (runningStory != null) consumedLinks.UnionWith(runningStory.Links);
            IReadOnlyList<PdfCore.PdfLogicalReadingOrderItem> projection = PdfCore.PdfLogicalReadingOrderAnalysis.Analyze(
                page, PdfCore.PdfLogicalReadingOrderScope.PageContent);
            var projectedLists = new HashSet<int>(projection.Where(static item => item.Kind == PdfCore.PdfLogicalReadingOrderKind.ListItem)
                .Select(static item => item.SourceIndex));
            var listOwnedLines = new HashSet<PdfCore.PdfLogicalTextBlock>(options.ImportLists
                ? projectedLists.SelectMany(index => page.ListItems[index].Lines)
                : Enumerable.Empty<PdfCore.PdfLogicalTextBlock>());
            var projectedTextBlocks = new HashSet<int>(projection.Where(static item => item.Kind == PdfCore.PdfLogicalReadingOrderKind.TextBlock)
                .Select(static item => item.SourceIndex));
            var projectedParagraphs = new HashSet<int>(projection.Where(static item => item.Kind == PdfCore.PdfLogicalReadingOrderKind.Paragraph)
                .Select(static item => item.SourceIndex));
            IReadOnlyDictionary<(PdfCore.PdfLogicalReadingOrderKind Kind, int SourceIndex, int PlacementIndex), int> readingOrder =
                BuildReadingOrder(projection, options.ReadingOrder == PdfWordReadingOrder.Logical);
            int sequence = 0;
            // Labels drawn as part of a chart travel with the picture of the chart.
            var figureLabels = new HashSet<PdfCore.PdfLogicalTextBlock>(options.EmbedsImages
                ? page.VectorFigures.SelectMany(static figure => figure.Labels)
                : Enumerable.Empty<PdfCore.PdfLogicalTextBlock>());
            var figureOrder = new Dictionary<PdfCore.PdfLogicalVectorFigure, int>();
            void NoteFigureLabel(PdfCore.PdfLogicalTextBlock line, int? order) {
                if (!order.HasValue) return;
                foreach (PdfCore.PdfLogicalVectorFigure figure in page.VectorFigures) {
                    if (!figure.Labels.Contains(line)) continue;
                    figureOrder[figure] = figureOrder.TryGetValue(figure, out int existing) ? Math.Min(existing, order.Value) : order.Value;
                }
            }

            if (options.ImportHeadings) {
                for (int i = 0; i < page.Headings.Count; i++) {
                    PdfCore.PdfLogicalHeading heading = page.Headings[i];
                    if (figureLabels.Contains(heading.Line)) {
                        NoteFigureLabel(heading.Line, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Heading, i));
                        continue;
                    }
                    items.Add(ImportItem.ForHeading(heading, heading.Line.BaselineY, sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Heading, i),
                        SegmentImportableLinks(page, heading.Lines, options, navigation, consumedLinks)));
                }
            }

            if (options.ImportParagraphs) {
                for (int i = 0; i < page.Paragraphs.Count; i++) {
                    PdfCore.PdfLogicalParagraph paragraph = page.Paragraphs[i];
                    if (paragraph.Lines.Count > 0 && paragraph.Lines.All(listOwnedLines.Contains)) continue;
                    if (paragraph.Lines.Count > 0 && paragraph.Lines.All(figureLabels.Contains)) {
                        NoteFigureLabel(paragraph.Lines[0], GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Paragraph, i));
                        continue;
                    }
                    if (options.ImportTables && !projectedParagraphs.Contains(i) &&
                        paragraph.Lines.Count > 0 && paragraph.Lines.All(static line => line.IsTableContent)) continue;
                    items.Add(ImportItem.ForParagraph(paragraph, paragraph.YTop, sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Paragraph, i),
                        SegmentImportableLinks(page, paragraph.Lines, options, navigation, consumedLinks)));
                }

                for (int i = 0; i < page.TextBlocks.Count; i++) {
                    PdfCore.PdfLogicalTextBlock block = page.TextBlocks[i];
                    if (runningStory != null && block.Kind is (PdfCore.PdfLogicalElementKind.Header or PdfCore.PdfLogicalElementKind.Footer)) continue;
                    if (figureLabels.Contains(block)) {
                        NoteFigureLabel(block, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.TextBlock, i));
                        continue;
                    }
                    if (!projectedTextBlocks.Contains(i) && block.Kind is not (PdfCore.PdfLogicalElementKind.Header or
                        PdfCore.PdfLogicalElementKind.Footer or
                        PdfCore.PdfLogicalElementKind.Caption)) {
                        continue;
                    }

                    items.Add(ImportItem.ForTextBlock(
                        block,
                        block.BaselineY,
                        sequence++,
                        GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.TextBlock, i),
                        SegmentImportableLinks(page, new[] { block }, options, navigation, consumedLinks)));
                }
            }

            if (options.ImportLists) {
                for (int i = 0; i < page.ListItems.Count; i++) {
                    if (!projectedLists.Contains(i)) continue;
                    PdfCore.PdfLogicalListItem listItem = page.ListItems[i];
                    items.Add(ImportItem.ForListItem(listItem, listItem.Line.BaselineY, sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.ListItem, i),
                        SegmentListItem(page, listItem, options, navigation, consumedLinks)));
                }
            }

            if (options.ImportTables) {
                IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables = PdfCore.PdfLogicalTableAnalysis.ExtractTables(page, options.MaxTableRows ?? 0);
                for (int i = 0; i < tables.Count; i++) {
                    PdfCore.PdfLogicalTableExtraction table = tables[i];
                    // Dot-leader rows (tables of contents, price lists) are also projected as paragraphs, which
                    // become tabbed leader lines. A second, table copy of the same lines would duplicate them.
                    if (options.ImportParagraphs && IsLeaderTableProjectedAsText(page, table)) continue;
                    items.Add(ImportItem.ForTable(table, table.Table.GetUserBounds(page).Top, sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Table, i),
                        FindTableLinks(page, table.Table, options, navigation, consumedLinks)));
                }
            }

            if (options.EmbedsImages) {
                (double _, double pageHeight) = page.GetVisualPageSize();
                foreach (PdfCore.PdfLogicalVectorFigure figure in page.VectorFigures) {
                    int? order = figureOrder.TryGetValue(figure, out int labelOrder) ? labelOrder : null;
                    items.Add(ImportItem.ForFigure(figure, pageHeight - figure.Top, sequence++, order));
                }
            }

            Dictionary<PdfCore.PdfImagePlacement, PdfCore.PdfLogicalLinkAnnotation> imageLinks = FindImageLinks(page, options, navigation, consumedLinks);
            AddLinkItems(page, options, navigation, consumedLinks, items, readingOrder, ref sequence);

            if (options.ImportsImages) {
                for (int i = 0; i < page.Images.Count; i++) {
                    PdfCore.PdfLogicalImage image = page.Images[i];
                    if (image.Placements.Count == 0) {
                        if (ShouldQueueImage(page, image, null, options)) {
                            items.Add(ImportItem.ForImage(image, null, GetImageSortY(image), sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Image, i, -1)));
                        }
                        continue;
                    }

                    for (int placementIndex = 0; placementIndex < image.Placements.Count; placementIndex++) {
                        PdfCore.PdfImagePlacement placement = image.Placements[placementIndex];
                        if (ShouldQueueImage(page, image, placement, options)) {
                            items.Add(ImportItem.ForImage(image, placement, placement.Y + placement.Height, sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Image, i, placementIndex),
                                imageLinks.TryGetValue(placement, out PdfCore.PdfLogicalLinkAnnotation? imageLink) ? imageLink : null));
                        }
                    }
                }
            } else {
                int visibleImageCount = page.Images.Count(image =>
                    PdfCore.PdfImagePlacementImportPolicy.HasVisiblePlacement(page, image));
                if (visibleImageCount > 0) {
                    AddWarning(
                        options,
                        "pdf-image-skipped",
                        "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
                        "PDF image content was not imported because ImageImport is None.",
                        OfficeDiagnosticSeverity.Warning,
                        OfficeConversionLossKind.Omission,
                        new Dictionary<string, string> {
                            ["ImageCount"] = visibleImageCount.ToString(CultureInfo.InvariantCulture)
                        });
                }
            }

            if (options.IncludeFormFieldPlaceholders) {
                for (int i = 0; i < page.FormWidgets.Count; i++) {
                    PdfCore.PdfLogicalFormWidget widget = page.FormWidgets[i];
                    items.Add(ImportItem.ForFormWidget(widget, widget.Y2, sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.FormWidget, i)));
                    AddWarning(
                        options,
                        "pdf-form-widget-placeholder",
                        "Page " + widget.PageNumber.ToString(CultureInfo.InvariantCulture) + "/FormWidget",
                        "PDF form widget is represented as a Word content control holding its value; PDF field actions, calculations and appearance streams are not carried over.",
                        OfficeDiagnosticSeverity.Warning,
                        OfficeConversionLossKind.Approximation,
                        new Dictionary<string, string> {
                            ["FieldName"] = widget.FieldName ?? string.Empty,
                            ["FieldType"] = widget.FieldType ?? string.Empty
                        });
                }
            } else if (page.FormWidgets.Count > 0) {
                AddWarning(
                    options,
                    "pdf-form-widget-skipped",
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/FormWidget",
                    "PDF form widgets were not imported because IncludeFormFieldPlaceholders is false.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["FormWidgetCount"] = page.FormWidgets.Count.ToString(CultureInfo.InvariantCulture)
                    });
            }

            if (readingOrder.Count > 0) {
                Dictionary<int, PdfCore.PdfLogicalReadingOrderItem> places = projection.ToDictionary(static item => item.OrderIndex);
                foreach (ImportItem item in items) {
                    if (item.Bounds == null && item.ReadingOrderIndex is int order && places[order] is { HasGeometry: true } place) {
                        item.Bounds = new ItemBounds(place.Left, place.Top, place.Right, place.Bottom);
                    }
                }
            }
            return items;
        }

        private static void AddLinkItems(
            PdfCore.PdfLogicalPage page,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            HashSet<PdfCore.PdfLogicalLinkAnnotation> consumedLinks,
            List<ImportItem> items,
            IReadOnlyDictionary<(PdfCore.PdfLogicalReadingOrderKind Kind, int SourceIndex, int PlacementIndex), int> readingOrder,
            ref int sequence) {
            if (!options.ImportUriLinks && !options.ImportInternalLinks) {
                int uriLinkCount = page.Links.Count(link => !string.IsNullOrWhiteSpace(link.Uri));
                int internalLinkCount = page.Links.Count(link => link.IsInternalDestinationLink);
                if (uriLinkCount > 0) {
                    AddWarning(
                        options,
                        "pdf-uri-link-skipped",
                        "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                        "PDF URI link annotations were not imported because ImportUriLinks is false.",
                        OfficeDiagnosticSeverity.Information,
                        OfficeConversionLossKind.Omission,
                        new Dictionary<string, string> {
                            ["LinkCount"] = uriLinkCount.ToString(CultureInfo.InvariantCulture)
                        });
                }

                if (internalLinkCount > 0) {
                    AddWarning(
                        options,
                        "pdf-internal-link-skipped",
                        "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                        "PDF internal link annotations were not imported because ImportInternalLinks is false.",
                        OfficeDiagnosticSeverity.Information,
                        OfficeConversionLossKind.Omission,
                        new Dictionary<string, string> {
                            ["LinkCount"] = internalLinkCount.ToString(CultureInfo.InvariantCulture)
                        });
                }

                return;
            }

            for (int i = 0; i < page.Links.Count; i++) {
                PdfCore.PdfLogicalLinkAnnotation link = page.Links[i];
                if (consumedLinks.Contains(link)) {
                    continue;
                }

                if (!TryResolveWordLinkTarget(link, options, navigation, out _)) {
                    if (!string.IsNullOrWhiteSpace(link.Uri)) {
                        ReportSkippedUriLink(link, options);
                    } else if (link.IsInternalDestinationLink) {
                        ReportSkippedInternalLink(link, options);
                    }

                    continue;
                }

                string displayText = GetCoveredText(page.TextBlocks, link);
                // The target's internal name is no text for a reader.
                if (displayText.Length == 0 && link.IsInternalDestinationLink && string.IsNullOrWhiteSpace(link.Contents)) {
                    ReportUncoveredInternalLink(link, options);
                    continue;
                }
                if (string.IsNullOrWhiteSpace(displayText)) {
                    displayText = GetLinkDisplayText(link, null);
                }

                if (displayText.Length > 0 && consumedLinks.Any(other => LinksSameText(other, link))) {
                    consumedLinks.Add(link);
                    continue;
                }
                consumedLinks.Add(link);
                items.Add(ImportItem.ForLink(link, GetLinkSortY(link), sequence++, GetReadingOrder(readingOrder, PdfCore.PdfLogicalReadingOrderKind.Link, i), displayText));
            }
        }

        /// <summary>Some producers draw two annotations with one target over the same words.</summary>
        private static bool LinksSameText(PdfCore.PdfLogicalLinkAnnotation first, PdfCore.PdfLogicalLinkAnnotation second) =>
            Math.Min(first.X2, second.X2) - Math.Max(first.X1, second.X1) >= (second.X2 - second.X1) * 0.8D &&
            Math.Min(first.Y2, second.Y2) - Math.Max(first.Y1, second.Y1) >= (second.Y2 - second.Y1) * 0.8D &&
            first.Uri == second.Uri && first.DestinationName == second.DestinationName && first.DestinationPageNumber == second.DestinationPageNumber;

        /// <summary>
        /// Finds the links drawn over a picture without text. The smallest picture under the link takes it, or else the
        /// largest one inside it, such as a line of a table of contents that was drawn as a picture.
        /// </summary>
        private static Dictionary<PdfCore.PdfImagePlacement, PdfCore.PdfLogicalLinkAnnotation> FindImageLinks(
            PdfCore.PdfLogicalPage page,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            HashSet<PdfCore.PdfLogicalLinkAnnotation> consumedLinks) {
            var result = new Dictionary<PdfCore.PdfImagePlacement, PdfCore.PdfLogicalLinkAnnotation>();
            if (!options.EmbedsImages) return result;
            PdfCore.PdfImagePlacement[]? pictures = null;
            foreach (PdfCore.PdfLogicalLinkAnnotation link in page.Links) {
                if (consumedLinks.Contains(link) || !TryResolveWordLinkTarget(link, options, navigation, out _) ||
                    GetCoveredText(page.TextBlocks, link).Length > 0) continue;
                // The same for every link, so found once; many pages have no link that needs it.
                pictures ??= page.Images
                    .SelectMany(image => image.Placements.Where(placement => ShouldQueueImage(page, image, placement, options)))
                    .OrderBy(static placement => placement.Width * placement.Height).ToArray();
                PdfCore.PdfImagePlacement? picture =
                    pictures.FirstOrDefault(placement => placement.X <= link.X1 + 6D && placement.Y <= link.Y1 + 6D && placement.X + placement.Width >= link.X2 - 6D && placement.Y + placement.Height >= link.Y2 - 6D) ??
                    pictures.LastOrDefault(placement => placement.X >= link.X1 - 6D && placement.Y >= link.Y1 - 6D && placement.X + placement.Width <= link.X2 + 6D && placement.Y + placement.Height <= link.Y2 + 6D);
                if (picture == null || result.ContainsKey(picture)) continue;
                result.Add(picture, link);
                consumedLinks.Add(link);
            }
            return result;
        }

        /// <summary>
        /// Joins the lines and splits the text where importable links are drawn over it, so each hyperlink covers only
        /// its own words. Links that cover text are consumed.
        /// </summary>
        private static List<PdfCore.PdfLogicalInlineSegment> SegmentImportableLinks(
            PdfCore.PdfLogicalPage page,
            IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            HashSet<PdfCore.PdfLogicalLinkAnnotation> consumedLinks,
            int firstLineStart = 0) {
            var candidates = new List<PdfCore.PdfLogicalLinkAnnotation>();
            if (options.ImportUriLinks || options.ImportInternalLinks) {
                foreach (PdfCore.PdfLogicalLinkAnnotation link in page.Links) {
                    // A link already used by an earlier paragraph still links the text it covers here; consumption only
                    // keeps it from being written again as a standalone link.
                    if (lines.Any(line => OverlapsTextBlock(link, line)) && TryResolveWordLinkTarget(link, options, navigation, out _)) candidates.Add(link);
                }
            }

            List<PdfCore.PdfLogicalInlineSegment> segments = PdfCore.PdfLogicalInlineText.Segment(lines, candidates, firstLineStart: firstLineStart);
            foreach (PdfCore.PdfLogicalInlineSegment segment in segments) {
                if (segment.Link != null) consumedLinks.Add(segment.Link);
            }
            return segments;
        }

        /// <summary>The text of a list item without its marker, with the links drawn over it.</summary>
        private static IReadOnlyList<PdfCore.PdfLogicalInlineSegment> SegmentListItem(
            PdfCore.PdfLogicalPage page,
            PdfCore.PdfLogicalListItem item,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            HashSet<PdfCore.PdfLogicalLinkAnnotation> consumedLinks) {
            if (!item.IsContentsEntry && PdfCore.PdfLogicalInlineText.SegmentAligned(item.Text, item.Lines, listMarker: item.Marker) != null) {
                return SegmentImportableLinks(page, item.Lines, options, navigation, consumedLinks,
                    PdfCore.PdfLogicalInlineText.FindListBodyStart(item.Text, item.Lines, item.Marker));
            }

            // The text of a contents entry leaves out its dots and page number, so its link covers all of it.
            PdfCore.PdfLogicalLinkAnnotation? target = null;
            foreach (PdfCore.PdfLogicalLinkAnnotation link in page.Links) {
                if (!item.Lines.Any(line => OverlapsTextBlock(link, line)) || !TryResolveWordLinkTarget(link, options, navigation, out _)) continue;
                if (item.IsContentsEntry || string.Equals(GetCoveredText(item.Lines, link), item.Text, StringComparison.Ordinal)) {
                    target ??= link;
                    consumedLinks.Add(link);
                }
            }
            return item.Runs.Count == 0
                ? new[] { new PdfCore.PdfLogicalInlineSegment(item.Text, null, target) }
                : item.Runs.Select(run => new PdfCore.PdfLogicalInlineSegment(run.Text, run, target)).ToArray();
        }

        /// <summary>Finds the links drawn over the words of a table, from the top left to the bottom right.</summary>
        private static IReadOnlyList<TableLink> FindTableLinks(
            PdfCore.PdfLogicalPage page,
            PdfCore.PdfLogicalTable table,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            HashSet<PdfCore.PdfLogicalLinkAnnotation> consumedLinks) {
            var result = new List<TableLink>();
            if (page.Links.Count == 0 || !options.ImportUriLinks && !options.ImportInternalLinks) return result;
            (double left, double bottom, double right, double top) = table.GetUserBounds(page);
            foreach (PdfCore.PdfLogicalLinkAnnotation link in page.Links.OrderByDescending(static link => link.Y2).ThenBy(static link => link.X1)) {
                double x = (link.X1 + link.X2) / 2D, y = (link.Y1 + link.Y2) / 2D;
                if (x < left || x > right || y < bottom - 6D || y > top + 6D || consumedLinks.Contains(link) ||
                    !TryResolveWordLinkTarget(link, options, navigation, out _)) continue;
                string text = GetCoveredText(page.TextBlocks.Where(static block => block.IsTableContent), link);
                if (text.Length == 0 || !table.Rows.Any(row => row.Any(cell => cell != null && cell.IndexOf(text, StringComparison.Ordinal) >= 0))) continue;
                result.Add(new TableLink(link, text, FindLinkedCell(table, text, x, y)));
                consumedLinks.Add(link);
            }
            return result;
        }

        /// <summary>The cell with the text that stands closest to the middle of the link.</summary>
        private static (int Row, int Column)? FindLinkedCell(PdfCore.PdfLogicalTable table, string text, double x, double y) {
            // The places of turned text are measured along its lines instead of across the page.
            if (table.Layout == null || table.SourceLines.Count == 0 || Math.Abs(table.SourceLines[0].RotationDegrees) > 0.5D) return null;
            (int Row, int Column)? best = null;
            double bestDistance = double.MaxValue;
            for (int row = 0; row < table.Rows.Count; row++) {
                for (int column = 0; column < Math.Min(table.Columns.Count, table.Rows[row].Count); column++) {
                    if (table.Rows[row][column]?.IndexOf(text, StringComparison.Ordinal) is not >= 0 || table.Layout.GetText(row, column) is not { } place) continue;
                    double distance = Math.Max(0D, Math.Max(place.Left - x, x - place.Right)) +
                        Math.Max(0D, Math.Max(place.LastLine - y, y - place.FirstLine - place.FontSize));
                    if (distance >= bestDistance) continue;
                    bestDistance = distance;
                    best = (row, column);
                }
            }
            return best;
        }

        private static bool OverlapsTextBlock(PdfCore.PdfLogicalLinkAnnotation link, PdfCore.PdfLogicalTextBlock textBlock) =>
            PdfCore.PdfLogicalInlineText.Overlaps(link, textBlock);

        /// <summary>The words drawn under the link annotation.</summary>
        private static string GetCoveredText(IEnumerable<PdfCore.PdfLogicalTextBlock> blocks, PdfCore.PdfLogicalLinkAnnotation link) {
            var lines = blocks.Where(block => OverlapsTextBlock(link, block))
                .OrderByDescending(static block => block.BaselineY)
                .ThenBy(static block => block.XStart)
                .ToArray();
            // In narrow lines the annotation also comes close to the line above or below.
            var inside = lines.Where(line => line.BaselineY >= link.Y1 && line.BaselineY <= link.Y2).ToArray();
            if (inside.Length > 0) lines = inside;
            return string.Concat(PdfCore.PdfLogicalInlineText.Segment(lines, new[] { link })
                .Where(static segment => segment.Link != null).Select(static segment => segment.Text)).Trim();
        }

        private static string GetLinkDisplayText(PdfCore.PdfLogicalLinkAnnotation link, string? preferredText) {
            if (!string.IsNullOrWhiteSpace(preferredText)) {
                return preferredText!;
            }

            if (!string.IsNullOrWhiteSpace(link.Contents)) {
                return link.Contents!;
            }

            if (link.IsInternalDestinationLink) {
                return GetInternalLinkDisplayText(link);
            }

            return string.IsNullOrWhiteSpace(link.Uri) ? "PDF link" : link.Uri!;
        }

        private static double GetLinkSortY(PdfCore.PdfLogicalLinkAnnotation link) => link.Y2;

        private static bool TryCreateWordHyperlinkUri(
            PdfCore.PdfLogicalLinkAnnotation link,
            PdfWordExportOptions options,
            out Uri? uri) {
            uri = null;
            string? target = link.Uri;
            if (string.IsNullOrWhiteSpace(target) || !Uri.TryCreate(target, UriKind.Absolute, out Uri? parsed)) {
                return false;
            }

            if (!options.AllowedHyperlinkUriSchemes.Contains(parsed.Scheme)) {
                return false;
            }

            uri = parsed;
            return true;
        }

        private static void ReportSkippedUriLink(PdfCore.PdfLogicalLinkAnnotation link, PdfWordExportOptions options) {
            AddWarning(
                options,
                "pdf-uri-link-skipped-unsafe",
                "Page " + link.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                "PDF URI link annotation was kept inert because it is not an absolute URI with an allowed Word hyperlink scheme.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> {
                    ["Uri"] = link.Uri ?? string.Empty
                });
        }

        private static void ReportSkippedInternalLink(PdfCore.PdfLogicalLinkAnnotation link, PdfWordExportOptions options) {
            AddWarning(
                options,
                "pdf-internal-link-not-reconstructed",
                "Page " + link.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                "PDF internal link annotation could not be resolved to an imported Word bookmark.",
                OfficeDiagnosticSeverity.Information,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> {
                    ["DestinationName"] = link.DestinationName ?? string.Empty,
                    ["DestinationPageNumber"] = link.DestinationPageNumber?.ToString(CultureInfo.InvariantCulture) ?? string.Empty
                });
        }

        private static void ReportUncoveredInternalLink(PdfCore.PdfLogicalLinkAnnotation link, PdfWordExportOptions options) {
            AddWarning(
                options,
                "pdf-internal-link-not-reconstructed",
                "Page " + link.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                "PDF internal link annotation covers no imported text and was left out.",
                OfficeDiagnosticSeverity.Information,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> {
                    ["DestinationName"] = link.DestinationName ?? string.Empty,
                    ["DestinationPageNumber"] = link.DestinationPageNumber?.ToString(CultureInfo.InvariantCulture) ?? string.Empty
                });
        }

        private static int CompareImportItems(ImportItem left, ImportItem right) {
            if (left.ReadingOrderIndex.HasValue && right.ReadingOrderIndex.HasValue) {
                int orderComparison = left.ReadingOrderIndex.Value.CompareTo(right.ReadingOrderIndex.Value);
                if (orderComparison != 0) return orderComparison;
            } else if (left.ReadingOrderIndex.HasValue != right.ReadingOrderIndex.HasValue) {
                return left.ReadingOrderIndex.HasValue ? -1 : 1;
            }
            int yComparison = right.Y.CompareTo(left.Y);
            return yComparison != 0 ? yComparison : left.Sequence.CompareTo(right.Sequence);
        }

        private static IReadOnlyDictionary<(PdfCore.PdfLogicalReadingOrderKind Kind, int SourceIndex, int PlacementIndex), int> BuildReadingOrder(
            IReadOnlyList<PdfCore.PdfLogicalReadingOrderItem> projection,
            bool enabled) {
            if (!enabled) return new Dictionary<(PdfCore.PdfLogicalReadingOrderKind Kind, int SourceIndex, int PlacementIndex), int>();
            return projection.ToDictionary(
                static item => (item.Kind, item.SourceIndex, item.PlacementIndex),
                static item => item.OrderIndex);
        }

        private static int? GetReadingOrder(
            IReadOnlyDictionary<(PdfCore.PdfLogicalReadingOrderKind Kind, int SourceIndex, int PlacementIndex), int> readingOrder,
            PdfCore.PdfLogicalReadingOrderKind kind,
            int sourceIndex,
            int placementIndex = -1) => readingOrder.TryGetValue((kind, sourceIndex, placementIndex), out int index) ? index : null;

        private static WordParagraph AddHeading(
            WordDocument document,
            ImportItem item,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale) {
            PdfCore.PdfLogicalHeading heading = item.Heading!;
            WordParagraph paragraph = AddItemText(document, item, heading.FontSize, options, navigation, typographyScale);
            paragraph.Style(MapHeadingStyle(heading.Level));
            paragraph.KeepWithNext = true;
            if (heading.FontSize > 0) {
                paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleEditableFontSize(heading.FontSize, typographyScale));
            }
            return paragraph;
        }

        private static WordParagraph AddParagraph(
            WordDocument document,
            ImportItem item,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale) =>
            AddItemText(document, item, GetFirstPositiveFontSize(item.Lines) ?? 0D, options, navigation, typographyScale);

        private static WordParagraph AddTextBlock(
            WordDocument document,
            ImportItem item,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale) =>
            AddItemText(document, item, item.TextBlock!.FontSize, options, navigation, typographyScale);

        private static WordParagraph AddItemText(
            WordDocument document,
            ImportItem item,
            double fallbackFontSize,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale) {
            if (item.Footnotes.Count == 0 && TryAddLeaderParagraph(document, item, options, navigation, typographyScale, out WordParagraph leader)) return leader;
            WordParagraph paragraph = document.AddParagraph();
            ApplySourceParagraphSpacing(paragraph, options);
            AddNotedSegments(paragraph, item, fallbackFontSize, options, navigation, typographyScale, new HashSet<PdfCore.PdfLogicalLinkAnnotation>());
            return paragraph;
        }

        /// <summary>Writes the styled text of an item, in which each link annotation becomes a hyperlink over only the words it covers and each mark of a footnote refers to it.</summary>
        private static void AddNotedSegments(
            WordParagraph paragraph,
            ImportItem item,
            double fallbackFontSize,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale,
            HashSet<PdfCore.PdfLogicalLinkAnnotation> reported) {
            IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments = item.Segments;
            Dictionary<int, List<SourceFootnote>>? footnotes = null;
            if (item.Footnotes.Count > 0) segments = SplitAtFootnotes(item, out footnotes);
            WriteFootnotes(-1);
            for (int index = 0; index < segments.Count; index++) {
                AddInlineSegment(paragraph, segments[index], fallbackFontSize, options, navigation, typographyScale, reported);
                WriteFootnotes(index);
            }

            void WriteFootnotes(int segmentIndex) {
                if (footnotes != null && footnotes.TryGetValue(segmentIndex, out List<SourceFootnote>? notes)) {
                    AddFootnotes(paragraph, notes, options, navigation, typographyScale, reported);
                }
            }
        }

        private static string LinkTooltip(PdfCore.PdfLogicalLinkAnnotation link, WordLinkTarget target) =>
            (target.IsUri ? "Imported PDF link from page " : "Imported PDF internal link from page ") + link.PageNumber.ToString(CultureInfo.InvariantCulture);

        private static void AddInlineSegment(WordParagraph paragraph, PdfCore.PdfLogicalInlineSegment segment, double fallbackFontSize,
            PdfWordExportOptions options, ImportNavigationMap navigation, double typographyScale, HashSet<PdfCore.PdfLogicalLinkAnnotation> reported) {
            PdfCore.PdfLogicalTextRun? run = segment.Run;
            double fontSize = GetReadableFontSize(run?.FontSize ?? 0D, fallbackFontSize);
            if (segment.Link == null || !TryResolveWordLinkTarget(segment.Link, options, navigation, out WordLinkTarget target)) {
                if (run == null) {
                    paragraph.AddText(ToWordText(segment.Text));
                } else {
                    AppendStyledRuns(paragraph, new[] { new PdfCore.PdfLogicalTextRun(segment.Text, run.SourceSpan) }, segment.Text, fallbackFontSize, typographyScale);
                }
                return;
            }

            PdfCore.PdfLogicalLinkAnnotation link = segment.Link;
            WordParagraph hyperlink = AddHyperlinkText(paragraph, segment.Text, link, target);
            if (fontSize > 0D) hyperlink.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleEditableFontSize(fontSize, typographyScale));
            if (segment.IsBold) hyperlink.Bold();
            if (segment.IsItalic) hyperlink.Italic();
            if (reported.Add(link)) {
                ReportReconstructedLink(link, target, segment.Text, options);
            }
        }

        private static readonly System.Text.RegularExpressions.Regex LeaderLinePattern = new System.Text.RegularExpressions.Regex(
            @"^(?<label>.*?\S)\s*(?:\.\s*){4,}(?<value>\S{1,12})$",
            System.Text.RegularExpressions.RegexOptions.CultureInvariant,
            TimeSpan.FromSeconds(1));

        private static bool IsLeaderTableProjectedAsText(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTableExtraction table) {
            if (!string.Equals(table.DetectionKind, "leaders", StringComparison.OrdinalIgnoreCase)) return false;
            foreach (IReadOnlyList<string> row in table.Table.Rows) {
                string label = row.Count > 0 ? row[0]?.Trim() ?? string.Empty : string.Empty;
                if (label.Length == 0) continue;
                bool projected = page.Paragraphs.Any(paragraph => !paragraph.Lines.All(static line => line.IsTableContent) &&
                        paragraph.Text.IndexOf(label, StringComparison.Ordinal) >= 0) ||
                    page.TextBlocks.Any(block => !block.IsTableContent && block.Text.IndexOf(label, StringComparison.Ordinal) >= 0);
                if (!projected) return false;
            }
            return true;
        }

        /// <summary>
        /// Writes "Title ........ 12" as "Title", a tab and "12" over a right-aligned dot-leader tab stop, so the
        /// leader stays aligned however the text reflows.
        /// </summary>
        private static bool TryAddLeaderParagraph(
            WordDocument document,
            ImportItem item,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale,
            out WordParagraph paragraph) {
            paragraph = null!;
            IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines = item.Lines;
            if (lines.Count != 1) return false;
            System.Text.RegularExpressions.Match match = LeaderLinePattern.Match(lines[0].Text.Trim());
            if (!match.Success) return false;
            WordSection section = document.Sections[document.Sections.Count - 1];
            double textWidth = Math.Floor(GetSectionColumnWidth(section) * 20D);
            if (textWidth <= 720D) return false;
            paragraph = document.AddParagraph();
            paragraph.AddTabStop(OfficeLength.Points(textWidth / 20D), WordTabAlignment.Right, WordTabLeader.Dot);
            double fontSize = lines[0].FontSize;
            PdfCore.PdfLogicalTextRun? firstRun = lines[0].Runs.Count > 0 ? lines[0].Runs[0] : null;
            // The title and the page number can lead to different places.
            PdfCore.PdfLogicalLinkAnnotation? link = item.Segments.Select(static segment => segment.Link).FirstOrDefault(static candidate => candidate != null);
            PdfCore.PdfLogicalLinkAnnotation? valueLink = item.Segments.Select(static segment => segment.Link).LastOrDefault(static candidate => candidate != null);
            WordParagraph label = AddLeaderText(paragraph, match.Groups["label"].Value, link, options, navigation);
            paragraph.AddTab();
            WordParagraph value = AddLeaderText(paragraph, match.Groups["value"].Value, valueLink, options, navigation);
            if (link != null && TryResolveWordLinkTarget(link, options, navigation, out WordLinkTarget reached)) {
                ReportReconstructedLink(link, reached, match.Groups["label"].Value, options);
            }
            if (valueLink != null && valueLink != link && TryResolveWordLinkTarget(valueLink, options, navigation, out reached)) {
                ReportReconstructedLink(valueLink, reached, match.Groups["value"].Value, options);
            }
            foreach (WordParagraph run in new[] { label, value }) {
                if (fontSize > 0D) run.FontSize = OfficeLength.Points(ScaleEditableFontSize(fontSize, typographyScale));
                if (firstRun?.Bold == true) run.Bold();
                string? family = PdfCore.PdfFontFamilyNames.ToFamilyName(firstRun?.BaseFont);
                if (!string.IsNullOrWhiteSpace(family)) run.FontFamily(family!);
            }
            ApplySourceParagraphSpacing(paragraph, options);
            return true;
        }

        private static WordParagraph AddLeaderText(WordParagraph paragraph, string text, PdfCore.PdfLogicalLinkAnnotation? link,
            PdfWordExportOptions options, ImportNavigationMap navigation) =>
            link != null && TryResolveWordLinkTarget(link, options, navigation, out WordLinkTarget target)
                ? AddHyperlinkText(paragraph, text, link, target)
                : paragraph.AddText(ToWordText(text));

        private static WordParagraph AddHyperlinkText(WordParagraph paragraph, string text, PdfCore.PdfLogicalLinkAnnotation link, WordLinkTarget target) {
            var options = new WordHyperlinkOptions { ApplyStyle = true, Tooltip = LinkTooltip(link, target) };
            return target.IsUri
                ? paragraph.AddHyperlink(ToWordText(text), target.Uri!, options).Paragraph
                : paragraph.AddBookmarkLink(ToWordText(text), target.Anchor!, options).Paragraph;
        }

        // Some fonts map tabs and leaders to control characters, which a Word file cannot hold.
        private static string ToWordText(string? text) {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            StringBuilder? cleaned = null;
            for (int index = 0; index < text!.Length; index++) {
                char value = text[index];
                bool pair = char.IsHighSurrogate(value) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]);
                if (pair || value is '\t' or '\n' or '\r' || value >= ' ' && value < '\uFFFE' && !char.IsSurrogate(value)) {
                    cleaned?.Append(value);
                    if (!pair) continue;
                    index++;
                    cleaned?.Append(text[index]);
                } else {
                    cleaned ??= new StringBuilder(text, 0, index, text.Length);
                    if (value < ' ') cleaned.Append(' ');
                }
            }
            return cleaned?.ToString() ?? text;
        }

        private static WordParagraph AppendStyledRun(
            WordParagraph paragraph,
            string text,
            PdfCore.PdfLogicalTextRun source,
            double fallbackFontSize,
            double typographyScale) {
            WordParagraph run = paragraph.AddText(ToWordText(text));
            if (source.Bold) run.Bold();
            if (source.Italic) run.Italic();
            double fontSize = GetReadableFontSize(source.FontSize, fallbackFontSize);
            if (fontSize > 0D) {
                run.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleEditableFontSize(fontSize, typographyScale));
            }
            // Light text was drawn on a coloured panel that a reflowed paragraph does not keep; on the white
            // page it would be invisible, so it keeps the document text colour.
            if (source.Color.HasValue && source.Color.Value.A > 0 && !IsNearWhite(source.Color.Value)) {
                run.Color(source.Color.Value);
            }
            string? fontFamily = PdfCore.PdfFontFamilyNames.ToFamilyName(source.BaseFont);
            if (!string.IsNullOrWhiteSpace(fontFamily)) {
                run.FontFamily(fontFamily!);
            }
            return run;
        }

        private static void AppendStyledRuns(
            WordParagraph paragraph,
            IReadOnlyList<PdfCore.PdfLogicalTextRun> runs,
            string fallbackText,
            double fallbackFontSize,
            double typographyScale) {
            if (runs.Count == 0) {
                WordParagraph fallbackRun = paragraph.AddText(ToWordText(fallbackText));
                if (fallbackFontSize > 0D) {
                    fallbackRun.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleEditableFontSize(fallbackFontSize, typographyScale));
                }
                return;
            }

            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                AppendStyledRun(paragraph, runs[runIndex].Text, runs[runIndex], fallbackFontSize, typographyScale);
            }
        }

        private static WordParagraph AddStandaloneLink(
            WordDocument document,
            PdfCore.PdfLogicalLinkAnnotation link,
            string? linkText,
            PdfWordExportOptions options,
            ImportNavigationMap navigation) {
            return AddHyperlinkParagraph(document, link, GetLinkDisplayText(link, linkText), options, navigation);
        }

        private static WordParagraph AddHyperlinkParagraph(
            WordDocument document,
            PdfCore.PdfLogicalLinkAnnotation link,
            string text,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double? fontSizePoints = null) {
            if (!TryResolveWordLinkTarget(link, options, navigation, out WordLinkTarget target)) {
                WordParagraph fallback = document.AddParagraph(ToWordText(text));
                ApplySourceParagraphSpacing(fallback, options);
                return fallback;
            }

            WordParagraph paragraph = document.AddParagraph();
            ApplySourceParagraphSpacing(paragraph, options);
            WordParagraph hyperlink = AddHyperlinkText(paragraph, text, link, target);
            if (fontSizePoints > 0D) hyperlink.FontSize = global::OfficeIMO.OfficeLength.Points(BoundEditableFontSize(fontSizePoints.Value));
            ReportReconstructedLink(link, target, text, options);
            return paragraph;
        }

        private static void ReportReconstructedLink(PdfCore.PdfLogicalLinkAnnotation link, WordLinkTarget target, string text, PdfWordExportOptions options) {
            if (target.IsUri) {
                AddWarning(
                    options,
                    "pdf-uri-link-reconstructed",
                    "Page " + link.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                    "PDF URI link annotation was reconstructed as an editable Word hyperlink.",
                    OfficeDiagnosticSeverity.Information,
                    new Dictionary<string, string> {
                        ["Uri"] = link.Uri ?? string.Empty,
                        ["Text"] = text
                    });
                return;
            }

            AddWarning(
                options,
                "pdf-internal-link-reconstructed",
                "Page " + link.PageNumber.ToString(CultureInfo.InvariantCulture) + "/LinkAnnotation",
                "PDF internal link annotation was reconstructed as an editable Word bookmark hyperlink.",
                OfficeDiagnosticSeverity.Information,
                new Dictionary<string, string> {
                    ["Anchor"] = target.Anchor!,
                    ["Text"] = text,
                    ["DestinationName"] = link.DestinationName ?? string.Empty,
                    ["DestinationPageNumber"] = link.DestinationPageNumber?.ToString(CultureInfo.InvariantCulture) ?? string.Empty
                });
        }

        /// <summary>The size of the first text, passing over words with a size too small to read.</summary>
        private static double? GetFirstPositiveFontSize(IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines) {
            double? tiny = null;
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                foreach (double size in line.Runs.Select(static run => run.FontSize).Append(line.FontSize)) {
                    if (size >= 1D) return size;
                    if (size > 0D) tiny ??= size;
                }
            }
            return tiny;
        }

        private static double? ScaleEditableFontSize(double? fontSize, double scale) =>
            fontSize.HasValue ? ScaleEditableFontSize(fontSize.Value, scale) : null;

        // Some forms declare a tiny size for words that they draw as large as the rest of the line.
        private static double GetReadableFontSize(double fontSize, double lineFontSize) =>
            fontSize >= 1D || lineFontSize <= 0D && fontSize > 0D ? fontSize : lineFontSize;

        private static double ScaleEditableFontSize(double fontSize, double scale) =>
            BoundEditableFontSize(fontSize * scale);

        private static double BoundEditableFontSize(double fontSize) {
            if (double.IsNaN(fontSize) || fontSize <= MinimumEditableFontSizePoints) {
                return MinimumEditableFontSizePoints;
            }

            return double.IsInfinity(fontSize) || fontSize >= MaximumEditableFontSizePoints
                ? MaximumEditableFontSizePoints
                : fontSize;
        }

        private static WordParagraphStyle MapHeadingStyle(int level) {
            switch (Math.Max(1, Math.Min(9, level))) {
                case 1:
                    return WordParagraphStyle.Heading1;
                case 2:
                    return WordParagraphStyle.Heading2;
                case 3:
                    return WordParagraphStyle.Heading3;
                case 4:
                    return WordParagraphStyle.Heading4;
                case 5:
                    return WordParagraphStyle.Heading5;
                case 6:
                    return WordParagraphStyle.Heading6;
                case 7:
                    return WordParagraphStyle.Heading7;
                case 8:
                    return WordParagraphStyle.Heading8;
                default:
                    return WordParagraphStyle.Heading9;
            }
        }

        private static WordParagraph AddListItem(
            ImportItem source,
            SourceListNumbering lists,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale) {
            PdfCore.PdfLogicalListItem item = source.ListItem!;
            // Text without a marker that goes on in the middle of a sentence belongs to the item before the page break.
            WordParagraph paragraph = item.Marker.Length == 0 && !item.IsContentsEntry && item.Text.TrimStart() is { Length: > 0 } text && char.IsLower(text[0])
                ? lists.AddContinuation(item)
                : lists.AddItem(item);
            var reported = new HashSet<PdfCore.PdfLogicalLinkAnnotation>();
            AddNotedSegments(paragraph, source, item.Line.FontSize, options, navigation, typographyScale, reported);
            if (item.IsContentsEntry && !string.IsNullOrEmpty(item.TargetPageLabel)) paragraph.AddText(" \u2014 " + ToWordText(item.TargetPageLabel));
            ApplyCompactSpacing(paragraph);
            SetParagraphMarkSize(paragraph, ScaleEditableFontSize(item.Line.FontSize, typographyScale));
            return paragraph;
        }

        /// <summary>Word draws the number of a list item in the size of the paragraph mark, which also sets the height of its line.</summary>
        private static void SetParagraphMarkSize(WordParagraph paragraph, double fontSize) {
            if (fontSize <= 0D) return;
            const int W = OfficeXmlNamespaces.WordprocessingML;
            OfficeXmlNode properties = paragraph.ParagraphNode.Child(W, "pPr");
            if (!properties.Exists || properties.Child(W, "rPr").Exists) return;
            string size = Math.Max(1D, Math.Round(fontSize * 2D)).ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode mark = properties.CreateElement(W, "rPr");
            mark.Append(mark.CreateElement(W, "sz")).SetAttribute(W, "val", size);
            mark.Append(mark.CreateElement(W, "szCs")).SetAttribute(W, "val", size);
            properties.Append(mark);
        }

        /// <summary>Whether the lines of the page's paragraphs follow each other without extra space.</summary>
        private static bool IsSingleSpaced(List<ImportItem> items) {
            var pitches = new List<double>();
            foreach (ImportItem item in items) {
                IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines = item.ListItem?.Lines ?? item.Lines;
                for (int index = 1; index < lines.Count; index++) {
                    double pitch = lines[index - 1].BaselineY - lines[index].BaselineY;
                    if (pitch > 0D && lines[index].FontSize > 0D) pitches.Add(pitch / lines[index].FontSize);
                }
            }
            pitches.Sort();
            return pitches.Count > 0 && pitches[pitches.Count / 2] <= 1.25D;
        }

        private static void ApplySourceParagraphSpacing(WordParagraph paragraph, PdfWordExportOptions options) {
            if (!options.PreserveCompactSourceSpacing) {
                return;
            }

            ApplyCompactSpacing(paragraph);
        }

        private static void ApplyCompactSpacing(WordParagraph paragraph) {
            paragraph.SpacingBefore = OfficeLength.Zero;
            paragraph.SpacingAfter = OfficeLength.Zero;
        }

        private static void AddTable(
            WordDocument document,
            ImportItem item,
            PdfCore.PdfLineBreakWords? words,
            PdfWordExportOptions options,
            ImportNavigationMap navigation,
            double typographyScale) {
            PdfCore.PdfLogicalTableExtraction extraction = item.TableExtraction!;
            PdfCore.PdfLogicalTableData data = extraction.Data;
            if (data.Truncated) {
                AddWarning(
                    options,
                    "pdf-table-truncated",
                    "Page " + extraction.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Table " + (extraction.TableIndex + 1).ToString(CultureInfo.InvariantCulture),
                    "PDF table rows were truncated by MaxTableRows.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["ImportedRowCount"] = data.Rows.Count.ToString(CultureInfo.InvariantCulture),
                        ["TotalRowCount"] = data.TotalRowCount.ToString(CultureInfo.InvariantCulture)
                    });
            }
            bool headerRowIncluded = HasHeaderRow(data);
            int columnCount = data.Columns.Count;
            int rowCount = data.Rows.Count + (headerRowIncluded ? 1 : 0);
            if (columnCount == 0 || rowCount == 0) {
                return;
            }

            WordTable table = document.AddTable(rowCount, columnCount, options.TableStyle);
            PopulateTable(table, extraction.Table, data, headerRowIncluded, words, options, typographyScale,
                GetSectionColumnWidth(document.Sections[document.Sections.Count - 1]));
            LinkTableCells(table, item.TableLinks, data, headerRowIncluded, words, options, navigation);
            // A horizontal merge removes cells from its row, so everything that finds cells by their column comes first.
            MergeSpannedCells(table, extraction.Table, data, headerRowIncluded);
            if (options.TableStyle == WordTableStyle.TableGrid) ApplyLightRules(table);
        }

        /// <summary>
        /// Links each covered text in the cell it lies on, or in the first cell that has the text where the place is unknown.
        /// </summary>
        private static void LinkTableCells(WordTable table, IReadOnlyList<TableLink> links, PdfCore.PdfLogicalTableData data, bool headerRowIncluded,
            PdfCore.PdfLineBreakWords? words, PdfWordExportOptions options, ImportNavigationMap navigation) {
            if (links.Count == 0) return;
            // The text of each cell that follows its last link; the links come in reading order.
            WordParagraph?[][] cells = table.Rows.Select(static row => row.Cells.Select(static cell => (WordParagraph?)cell.Paragraphs[0]).ToArray()).ToArray();
            int bodyStart = data.Structure.BodyStartRowIndex;
            foreach (TableLink source in links) {
                if (!TryResolveWordLinkTarget(source.Link, options, navigation, out WordLinkTarget target)) continue;
                string text = ToWordText(words?.JoinDividedWords(source.Text) ?? source.Text);
                // A link over the first half of a divided word lost its hyphen in the joined text.
                if (text.Length > 1 && text[text.Length - 1] == '-' && !cells.Any(row => row.Any(candidate => candidate?.Text.Contains(text) == true))) text = text.Substring(0, text.Length - 1);
                int row = -1, column = -1;
                if (source.Cell is { } cell) {
                    row = cell.Row >= bodyStart ? cell.Row - bodyStart + (headerRowIncluded ? 1 : 0) : 0;
                    column = cell.Column;
                    if (row >= cells.Length || column >= cells[row].Length) continue;
                } else {
                    for (int index = 0; index < cells.Length && column < 0; index++) {
                        row = index;
                        column = Array.FindIndex(cells[index], candidate => candidate?.Text == text);
                    }
                    for (int index = 0; index < cells.Length && column < 0; index++) {
                        row = index;
                        column = Array.FindIndex(cells[index], candidate => candidate?.Text.IndexOf(text, StringComparison.Ordinal) >= 0);
                    }
                    if (column < 0) continue;
                }
                WordParagraph? paragraph = cells[row][column];
                string value = paragraph?.Text ?? string.Empty;
                int start = value.IndexOf(text, StringComparison.Ordinal);
                if (paragraph == null || start < 0) continue;
                string after = value.Substring(start + text.Length);
                OfficeLength? size = paragraph.FontSize;
                (bool bold, bool italic, OfficeIMO.OfficeColor? color, string? font) = (paragraph.Bold, paragraph.Italic, paragraph.Color, paragraph.FontFamily);
                paragraph.Text = value.Substring(0, start);
                WordParagraph hyperlink = AddHyperlinkText(paragraph, text, source.Link, target);
                KeepFormat(hyperlink);
                WordParagraph? rest = null;
                if (after.Length > 0) {
                    rest = paragraph.AddText(after);
                    KeepFormat(rest);
                }
                cells[row][column] = rest;
                ReportReconstructedLink(source.Link, target, text, options);

                void KeepFormat(WordParagraph run) {
                    if (size != null) run.FontSize = size;
                    if (bold) run.Bold = true;
                    if (italic) run.Italic = true;
                    if (color != null) run.Color = color;
                    if (!string.IsNullOrEmpty(font)) run.FontFamily = font;
                }
            }
        }

        // The default grid draws black rules; source tables use hairlines or none, so the import keeps light grey
        // rules and a little vertical room in each cell.
        private static readonly OfficeIMO.OfficeColor LightRuleColor = OfficeIMO.OfficeColor.Parse("C9CED6");

        private static void ApplyLightRules(WordTable table) {
            WordTableStyleDetails? details = table.StyleDetails;
            if (details == null) return;
            details.BordersForAllSides(WordBorderStyle.Single, OfficeLength.Points(0.5D), LightRuleColor);
            details.MarginDefaultTop = OfficeLength.Points(29D / 20D);
            details.MarginDefaultBottom = OfficeLength.Points(29D / 20D);
            details.MarginDefaultLeft = OfficeLength.Points(86D / 20D);
            details.MarginDefaultRight = OfficeLength.Points(86D / 20D);
        }

        private static void AddTableSeparator(WordDocument document) {
            WordParagraph separator = document.AddParagraph();
            ApplyCompactSpacing(separator);
            separator.SpacingAfter = OfficeLength.Points(6D);
        }

        private static bool HasHeaderRow(PdfCore.PdfLogicalTableData data) {
            return data.Columns.Count > 0
                && data.Structure.HasHeaderRow
                && data.Columns.Any(column => !string.IsNullOrWhiteSpace(column));
        }

        private static void PopulateTable(
            WordTable table,
            PdfCore.PdfLogicalTable sourceTable,
            PdfCore.PdfLogicalTableData data,
            bool headerRowIncluded,
            PdfCore.PdfLineBreakWords? words,
            PdfWordExportOptions options,
            double typographyScale,
            double availableWidth) {
            IReadOnlyList<WordTableRow> rows = table.Rows;
            table.RepeatHeaderRow = headerRowIncluded && options.RepeatHeaderRows;
            int rowOffset = headerRowIncluded ? 1 : 0;

            IReadOnlyList<IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?>>? styles = sourceTable.CellStyles;
            // Table data keeps source rows in order: the header starts at source row zero and the
            // body at BodyStartRowIndex, however many source header rows join into the one Word header row.
            int bodyStart = data.Structure.BodyStartRowIndex;
            if (headerRowIncluded) {
                // A header sits over its figures, so it follows the column's numeric alignment.
                WriteRow(rows[0], data.Columns, data, options.AlignNumericColumns, words, typographyScale, GetRowStyles(styles, 0));
            }

            for (int rowIndex = 0; rowIndex < data.Rows.Count; rowIndex++) {
                WriteRow(rows[rowIndex + rowOffset], data.Rows[rowIndex], data, options.AlignNumericColumns, words, typographyScale,
                    GetRowStyles(styles, bodyStart + rowIndex));
            }

            if (options.FitTablesToPageWidth) {
                int[] columnWeights = BuildColumnWeights(sourceTable.Columns);
                if (columnWeights.Length == data.Columns.Count) {
                    columnWeights = ApplyMinimumColumnWeights(columnWeights, data, availableWidth, GetTableFontSize(styles, typographyScale));
                    table.ColumnWidthsPercentage(columnWeights);
                } else {
                    table.Width = WordTableWidth.Percent(100);
                    table.DistributeColumnsEvenly();
                }
            }
        }

        /// <summary>Merges cells that structure tags or the drawn rules joined in the source table.</summary>
        private static void MergeSpannedCells(
            WordTable table,
            PdfCore.PdfLogicalTable sourceTable,
            PdfCore.PdfLogicalTableData data,
            bool headerRowIncluded) {
            int bodyStart = data.Structure.BodyStartRowIndex;
            int firstWordBodyRow = headerRowIncluded ? 1 : 0;
            int wordRowCount = table.Rows.Count;
            int columnCount = data.Columns.Count;
            // Rightmost regions first: a horizontal merge removes cells after it in its row,
            // so merging right to left keeps every remaining region's column index valid.
            foreach (PdfCore.PdfLogicalTableCell cell in sourceTable.Cells
                .Where(static item => item.RowSpan > 1 || item.ColumnSpan > 1)
                .OrderByDescending(static item => item.ColumnIndex)
                .ThenByDescending(static item => item.RowIndex)) {
                // Body rows follow the single Word header row. Stacked source header rows collapse into
                // that one row with joined names, so their spans no longer line up and are skipped.
                int wordRow;
                if (cell.RowIndex >= bodyStart) wordRow = cell.RowIndex - bodyStart + firstWordBodyRow;
                else if (headerRowIncluded && bodyStart == 1) wordRow = 0;
                else continue;
                if (wordRow < 0 || wordRow >= wordRowCount || cell.ColumnIndex >= columnCount) continue;
                int rowSpan = Math.Min(cell.RowSpan, wordRowCount - wordRow);
                int columnSpan = Math.Min(cell.ColumnSpan, columnCount - cell.ColumnIndex);
                if (rowSpan > 1 || columnSpan > 1) table.MergeCells(wordRow, cell.ColumnIndex, rowSpan, columnSpan);
            }
        }

        internal static int[] BuildColumnWeights(IReadOnlyList<PdfCore.PdfLogicalTableColumn> columns) {
            bool horizontalProgression = PdfCore.PdfTableColumnGeometry.HasHorizontalProgression(
                columns,
                static column => column.VisualBounds,
                fallback: true);
            double[] widths = columns
                .Select(column => PdfCore.PdfTableColumnGeometry.GetProgressionLength(column, horizontalProgression))
                .ToArray();
            double total = widths.Where(IsFinitePositive).Sum();
            if (!IsFinitePositive(total)) {
                return Enumerable.Repeat(1, columns.Count).ToArray();
            }

            return widths
                .Select(width => IsFinitePositive(width)
                    ? Math.Max(1, (int)Math.Round(width / total * 10_000D))
                    : 1)
                .ToArray();
        }

        /// <summary>
        /// A source column sized to its glyphs ("#" holding "10") becomes too narrow once Word adds cell margins, and its
        /// words and figures break inside. Each column gets room for its longest word, taken from the wider columns.
        /// </summary>
        internal static int[] ApplyMinimumColumnWeights(int[] weights, PdfCore.PdfLogicalTableData data, double tableWidth, double fontSize) {
            const double CharacterWidth = 0.6D;
            const double CellMarginPoints = 12D;
            long total = weights.Sum(static weight => (long)weight);
            if (total <= 0 || weights.Length != data.Columns.Count || !IsFinitePositive(tableWidth)) return weights;
            var minimum = new double[weights.Length];
            for (int columnIndex = 0; columnIndex < weights.Length; columnIndex++) {
                int longest = LongestWord(data.Columns[columnIndex]);
                foreach (IReadOnlyList<string> row in data.Rows) {
                    if (columnIndex < row.Count) longest = Math.Max(longest, LongestWord(row[columnIndex]));
                }
                minimum[columnIndex] = (Math.Min(longest, 24) * fontSize * CharacterWidth + CellMarginPoints) / tableWidth * total;
            }
            double[] adjusted = weights.Select(static weight => (double)weight).ToArray();
            if (minimum.Sum() >= total) {
                adjusted = minimum;
            } else {
                // Widening one column can push the next one below its minimum.
                var widened = new bool[weights.Length];
                for (bool changed = true; changed;) {
                    changed = false;
                    double free = total, wide = 0D;
                    for (int index = 0; index < weights.Length; index++) {
                        if (widened[index]) free -= minimum[index]; else wide += weights[index];
                    }
                    for (int index = 0; index < weights.Length; index++) {
                        adjusted[index] = widened[index] ? minimum[index] : weights[index] / wide * free;
                        if (widened[index] || adjusted[index] >= minimum[index]) continue;
                        widened[index] = changed = true;
                    }
                }
            }
            double adjustedTotal = adjusted.Sum();
            return adjusted.Select(weight => Math.Max(1, (int)Math.Round(weight / adjustedTotal * total))).ToArray();
        }

        private static double GetTableFontSize(IReadOnlyList<IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?>>? styles, double typographyScale) {
            double largest = styles == null ? 0D : styles.SelectMany(static row => row).Max(static style => style?.FontSize) ?? 0D;
            return ScaleEditableFontSize(largest > 0D ? largest : DefaultEditableTableFontSizePoints, typographyScale);
        }

        private static int LongestWord(string? text) {
            if (string.IsNullOrEmpty(text)) return 0;
            int longest = 0, current = 0;
            for (int index = 0; index < text!.Length; index++) {
                // A currency sign set apart from its figure stays on the figure's line.
                if (char.IsWhiteSpace(text[index]) && !(index > 0 && char.GetUnicodeCategory(text[index - 1]) == UnicodeCategory.CurrencySymbol)) { current = 0; continue; }
                // A row of leader dots can break anywhere.
                if (text[index] == '.' && index > 0 && text[index - 1] == '.') { current = 0; continue; }
                current++;
                if (current > longest) longest = current;
            }
            return longest;
        }

        private static bool IsFinitePositive(double value) =>
            value > 0D && !double.IsNaN(value) && !double.IsInfinity(value);

        private static IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?>? GetRowStyles(
            IReadOnlyList<IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?>>? styles,
            int sourceRowIndex) =>
            styles != null && sourceRowIndex >= 0 && sourceRowIndex < styles.Count ? styles[sourceRowIndex] : null;

        private static void WriteRow(
            WordTableRow row,
            IReadOnlyList<string> values,
            PdfCore.PdfLogicalTableData data,
            bool alignNumericColumns,
            PdfCore.PdfLineBreakWords? words,
            double typographyScale,
            IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?>? styles = null) {
            IReadOnlyList<WordTableCell> cells = row.Cells;
            for (int columnIndex = 0; columnIndex < cells.Count; columnIndex++) {
                string value = columnIndex < values.Count ? values[columnIndex] : string.Empty;
                WordParagraph paragraph = cells[columnIndex].AddParagraph(ToWordText(words?.JoinDividedWords(value) ?? value), removeExistingParagraphs: true);
                ApplyCompactSpacing(paragraph);
                PdfCore.PdfLogicalTableCellStyle? style = styles != null && columnIndex < styles.Count ? styles[columnIndex] : null;
                if (style?.FontSize is double sourceFontSize && sourceFontSize > 0D) {
                    paragraph.FontSize = OfficeLength.Points(ScaleEditableFontSize(sourceFontSize, typographyScale));
                } else if (typographyScale != 1D) {
                    paragraph.FontSize = OfficeLength.Points(ScaleEditableFontSize(DefaultEditableTableFontSizePoints, typographyScale));
                }
                if (style != null) ApplyCellStyle(cells[columnIndex], paragraph, style);
                if (alignNumericColumns && data.IsNumericColumn(columnIndex)) {
                    paragraph.Alignment = OfficeAlignment.Right;
                }
            }
        }

        /// <summary>
        /// Carries the source cell fill and text styling. The fill and text colour travel together so light text
        /// written on a dark source fill stays readable.
        /// </summary>
        private static void ApplyCellStyle(WordTableCell cell, WordParagraph paragraph, PdfCore.PdfLogicalTableCellStyle style) {
            if (style.FillColor.HasValue) {
                cell.ShadingFillValue = style.FillColor.Value.ToRgbHex();
            }
            if (paragraph.Text.Length == 0) return;
            if (style.IsBold) paragraph.Bold();
            if (style.IsItalic) paragraph.Italic();
            if (style.TextColor.HasValue && style.TextColor.Value.A > 0 && !IsBlack(style.TextColor.Value)) {
                paragraph.Color(style.TextColor.Value);
            }
            string? fontFamily = PdfCore.PdfFontFamilyNames.ToFamilyName(style.FontName);
            if (!string.IsNullOrWhiteSpace(fontFamily)) paragraph.FontFamily(fontFamily!);
        }

        private static bool IsBlack(OfficeIMO.OfficeColor color) => color.R == 0 && color.G == 0 && color.B == 0;

        private static bool IsNearWhite(OfficeIMO.OfficeColor color) =>
            0.2126D * color.R + 0.7152D * color.G + 0.0722D * color.B >= 0.88D * 255D;

        /// <summary>
        /// Rebuilds a form widget as a Word content control: check boxes stay check boxes, choices become drop-down
        /// lists and text fields become text controls holding the current value. Widgets on the same source row share
        /// one paragraph, so a form keeps its rows instead of growing one paragraph per field.
        /// </summary>
        private static WordParagraph? AddFormWidget(
            WordDocument document,
            PdfCore.PdfLogicalFormWidget widget,
            PdfWordExportOptions options,
            WordParagraph? rowParagraph) {
            PdfCore.PdfFormField field = widget.Field;
            if (field.IsPushButton || widget.IsHidden || widget.IsInvisible) return null;
            string alias = GetFormFieldLabel(field);
            WordParagraph paragraph = rowParagraph ?? document.AddParagraph();
            if (rowParagraph == null) {
                ApplySourceParagraphSpacing(paragraph, options);
            } else {
                paragraph.AddText(" ");
            }
            if (field.IsButtonField) {
                bool isChecked = !string.IsNullOrEmpty(widget.AppearanceState) &&
                    !string.Equals(widget.AppearanceState, "Off", StringComparison.Ordinal);
                paragraph.AddCheckBox(isChecked, alias, field.Name);
            } else if (field.IsChoiceField && field.HasOptions) {
                var items = field.Options.Select(static option => option.DisplayText).Where(static text => !string.IsNullOrEmpty(text)).Distinct().ToArray();
                string[] selected = (field.HasSelectedOptions ? field.SelectedOptions.Select(static option => option.DisplayText) : field.Values)
                    .Where(static text => !string.IsNullOrEmpty(text)).ToArray();
                if (selected.Length > 1) {
                    // A Word list holds one choice, so a field with several keeps them as text.
                    paragraph.AddStructuredDocumentTag(ToWordText(string.Join(", ", selected)), ToWordText(alias), ToWordText(field.Name));
                } else if (selected.Length == 1 && !items.Contains(selected[0])) {
                    // A value typed into an editable list.
                    string typed = ToWordText(selected[0]);
                    paragraph.AddComboBox(items.Concat(new[] { typed }), alias, field.Name, typed);
                } else if (items.Length > 0) {
                    WordDropDownList list = paragraph.AddDropDownList(items, alias, field.Name);
                    if (selected.Length == 1) list.SelectedValue = selected[0];
                } else {
                    paragraph.AddStructuredDocumentTag(ToWordText(GetFormFieldText(field)), ToWordText(alias), ToWordText(field.Name));
                }
            } else {
                paragraph.AddStructuredDocumentTag(ToWordText(GetFormFieldText(field)), ToWordText(alias), ToWordText(field.Name));
            }
            return paragraph;
        }

        private static string GetFormFieldText(PdfCore.PdfFormField field) {
            string? value = field.IsPassword ? null : field.IsRichText && !string.IsNullOrEmpty(field.RichValuePlainText) ? field.RichValuePlainText : field.Value;
            // An empty control would be invisible; keep a short blank the reader can click into.
            return string.IsNullOrEmpty(value) ? new string('\u2002', 8) : value!;
        }

        private static string GetFormFieldLabel(PdfCore.PdfFormField field) {
            if (!string.IsNullOrWhiteSpace(field.AlternateName)) return field.AlternateName!.Trim();
            string? name = field.PartialName ?? field.Name;
            if (string.IsNullOrWhiteSpace(name)) return "Form field";
            // Generated names such as "f1_01[0]" carry no meaning for a reader beyond the field itself.
            return name!.Trim();
        }

    }
}
