using System.Data;

namespace OfficeIMO.Reporting.Model;

internal static partial class ReportPaginator {
    internal static IReadOnlyList<ReportPage> Paginate(IReadOnlyList<ReportSection> sections, ReportScope scope, int maxPages,
        CancellationToken cancellationToken, List<ReportFlowSection>? flow = null) {
        var pages = new List<ReportPage>();
        var deferredBands = new List<DeferredPageBands>();
        int logicalPages = 0;
        foreach (var section in sections) {
            logicalPages = AddSection(section, scope.ForSection(section), pages, deferredBands, logicalPages, maxPages, cancellationToken, flow);
        }

        foreach (var deferred in deferredBands) PlaceDeferredPageBands(pages, deferred,
            scope.ForSection(deferred.Section), logicalPages, cancellationToken);
        PlaceSectionBackgroundsBelowAnchoredDrawings(pages, scope, cancellationToken);

        return pages;
    }

    private static void PlaceSectionBackgroundsBelowAnchoredDrawings(List<ReportPage> pages, ReportScope scope, CancellationToken token) {
        for (int index = 0; index < pages.Count; index++) {
            token.ThrowIfCancellationRequested();
            var page = pages[index];
            if (page.LeadingAnchoredDrawings == 0 || !page.Items.Any(IsSectionBackground)) continue;
            // Deferred page bands are already present, so their backgrounds join the same paint layer as the body fills.
            scope.SpendWork(2L * page.Items.Count);
            var items = page.Items.Where(IsSectionBackground).Concat(page.Items.Where(item => !IsSectionBackground(item))).ToArray();
            pages[index] = page with { Items = items, LeadingAnchoredDrawings = 0 };
        }

        static bool IsSectionBackground(PlacedReportItem item) => item is PlacedReportFilledBox {
            IsSectionBackground: true, IsInlineSectionBackground: false
        };
    }

    private static int AddSection(ReportSection section, ReportScope scope, List<ReportPage> pages,
        List<DeferredPageBands> deferredBands, int logicalPages, int maxPages, CancellationToken cancellationToken,
        List<ReportFlowSection>? flow) {
        RequirePageAvailable();
        double width = section.MeasurementWidth;
        double height = section.Height - section.TopMargin - section.BottomMargin;
        var items = new List<PlacedReportItem>();
        var boxes = section.SpanningBoxes is { Count: > 0 } ? new ReportSpanningBoxPlacement(section, pages.Count) : null;
        var pageLines = section.PageVerticalLines is { Count: > 0 } lines ? new ReportPageVerticalLinePlacement(lines) : null;
        var pageBands = section.PageBands;
        string? headerDataset = pageBands?.HeaderRecordDataset;
        bool headerUsesRecord = headerDataset is not null;
        bool footerUsesRecord = pageBands?.FooterRecordDataset is not null;
        DataRow? headerRecord = headerDataset is null ? null : scope.Dataset(headerDataset).FirstOrDefault();
        DataRow? lastRecord = null;
        bool firstHeaderNeedsPageCount = pageBands?.FirstPageHeaderRequiresPageCount == true;
        bool headerNeedsPageCount = pageBands?.HeaderRequiresPageCount == true;
        bool headerVisibilityUsesPage = pageBands?.Header.Any(item => item is ReportPositionedBandItem { VisibilityDependsOnPage: true }) == true;
        bool measureHeaderPerPage = headerUsesRecord || headerNeedsPageCount || headerVisibilityUsesPage;
        bool pageScopeRequired = pageBands?.RequiresPageScope == true || firstHeaderNeedsPageCount || headerNeedsPageCount || headerVisibilityUsesPage;
        bool footerNeedsPageCount = pageBands?.FooterRequiresPageCount == true;
        int pageNumber = ++logicalPages;
        bool restartOnNextPage = false;
        int horizontalPage = 1;
        bool firstLogicalPage = true;
        int firstPageIndex = pages.Count;
        var pageScope = pageScopeRequired ? scope.ForPage(pageNumber) : scope;
        DeferredHeader? deferredHeader = null;
        var firstHeader = MeasureHeader(pageBands?.FirstPageHeader, firstHeaderNeedsPageCount);
        var flowSection = flow is null ? null : new ReportFlowSection(section, firstHeader, scope, cancellationToken);
        if (flowSection is not null) flow!.Add(flowSection);
        var header = measureHeaderPerPage ? firstHeader : MeasurePageBands(pageBands?.Header, pageScope, width, height, cancellationToken);
        var footer = footerNeedsPageCount || footerUsesRecord
            ? ReserveFixedBands(pageBands!.Footer, "Footer", pageScope, width, height, cancellationToken)
            : MeasurePageBands(pageBands?.Footer, pageScope, width, height, cancellationToken);
        double bodyBottom = height - footer.Height;
        double bodyCapacity = bodyBottom - header.Height;
        if (bodyCapacity < 0 || firstHeader.Height > bodyBottom) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "The page header and footer exceed the printable page area.");
        }
        if (firstHeader.UnderlayBottom > bodyBottom + .001) {
            throw new ReportException("REPORT_UNDERLAY_OVERFLOW", "Report header", "The report header underlay exceeds the printable area above the page footer.");
        }
        double used = firstHeader.Height;
        double headerBottom = firstHeader.Height;
        double designBottom = 0;
        // Logical height of the body bands placed so far, without page furniture or page-break remainders.
        double flowed = 0;

        ReportBand MeasureHeader(IReadOnlyList<ReportItem>? entries, bool needsPageCount) {
            var headerScope = pageScope.WithRecord(headerRecord);
            deferredHeader = needsPageCount ? ReserveHeader(entries!, headerScope, width, height, cancellationToken) : null;
            return deferredHeader?.Placeholder ?? MeasurePageBands(entries, headerScope, width, height, cancellationToken);
        }

        void RequirePageAvailable() {
            if (pages.Count >= maxPages) {
                throw ReportLimit.Exceeded("REPORT_PAGE_LIMIT", nameof(ReportData.MaxPages), maxPages, "Page", $"The report exceeds {maxPages} pages.");
            }
        }

        void EndPage(bool isLastPage = false) {
            bool isFirstPage = pages.Count == firstPageIndex;
            bool captureFlowFooter = flowSection is not null && (footerUsesRecord ? isLastPage : isFirstPage);
            DataRow? footerRecord = footerUsesRecord ? lastRecord : null;
            if (deferredHeader is not null || footerNeedsPageCount || pageBands?.HasDeferredDetailText == true) {
                deferredBands.Add(new DeferredPageBands(section, pages.Count, pageNumber, horizontalPage, width, height, bodyBottom,
                    deferredHeader, headerRecord, footerNeedsPageCount, footerRecord, isFirstPage,
                    isFirstPage ? flowSection : null, captureFlowFooter ? flowSection : null));
            }
            if (!footerNeedsPageCount) {
                var placedFooter = footerUsesRecord
                    ? MeasureReservedFooter(section, pageScope.ForPageFooter(footerRecord), width, height, bodyBottom, cancellationToken)
                    : footer;
                if (captureFlowFooter) flowSection!.SetFooter(placedFooter, scope, cancellationToken);
                Append(items, horizontalPage == 1 ? placedFooter : HorizontalFurniture(placedFooter), section, bodyBottom, scope, repeat: true);
            }
            int itemCount = items.Count;
            pageLines?.EndPage(items, section, headerBottom, footer.Height > 0 ? bodyBottom : null, scope, cancellationToken);
            pages.Add(new ReportPage(section.Width, section.Height, items.ToArray(), section.UseStandardFontMetrics) {
                UseRdlTextMetrics = section.UseRdlTextMetrics,
                LeadingAnchoredDrawings = items.Count - itemCount
            });
            boxes?.EndPage(headerBottom, bodyBottom);
            items.Clear();
        }

        void StartPage(int horizontal = 1, bool restartNumbering = false, DataRow? record = null,
            IEnumerable<ReportBand>? repeatedGroupHeaders = null) {
            EndPage();
            RequirePageAvailable();
            horizontalPage = horizontal;
            if (horizontal == 1) {
                logicalPages++;
                pageNumber = restartNumbering || restartOnNextPage ? 1 : pageNumber + 1;
                restartOnNextPage = false;
                firstLogicalPage = false;
                if (headerUsesRecord) headerRecord = record ?? lastRecord ?? headerRecord;
            }
            if (pageScopeRequired) pageScope = scope.ForPage(pageNumber, horizontal: horizontal);
            if (!footerNeedsPageCount && !footerUsesRecord && pageScopeRequired) {
                footer = MeasurePageBands(pageBands?.Footer, pageScope, width, height, cancellationToken);
            } else if (footerNeedsPageCount && !footerUsesRecord && pageBands!.Footer.All(item => item is ReportPositionedBandItem { ReservesMeasuredHeight: true })) {
                footer = ReserveFixedBands(pageBands.Footer, "Footer", pageScope, width, height, cancellationToken);
            }
            bodyBottom = height - footer.Height;
            var nextHeader = pageScopeRequired || headerUsesRecord
                ? MeasureHeader(firstLogicalPage ? pageBands?.FirstPageHeader : pageBands?.Header,
                    firstLogicalPage ? firstHeaderNeedsPageCount : headerNeedsPageCount)
                : firstLogicalPage ? firstHeader : header;
            if (horizontal > 1) nextHeader = HorizontalFurniture(nextHeader);
            if (horizontal == 1) {
                header = nextHeader;
                bodyCapacity = bodyBottom - header.Height;
            }
            if (nextHeader.Height > bodyBottom + 0.001) {
                throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "The page header and footer exceed the printable page area.");
            }
            Append(items, nextHeader, section, 0, scope, repeat: true);
            pageLines?.Record(nextHeader, 0);
            used = headerBottom = nextHeader.Height;
            if (repeatedGroupHeaders is not null) {
                foreach (var groupHeader in repeatedGroupHeaders) {
                    cancellationToken.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    Append(items, groupHeader, section, used, scope, repeat: true);
                    used += groupHeader.Height;
                }
            }
        }

        void Place(ReportBand band, bool printAtPageBottom = false, ReportPositionedBandItem? pageScopedBand = null,
            double samePageGap = 0) {
            scope.SpendWork(1);
            bool breakBefore = band.PageBreak != ReportPageBreak.None && !TrySkipBreakOnBlankPage(band);
            double required = Math.Max(band.Height, band.KeepHeight);
            if (horizontalPage > 1 || breakBefore || used + samePageGap + required > bodyBottom + 0.001) {
                double remaining = bodyBottom - used;
                bool firstPageMayHaveLessSpace = firstLogicalPage && (measureHeaderPerPage || bodyCapacity > remaining + .001);
                bool alreadyOnEmptyPage = band.Continuation is { } parts && horizontalPage == 1 && !breakBefore
                    && used <= headerBottom + .001 && band.Height > bodyCapacity + .001
                    && (!firstPageMayHaveLessSpace || parts.Cuts[0].Height + parts.TopOffset <= remaining + .001);
                if (!alreadyOnEmptyPage) {
                    StartPage(restartNumbering: breakBefore && band.PageBreak == ReportPageBreak.BeforeBandAndRestartNumbering, record: band.Record,
                        repeatedGroupHeaders: band.RepeatedGroupHeaders);
                }
                if (band.Continuation is { } continuation && used + band.Height > bodyBottom + .001) {
                    PlaceContinuation(band, continuation);
                    return;
                }
                EnsureBandFitsBody(band.Height);
            } else {
                used += samePageGap;
            }
            if (pageScopedBand is not null) {
                // The authored height determines where the band fits. Resolve its page fields only after choosing that page.
                band = pageScopedBand.Measure(scope.ForPage(pageNumber, horizontal: horizontalPage), width, band.Height,
                    cancellationToken).Single();
                flowSection?.Add(band, scope, cancellationToken);
            }
            if (printAtPageBottom && band.Height > 0) {
                used = Math.Max(used, bodyBottom - band.Height);
            }
            PaintBand(band);
        }

        // A break before a band on a page with nothing on it, no header, body or footer, would only emit a blank page.
        // A page that shows any furniture keeps the break: the furniture is printed output, and the band still starts
        // a new page after it.
        bool TrySkipBreakOnBlankPage(ReportBand band) {
            if (horizontalPage != 1 || used > .001 || items.Count != 0 || footer.Height > 0 || footer.Items.Count != 0
                || deferredHeader?.PaintsLater == true) {
                return false;
            }
            if (band.PageBreak == ReportPageBreak.BeforeBandAndRestartNumbering) {
                pageNumber = 1;
                restartOnNextPage = false;
                if (pageScopeRequired) pageScope = scope.ForPage(pageNumber, horizontal: horizontalPage);
            }
            return true;
        }

        void PlaceDetailColumns(ReportPositionedDetails details, ReportDetailColumns columns, double measuringHeight) {
            int columnsPerRow = columns.Count(width);
            var rowItems = new List<PlacedReportItem>();
            int column = 0;
            double rowHeight = 0;
            double gap = 0;
            double labelHeight = 0;
            DataRow? record = null;
            foreach (var detail in details.Measure(scope, width, measuringHeight, cancellationToken)) {
                // All the sections for a record share a column. A blank
                // section still reserves its authored space within the label.
                if (column == 0 || !ReferenceEquals(detail.Record, record)) {
                    if (column == columnsPerRow) PlaceRow();
                    record = detail.Record;
                    labelHeight = 0;
                    column++;
                }
                flowSection?.Add(detail, scope, cancellationToken);
                scope.SpendWork(1L + detail.Items.Count);
                double left = (column - 1) * columns.Pitch;
                foreach (var item in detail.Items) {
                    cancellationToken.ThrowIfCancellationRequested();
                    rowItems.Add(item with { Rectangle = item.Rectangle with {
                        Left = item.Rectangle.Left + left, Top = item.Rectangle.Top + labelHeight
                    } });
                }
                labelHeight += detail.Height;
                rowHeight = Math.Max(rowHeight, labelHeight);
            }
            if (column != 0) PlaceRow();

            void PlaceRow() {
                Place(new ReportBand(rowHeight, rowItems), samePageGap: gap);
                rowItems.Clear();
                column = 0;
                rowHeight = 0;
                gap = columns.VerticalGap;
            }
        }

        void PaintBand(ReportBand band) {
            double pageTop = section.TopMargin + used;
            if (band.Items.Any(item => item is PlacedReportRule rule
                && pageTop + rule.Rectangle.Top + 0.001 < rule.Thickness / 2)) {
                throw new ReportException("REPORT_BAND_OVERFLOW", "Horizontal rule", "The rule exceeds the physical page.");
            }
            boxes?.Record(band, used, pages.Count);
            pageLines?.Record(band, used);
            Append(items, band, section, used, scope);
            used += band.Height;
            flowed += band.Height;
            restartOnNextPage |= band.RestartPageNumberAfter;
            if ((headerUsesRecord || footerUsesRecord) && band.Record is { } placedRecord) lastRecord = placedRecord;
        }

        void PlaceContinuation(ReportBand band, ReportBandContinuation continuation) {
            if (pageLines is not null || section.SpanningBoxes?.Any(box => box is not ReportHeaderSpanningBox) == true) {
                throw new ReportException("REPORT_SUBREPORT_OVERFLOW", continuation.Location,
                    "A continuing child cannot share a report section with drawings that span the page body.");
            }
            int cutIndex = 0;
            int firstItem = 0;
            double top = 0;
            while (used + band.Height - top > bodyBottom + .001) {
                cancellationToken.ThrowIfCancellationRequested();
                double limit = top + bodyBottom - used + .001 - continuation.TopOffset;
                int firstCut = cutIndex;
                while (cutIndex < continuation.Cuts.Count && continuation.Cuts[cutIndex].Height <= limit) cutIndex++;
                if (cutIndex == firstCut) {
                    throw new ReportException("REPORT_SUBREPORT_OVERFLOW", continuation.Location,
                        "An indivisible portion of the child exceeds the available report page area.");
                }
                var cut = continuation.Cuts[cutIndex - 1];
                PaintPortion(cut.Height + continuation.TopOffset, cut.ItemCount);
                StartPage(record: band.Record, repeatedGroupHeaders: band.RepeatedGroupHeaders);
            }
            PaintPortion(band.Height, band.Items.Count);

            void PaintPortion(double bottom, int endItem) {
                var portion = new PlacedReportItem[endItem - firstItem];
                for (int i = firstItem; i < endItem; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    var item = band.Items[i];
                    portion[i - firstItem] = item with { Rectangle = item.Rectangle with { Top = item.Rectangle.Top - top } };
                }
                scope.SpendWork(portion.Length + 1L);
                PaintBand(new ReportBand(bottom - top, portion) { Record = band.Record });
                top = bottom;
                firstItem = endItem;
            }
        }

        void EnsureBandFitsBody(double bandHeight) {
            if (used + bandHeight > bodyBottom + 0.001) {
                throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "A report band is taller than the available page area.");
            }
        }

        void PlaceCrossTab(ReportCrossTabItem matrix) {
            if (section.HasAnchoredDrawings) {
                throw new ReportException("REPORT_CROSS_TAB_LAYOUT", "Page", "The cross-tab cannot share a section with anchored drawings.");
            }
            var values = matrix.Evaluate(scope, cancellationToken);
            var following = matrix.FollowingPageHeader;
            var followingBand = MeasurePageBands(following?.Items, scope, width, height, cancellationToken);
            if (following is not null) {
                followingBand = followingBand with {
                    Items = followingBand.Items.Select(item => item is PlacedReportText text
                        ? text with { FitSingleLineWidth = true } : item).ToArray()
                };
            }
            double gapAfterRows = following?.Gap ?? 0;
            double spaceAfterRows = gapAfterRows + followingBand.Height;
            int rows = matrix.RowCount(values);
            if (matrix.Layout.KeepOnFirstPage && (!firstLogicalPage ||
                used + matrix.HeaderHeight + rows * matrix.RowHeight + spaceAfterRows > bodyBottom + .001)) {
                throw new ReportException("REPORT_CROSS_TAB_VERTICAL", matrix.Name,
                    "The complete report-header matrix does not fit on the first page.");
            }
            int start = 0;
            do {
                cancellationToken.ThrowIfCancellationRequested();
                double minimum = matrix.HeaderHeight + (rows == 0 ? 0 : matrix.RowHeight) + spaceAfterRows;
                if (horizontalPage > 1 || used + minimum > bodyBottom + 0.001) StartPage();
                if (used + minimum > bodyBottom + 0.001) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Cross-tab", "A cross-tab header and row exceed the printable page height.");
                }
                double top = used;
                int count = (int)Math.Min(Math.Floor((bodyBottom - top - matrix.HeaderHeight - spaceAfterRows + 0.001)
                    / matrix.RowHeight), rows - start);
                if (count < 0 || count == 0 && start < rows) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Cross-tab", "The cross-tab row does not fit on the page.");
                }
                int tile = 1;
                foreach (var columns in matrix.PageColumns(values, width)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (tile > 1) StartPage(tile);
                    if (used > top + 0.001 || top + matrix.HeaderHeight + count * matrix.RowHeight + spaceAfterRows > bodyBottom + 0.001) {
                        throw new ReportException("REPORT_CROSS_TAB_LAYOUT", "Page", "Horizontal page furniture overlaps the cross-tab.");
                    }
                    used = top;
                    if (matrix.Layout.Hierarchy is { } hierarchy) {
                        var band = matrix.MeasureHierarchyPage(values, hierarchy, columns, start, count, scope, cancellationToken);
                        Append(items, band, section, used, scope);
                        used += band.Height;
                    } else {
                        AddRow(-1);
                        for (int row = start; row < start + count; row++) AddRow(row);
                    }
                    if (following is not null) {
                        var visible = tile == 1 ? followingBand : HorizontalFurniture(followingBand);
                        Append(items, visible, section, used + gapAfterRows, scope, repeat: true);
                        used += spaceAfterRows;
                    }
                    tile++;

                    void AddRow(int row) {
                        var band = matrix.MeasureRow(values, row, columns, scope, cancellationToken);
                        Append(items, band, section, used, scope);
                        used += band.Height;
                    }
                }
                start += count;
                if (start < rows) StartPage();
            } while (start < rows);
            if (following?.TrailingSpace is { } space) {
                // All horizontal tiles share one vertical cursor. Blank sections can
                // use the space below the final row without forcing another tile.
                int records = scope.Dataset(matrix.Definition.Dataset).Count;
                for (int i = 0; i < records; i++) AdvanceBlankBand(space.DetailHeight);
                AdvanceBlankBand(space.FooterHeight);

                void AdvanceBlankBand(double bandHeight) {
                    cancellationToken.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    if (used + bandHeight > bodyBottom + .001) {
                        StartPage();
                        // These trailing sections are qualified only with blank page
                        // headers. The gap belongs to the matrix, not later pages.
                        used += followingBand.Height;
                        EnsureBandFitsBody(bandHeight);
                    }
                    used += bandHeight;
                }
            }
            if (flowSection is not null) {
                foreach (var band in matrix.Measure(scope, width, double.PositiveInfinity, cancellationToken)) {
                    flowSection.Add(band, scope, cancellationToken);
                }
            }
        }

        void PlaceKeptGroups(ReportPositionedGroupItem groups, double measuringHeight) {
            bool firstPrintableGroup = true;
            foreach (var group in groups.MeasureGroups(scope, width, measuringHeight, cancellationToken)) {
                bool firstGroupOnFirstPage = firstPrintableGroup && firstLogicalPage;
                // Look ahead only until the group fills the remaining space. Keep the measured prefix for placement.
                List<ReportBand>? pending = horizontalPage == 1 && (firstGroupOnFirstPage || used > headerBottom + .001) ? new() : null;
                double remaining = bodyBottom - used + .001;
                foreach (var band in group) {
                    if (band.Height > 0) firstPrintableGroup = false;
                    if (pending is null) {
                        PlaceGroupBand(band);
                        continue;
                    }
                    scope.SpendWork(1);
                    pending.Add(band);
                    remaining -= band.Height;
                    if (band.PageBreak == ReportPageBreak.None && remaining >= 0) continue;
                    if (band.PageBreak == ReportPageBreak.None) {
                        if (firstGroupOnFirstPage) {
                            throw new ReportException("REPORT_GROUP_FIRST_PAGE_UNQUALIFIED", groups.Dataset,
                                "The first group exceeds the available space and its first-page keep-together option is unqualified.");
                        }
                        StartPage(record: pending[0].Record);
                        EnsureBandFitsBody(pending.FirstOrDefault(measured => measured.Height > 0)?.Height ?? 0);
                    }
                    foreach (var measured in pending) PlaceGroupBand(measured);
                    pending = null;
                }
                if (pending is not null) {
                    foreach (var measured in pending) PlaceGroupBand(measured);
                }
            }

            void PlaceGroupBand(ReportBand band) {
                flowSection?.Add(band, scope, cancellationToken);
                Place(band);
            }
        }

        Append(items, firstHeader, section, 0, scope);
        boxes?.Record(firstHeader, 0, pages.Count);
        pageLines?.Record(firstHeader, 0);
        foreach (var (item, gap) in BodyItems(section, cancellationToken)) {
            if (gap > 0) {
                Place(ReportBand.Space(gap));
            }

            if (item is ReportCrossTabItem matrix) {
                PlaceCrossTab(matrix);
            } else if (item is ReportPositionedBandItem { EvaluateOnPlacementPage: true } pageScopedBand) {
                Place(ReportBand.Space(pageScopedBand.Rectangle.Height) with { PageBreak = pageScopedBand.PageBreakBefore },
                    pageScopedBand.PrintAtPageBottom, pageScopedBand);
            } else {
                double measuringHeight = measureHeaderPerPage ? height : Math.Max(bodyCapacity, bodyBottom - firstHeader.Height);
                if (item is ReportPositionedDetails { Columns: { } columns } details) {
                    PlaceDetailColumns(details, columns, measuringHeight);
                } else if (item is ReportPositionedGroupItem { KeepTogether: true } grouped) {
                    PlaceKeptGroups(grouped, measuringHeight);
                } else {
                    foreach (var band in item.Measure(scope, width, measuringHeight, cancellationToken)) {
                        flowSection?.Add(band, scope, cancellationToken);
                        Place(band, item is ReportPositionedBandItem { PrintAtPageBottom: true });
                    }
                }
            }

            designBottom = item.Rectangle.Top + item.Rectangle.Height;
        }

        double trailingSpace = section.BodyHeight - designBottom;
        if (section.ConsumeContainerWhitespace) trailingSpace -= Math.Max(0, flowed - designBottom);
        if (horizontalPage == 1 && trailingSpace > 0) {
            Place(ReportBand.Space(trailingSpace));
        }

        EndPage(isLastPage: true);
        boxes?.Place(pages, scope, cancellationToken);
        return logicalPages;
    }

    internal static IEnumerable<(ReportItem Item, double Gap)> BodyItems(ReportSection section, CancellationToken token) {
        double designBottom = 0;
        foreach (var item in section.Items.OrderBy(item => item.Rectangle.Top)) {
            token.ThrowIfCancellationRequested();
            double top = item.Rectangle.Top;
            if (top + 0.001 < designBottom) {
                throw new ReportException("REPORT_OVERLAPPING_BANDS", "Body",
                    "Overlapping top-level report bands require a different layout profile.");
            }
            yield return (item, top - designBottom);
            designBottom = top + item.Rectangle.Height;
        }
    }

    private static void Append(List<PlacedReportItem> items, ReportBand band, ReportSection section, double top,
        ReportScope scope, bool repeat = false) {
        foreach (var item in band.Items) {
            if (repeat) scope.SpendWork(item.PlacementWork);
            var position = item.Rectangle;
            items.Add(item with { Rectangle = position with {
                Left = section.LeftMargin + position.Left,
                Top = section.TopMargin + top + position.Top,
                Width = item is PlacedReportFilledBox { IsSectionBackground: true, IsInlineSectionBackground: false }
                    ? section.PrintableWidth : position.Width,
            } });
        }
    }

    private static ReportBand HorizontalFurniture(ReportBand band) =>
        band with { Items = band.Items.Where(item => item.RepeatOnHorizontalPages).ToArray() };

    internal static ReportBand MeasurePageBands(IReadOnlyList<ReportItem>? items, ReportScope scope, double width,
        double height, CancellationToken cancellationToken) {
        if (items is null || items.Count == 0) return ReportBand.Space(0);
        var stack = new PageBandStack();
        foreach (var item in items) {
            foreach (var band in item.Measure(scope, width, height - stack.Height, cancellationToken)) {
                stack.Add(band);
            }
        }
        return stack.Build();
    }
}
