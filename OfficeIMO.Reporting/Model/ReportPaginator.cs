using System.Data;

namespace OfficeIMO.Reporting.Model;

internal static partial class ReportPaginator {
    internal static IReadOnlyList<ReportPage> Paginate(IReadOnlyList<ReportSection> sections, ReportScope scope, int maxPages,
        CancellationToken cancellationToken, List<ReportFlowSection>? flow = null) {
        var pages = new List<ReportPage>();
        var deferredBands = new List<DeferredPageBands>();
        int logicalPages = 0;
        foreach (var section in sections) {
            logicalPages = AddSection(section, scope, pages, deferredBands, logicalPages, maxPages, cancellationToken, flow);
        }

        foreach (var deferred in deferredBands) PlaceDeferredPageBands(pages, deferred, scope, logicalPages, cancellationToken);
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
        var pageLines = section.PageVerticalLines is { Count: > 0 } lines ? new ReportPageVerticalLinePlacement(section, lines) : null;
        var pageBands = section.PageBands;
        string? headerDataset = pageBands?.HeaderRecordDataset;
        bool headerUsesRecord = headerDataset is not null;
        bool footerUsesRecord = pageBands?.FooterRecordDataset is not null;
        DataRow? headerRecord = headerDataset is null ? null : scope.Dataset(headerDataset).FirstOrDefault();
        DataRow? lastRecord = null;
        bool pageScopeRequired = pageBands?.RequiresPageScope == true;
        bool footerNeedsPageCount = pageBands?.FooterRequiresPageCount == true;
        int pageNumber = ++logicalPages;
        bool restartOnNextPage = false;
        int horizontalPage = 1;
        bool firstLogicalPage = true;
        int firstPageIndex = pages.Count;
        var pageScope = pageScopeRequired ? scope.ForPage(pageNumber) : scope;
        var firstHeaderScope = pageScope.WithRecord(headerRecord);
        var reservedFirstHeader = pageBands?.FirstPageHeaderRequiresPageCount == true
            ? ReserveFixedBands(pageBands.FirstPageHeader, "Header", firstHeaderScope, cancellationToken) : null;
        var reservedHeader = !headerUsesRecord && pageBands?.HeaderRequiresPageCount == true
            ? ReserveFixedBands(pageBands.Header, "Header", scope, cancellationToken) : null;
        var firstHeader = reservedFirstHeader ?? MeasurePageBands(pageBands?.FirstPageHeader, firstHeaderScope, width, height, cancellationToken);
        var flowSection = flow is null ? null : new ReportFlowSection(section, firstHeader, scope, cancellationToken);
        if (flowSection is not null) flow!.Add(flowSection);
        var header = headerUsesRecord ? firstHeader : reservedHeader ?? MeasurePageBands(pageBands?.Header, pageScope, width, height, cancellationToken);
        var footer = footerNeedsPageCount || footerUsesRecord
            ? ReserveFixedBands(pageBands!.Footer, "Footer", scope, cancellationToken)
            : MeasurePageBands(pageBands?.Footer, pageScope, width, height, cancellationToken);
        double bodyBottom = height - footer.Height;
        double bodyCapacity = bodyBottom - header.Height;
        if (bodyCapacity < 0 || firstHeader.Height > bodyBottom) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "The page header and footer exceed the printable page area.");
        }
        double used = firstHeader.Height;
        double headerBottom = firstHeader.Height;
        double designBottom = 0;

        void RequirePageAvailable() {
            if (pages.Count >= maxPages) {
                throw new ReportException("REPORT_PAGE_LIMIT", "Page", $"The report exceeds {maxPages} pages.");
            }
        }

        void EndPage(bool isLastPage = false) {
            bool isFirstPage = pages.Count == firstPageIndex;
            bool captureFlowFooter = flowSection is not null && (footerUsesRecord ? isLastPage : isFirstPage);
            DataRow? footerRecord = footerUsesRecord ? lastRecord : null;
            var headerDefinition = firstLogicalPage
                ? (pageBands?.FirstPageHeaderRequiresPageCount == true ? pageBands.FirstPageHeader : null)
                : (pageBands?.HeaderRequiresPageCount == true ? pageBands.Header : null);
            if (headerDefinition is not null || footerNeedsPageCount) {
                deferredBands.Add(new DeferredPageBands(section, pages.Count, pageNumber, horizontalPage, width, height, bodyBottom,
                    headerDefinition, headerRecord, footerNeedsPageCount, footerRecord, isFirstPage,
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
            pageLines?.EndPage(items, footer.Height > 0 ? bodyBottom : null, scope, cancellationToken);
            pages.Add(new ReportPage(section.Width, section.Height, items.ToArray(), section.UseStandardFontMetrics) {
                LeadingAnchoredDrawings = items.Count - itemCount
            });
            boxes?.EndPage(headerBottom, bodyBottom);
            items.Clear();
        }

        void StartPage(int horizontal = 1, bool restartNumbering = false, DataRow? record = null) {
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
            }
            bodyBottom = height - footer.Height;
            var reservation = firstLogicalPage ? reservedFirstHeader : reservedHeader;
            var nextHeader = ResolveHeader();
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

            ReportBand ResolveHeader() {
                if (reservation is not null) return reservation;
                if (headerUsesRecord) {
                    var headerScope = pageScope.WithRecord(headerRecord);
                    var entries = firstLogicalPage ? pageBands!.FirstPageHeader : pageBands!.Header;
                    bool deferred = firstLogicalPage ? pageBands.FirstPageHeaderRequiresPageCount : pageBands.HeaderRequiresPageCount;
                    return deferred ? ReserveFixedBands(entries, "Header", headerScope, cancellationToken)
                        : MeasurePageBands(entries, headerScope, width, height, cancellationToken);
                }
                return pageScopeRequired
                    ? MeasurePageBands(firstLogicalPage ? pageBands?.FirstPageHeader : pageBands?.Header,
                        pageScope, width, height, cancellationToken)
                    : firstLogicalPage ? firstHeader : header;
            }
        }

        void Place(ReportBand band, bool printAtPageBottom = false) {
            scope.SpendWork(1);
            if (horizontalPage > 1 || band.PageBreak != ReportPageBreak.None || used + band.Height > bodyBottom + 0.001) {
                StartPage(restartNumbering: band.PageBreak == ReportPageBreak.BeforeBandAndRestartNumbering, record: band.Record);
                if (band.Height > bodyCapacity + 0.001) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "A report band is taller than the available page area.");
                }
            }
            if (printAtPageBottom && band.Height > 0) {
                used = Math.Max(used, bodyBottom - band.Height);
                double pageTop = section.TopMargin + used;
                if (band.Items.Any(item => item is PlacedReportRule rule
                    && pageTop + rule.Rectangle.Top + 0.001 < rule.Thickness / 2)) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Horizontal rule", "The rule exceeds the physical page.");
                }
            }
            boxes?.Record(band, used, pages.Count);
            pageLines?.Record(band, used);
            Append(items, band, section, used, scope);
            used += band.Height;
            restartOnNextPage |= band.RestartPageNumberAfter;
            if ((headerUsesRecord || footerUsesRecord) && band.Record is { } placedRecord) lastRecord = placedRecord;
        }

        void PlaceCrossTab(ReportCrossTabItem matrix) {
            if (section.HasAnchoredDrawings) {
                throw new ReportException("REPORT_CROSS_TAB_LAYOUT", "Page", "The cross-tab cannot share a section with anchored drawings.");
            }
            var values = matrix.Evaluate(scope, cancellationToken);
            int rows = matrix.RowCount(values);
            int start = 0;
            do {
                cancellationToken.ThrowIfCancellationRequested();
                double minimum = matrix.HeaderHeight + (rows == 0 ? 0 : matrix.RowHeight);
                if (horizontalPage > 1 || used + minimum > bodyBottom + 0.001) StartPage();
                if (used + minimum > bodyBottom + 0.001) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Cross-tab", "A cross-tab header and row exceed the printable page height.");
                }
                double top = used;
                int count = (int)Math.Min(Math.Floor((bodyBottom - top - matrix.HeaderHeight + 0.001) / matrix.RowHeight), rows - start);
                if (count < 0 || count == 0 && start < rows) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Cross-tab", "The cross-tab row does not fit on the page.");
                }
                int tile = 1;
                foreach (var columns in matrix.PageColumns(values, width)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (tile > 1) StartPage(tile);
                    if (used > top + 0.001 || top + matrix.HeaderHeight + count * matrix.RowHeight > bodyBottom + 0.001) {
                        throw new ReportException("REPORT_CROSS_TAB_LAYOUT", "Page", "Horizontal page furniture overlaps the cross-tab.");
                    }
                    used = top;
                    AddRow(-1);
                    for (int row = start; row < start + count; row++) AddRow(row);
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
            if (flowSection is not null) {
                foreach (var band in matrix.Measure(scope, width, double.PositiveInfinity, cancellationToken)) {
                    flowSection.Add(band, scope, cancellationToken);
                }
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
            } else {
                double measuringHeight = headerUsesRecord ? height : Math.Max(bodyCapacity, bodyBottom - firstHeader.Height);
                foreach (var band in item.Measure(scope, width, measuringHeight, cancellationToken)) {
                    flowSection?.Add(band, scope, cancellationToken);
                    Place(band, item is ReportPositionedBandItem { PrintAtPageBottom: true });
                }
            }

            designBottom = item.Rectangle.Top + item.Rectangle.Height;
        }

        if (horizontalPage == 1 && section.BodyHeight > designBottom) {
            Place(ReportBand.Space(section.BodyHeight - designBottom));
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
            if (repeat) scope.SpendWork(item is PlacedReportText text ? text.Value.Length + 1 : 1);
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
        var placedItems = new List<PlacedReportItem>();
        List<ReportBandAnchor>? anchors = null;
        double top = 0;
        foreach (var item in items) {
            foreach (var band in item.Measure(scope, width, height - top, cancellationToken)) {
                if (band.Anchors is not null) {
                    anchors ??= new List<ReportBandAnchor>();
                    foreach (var anchor in band.Anchors) anchors.Add(anchor with { Top = top + anchor.Top });
                }
                foreach (var placed in band.Items) {
                    placedItems.Add(placed with { Rectangle = placed.Rectangle with { Top = top + placed.Rectangle.Top } });
                }
                top += band.Height;
            }
        }
        return new ReportBand(top, placedItems, Anchors: anchors);
    }
}
