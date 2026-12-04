namespace OfficeIMO.Reporting.Model;

internal static class ReportPaginator {
    internal static IReadOnlyList<ReportPage> Paginate(IReadOnlyList<ReportSection> sections, ReportScope scope, int maxPages,
        CancellationToken cancellationToken, List<ReportFlowSection>? flow = null) {
        var pages = new List<ReportPage>();
        var deferredFooters = new List<DeferredFooter>();
        int logicalPages = 0;
        foreach (var section in sections) {
            logicalPages = AddSection(section, scope, pages, deferredFooters, logicalPages, maxPages, cancellationToken, flow);
        }

        foreach (var deferred in deferredFooters) {
            cancellationToken.ThrowIfCancellationRequested();
            var footer = MeasurePageBands(deferred.Section.PageBands!.Footer,
                scope.ForPage(deferred.PageNumber, logicalPages, deferred.HorizontalPage),
                deferred.AvailableWidth, deferred.AvailableHeight, cancellationToken);
            if (deferred.HorizontalPage > 1) footer = HorizontalFurniture(footer);
            deferred.FlowSection?.SetFooter(footer, scope, cancellationToken);
            var page = pages[deferred.PageIndex];
            var items = new List<PlacedReportItem>(page.Items);
            Append(items, footer, deferred.Section, deferred.BodyBottom, scope, repeat: true);
            pages[deferred.PageIndex] = page with { Items = items.ToArray() };
        }

        return pages;
    }

    private static int AddSection(ReportSection section, ReportScope scope, List<ReportPage> pages,
        List<DeferredFooter> deferredFooters, int logicalPages, int maxPages, CancellationToken cancellationToken,
        List<ReportFlowSection>? flow) {
        RequirePageAvailable();
        double width = section.Width - section.LeftMargin - section.RightMargin;
        double height = section.Height - section.TopMargin - section.BottomMargin;
        var items = new List<PlacedReportItem>();
        var boxes = section.SpanningBoxes is { Count: > 0 } ? new ReportSpanningBoxPlacement(section, pages.Count) : null;
        var pageLines = section.PageVerticalLines is { Count: > 0 } lines ? new ReportPageVerticalLinePlacement(section, lines) : null;
        bool pageScopeRequired = section.PageBands?.RequiresPageScope == true;
        bool footerNeedsPageCount = section.PageBands?.FooterRequiresPageCount == true;
        int pageNumber = ++logicalPages;
        int horizontalPage = 1;
        bool firstLogicalPage = true;
        int firstPageIndex = pages.Count;
        var pageScope = pageScopeRequired ? scope.ForPage(pageNumber) : scope;
        var firstHeader = MeasurePageBands(section.PageBands?.FirstPageHeader, pageScope, width, height, cancellationToken);
        var flowSection = flow is null ? null : new ReportFlowSection(section, firstHeader, scope, cancellationToken);
        if (flowSection is not null) flow!.Add(flowSection);
        var header = MeasurePageBands(section.PageBands?.Header, pageScope, width, height, cancellationToken);
        var footer = footerNeedsPageCount
            ? ReportBand.Space(ReserveFooterHeight(section.PageBands!.Footer))
            : MeasurePageBands(section.PageBands?.Footer, pageScope, width, height, cancellationToken);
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

        void EndPage() {
            if (footerNeedsPageCount) {
                deferredFooters.Add(new DeferredFooter(section, pages.Count, pageNumber, horizontalPage, width, height, bodyBottom,
                    pages.Count == firstPageIndex ? flowSection : null));
            } else {
                if (pages.Count == firstPageIndex) flowSection?.SetFooter(footer, scope, cancellationToken);
                Append(items, horizontalPage == 1 ? footer : HorizontalFurniture(footer), section, bodyBottom, scope, repeat: true);
            }
            pageLines?.EndPage(items, footer.Height > 0 ? bodyBottom : null, scope, cancellationToken);
            pages.Add(new ReportPage(section.Width, section.Height, items.ToArray(), section.UseStandardFontMetrics));
            boxes?.EndPage(headerBottom, bodyBottom);
            items.Clear();
        }

        void StartPage(int horizontal = 1, bool restartNumbering = false) {
            EndPage();
            RequirePageAvailable();
            horizontalPage = horizontal;
            if (horizontal == 1) {
                logicalPages++;
                pageNumber = restartNumbering ? 1 : pageNumber + 1;
                firstLogicalPage = false;
            }
            if (pageScopeRequired) pageScope = scope.ForPage(pageNumber, horizontal: horizontal);
            if (!footerNeedsPageCount && pageScopeRequired) {
                footer = MeasurePageBands(section.PageBands?.Footer, pageScope, width, height, cancellationToken);
            }
            bodyBottom = height - footer.Height;
            var nextHeader = pageScopeRequired
                ? MeasurePageBands(firstLogicalPage ? section.PageBands?.FirstPageHeader : section.PageBands?.Header,
                    pageScope, width, height, cancellationToken)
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
        }

        void Place(ReportBand band) {
            scope.SpendWork(1);
            if (horizontalPage > 1 || band.PageBreak != ReportPageBreak.None || used + band.Height > bodyBottom + 0.001) {
                StartPage(restartNumbering: band.PageBreak == ReportPageBreak.BeforeBandAndRestartNumbering);
                if (band.Height > bodyCapacity + 0.001) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "A report band is taller than the available page area.");
                }
            }
            boxes?.Record(band, used, pages.Count);
            pageLines?.Record(band, used);
            Append(items, band, section, used, scope);
            used += band.Height;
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
                foreach (var band in item.Measure(scope, width, Math.Max(bodyCapacity, bodyBottom - firstHeader.Height), cancellationToken)) {
                    flowSection?.Add(band, scope, cancellationToken);
                    Place(band);
                }
            }

            designBottom = item.Rectangle.Top + item.Rectangle.Height;
        }

        if (horizontalPage == 1 && section.BodyHeight > designBottom) {
            Place(ReportBand.Space(section.BodyHeight - designBottom));
        }

        EndPage();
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

    private static double ReserveFooterHeight(IReadOnlyList<ReportItem> items) {
        double height = 0;
        foreach (var item in items) {
            if (item is not ReportPositionedBandItem { HasFixedHeight: true }) {
                throw new ReportException("REPORT_PAGE_TOTAL_LAYOUT", "Footer", "A footer that uses the final page count must have a fixed height.");
            }
            height += item.Rectangle.Height;
        }
        return height;
    }

    private static void Append(List<PlacedReportItem> items, ReportBand band, ReportSection section, double top,
        ReportScope scope, bool repeat = false) {
        foreach (var item in band.Items) {
            if (repeat) scope.SpendWork(item is PlacedReportText text ? text.Value.Length + 1 : 1);
            var position = item.Rectangle;
            items.Add(item with { Rectangle = position with {
                Left = section.LeftMargin + position.Left,
                Top = section.TopMargin + top + position.Top,
            } });
        }
    }

    private static ReportBand HorizontalFurniture(ReportBand band) =>
        band with { Items = band.Items.Where(item => item.RepeatOnHorizontalPages).ToArray() };

    private readonly record struct DeferredFooter(ReportSection Section, int PageIndex, int PageNumber, int HorizontalPage,
        double AvailableWidth, double AvailableHeight, double BodyBottom, ReportFlowSection? FlowSection);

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
