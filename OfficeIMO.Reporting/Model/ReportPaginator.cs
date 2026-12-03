namespace OfficeIMO.Reporting.Model;

internal static class ReportPaginator {
    internal static void AddSection(ReportSection section, ReportScope scope, List<ReportPage> pages,
        int maxPages, CancellationToken cancellationToken) {
        double width = section.Width - section.LeftMargin - section.RightMargin;
        double height = section.Height - section.TopMargin - section.BottomMargin;
        var items = new List<PlacedReportItem>();
        bool pageScopeRequired = section.PageBands?.RequiresPageScope == true;
        int pageNumber = pages.Count + 1;
        var pageScope = pageScopeRequired ? scope.ForPage(pageNumber) : scope;
        var firstHeader = MeasurePageBands(section.PageBands?.FirstPageHeader, pageScope, width, height, cancellationToken);
        var header = MeasurePageBands(section.PageBands?.Header, pageScope, width, height, cancellationToken);
        var footer = MeasurePageBands(section.PageBands?.Footer, pageScope, width, height, cancellationToken);
        double bodyBottom = height - footer.Height;
        double bodyCapacity = bodyBottom - header.Height;
        if (bodyCapacity < 0 || firstHeader.Height > bodyBottom) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "The page header and footer exceed the printable page area.");
        }
        double used = firstHeader.Height;
        double designBottom = 0;

        void EndPage() {
            if (pages.Count >= maxPages) {
                throw new ReportException("REPORT_PAGE_LIMIT", "Page", $"The report exceeds {maxPages} pages.");
            }
            Append(footer, bodyBottom, repeat: true);
            pages.Add(new ReportPage(section.Width, section.Height, items.ToArray(), section.UseStandardFontMetrics));
            items.Clear();
        }

        void Append(ReportBand band, double top, bool repeat = false) {
            foreach (var item in band.Items) {
                if (repeat) scope.SpendWork(item is PlacedReportText text ? text.Value.Length + 1 : 1);
                var position = item.Rectangle;
                items.Add(item with { Rectangle = position with {
                    Left = section.LeftMargin + position.Left,
                    Top = section.TopMargin + top + position.Top,
                } });
            }
        }

        void Place(ReportBand band) {
            scope.SpendWork(1);
            if (band.PageBreak != ReportPageBreak.None || used + band.Height > bodyBottom + 0.001) {
                EndPage();
                pageNumber = band.PageBreak == ReportPageBreak.BeforeBandAndRestartNumbering ? 1 : pageNumber + 1;
                if (pageScopeRequired) {
                    pageScope = scope.ForPage(pageNumber);
                    header = MeasurePageBands(section.PageBands?.Header, pageScope, width, height, cancellationToken);
                    footer = MeasurePageBands(section.PageBands?.Footer, pageScope, width, height, cancellationToken);
                }
                bodyBottom = height - footer.Height;
                bodyCapacity = bodyBottom - header.Height;
                if (band.Height > bodyCapacity + 0.001) {
                    throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "A report band is taller than the available page area.");
                }
                Append(header, 0, repeat: true);
                used = header.Height;
            }
            Append(band, used);
            used += band.Height;
        }

        Append(firstHeader, 0);
        foreach (var item in section.Items.OrderBy(item => item.Rectangle.Top)) {
            cancellationToken.ThrowIfCancellationRequested();
            double top = item.Rectangle.Top;
            if (top + 0.001 < designBottom) {
                throw new ReportException("REPORT_OVERLAPPING_BANDS", "Body",
                    "Overlapping top-level report bands require a different layout profile.");
            }

            if (top > designBottom) {
                Place(ReportBand.Space(top - designBottom));
            }

            foreach (var band in item.Measure(scope, width, Math.Max(bodyCapacity, bodyBottom - firstHeader.Height), cancellationToken)) {
                Place(band);
            }

            designBottom = top + item.Rectangle.Height;
        }

        if (section.BodyHeight > designBottom) {
            Place(ReportBand.Space(section.BodyHeight - designBottom));
        }

        EndPage();
    }

    private static ReportBand MeasurePageBands(IReadOnlyList<ReportItem>? items, ReportScope scope, double width,
        double height, CancellationToken cancellationToken) {
        if (items is null || items.Count == 0) return ReportBand.Space(0);
        var placedItems = new List<PlacedReportItem>();
        double top = 0;
        foreach (var item in items) {
            foreach (var band in item.Measure(scope, width, height - top, cancellationToken)) {
                foreach (var placed in band.Items) {
                    placedItems.Add(placed with { Rectangle = placed.Rectangle with { Top = top + placed.Rectangle.Top } });
                }
                top += band.Height;
            }
        }
        return new ReportBand(top, placedItems);
    }
}
