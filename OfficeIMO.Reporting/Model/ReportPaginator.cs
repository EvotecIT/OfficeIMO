namespace OfficeIMO.Reporting.Model;

internal static class ReportPaginator {
    internal static void AddSection(ReportSection section, ReportScope scope, List<ReportPage> pages,
        int maxPages, CancellationToken cancellationToken) {
        double width = section.Width - section.LeftMargin - section.RightMargin;
        double height = section.Height - section.TopMargin - section.BottomMargin;
        var text = new List<PlacedReportText>();
        double used = 0;
        double designBottom = 0;

        void EndPage() {
            if (pages.Count >= maxPages) {
                throw new ReportException("REPORT_PAGE_LIMIT", "Page", $"The report exceeds {maxPages} pages.");
            }
            pages.Add(new ReportPage(section.Width, section.Height, text.ToArray()));
            text.Clear();
            used = 0;
        }

        void Place(ReportBand band) {
            scope.SpendWork(1);
            if (band.Height > height + 0.001) {
                throw new ReportException("REPORT_BAND_OVERFLOW", "Page", "A report band is taller than one page.");
            }

            if (used + band.Height > height + 0.001) {
                EndPage();
            }

            foreach (var item in band.Text) {
                var position = item.Rectangle;
                text.Add(item with { Rectangle = position with {
                    Left = section.LeftMargin + position.Left,
                    Top = section.TopMargin + used + position.Top,
                } });
            }
            used += band.Height;
        }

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

            foreach (var band in item.Measure(scope, width, height, cancellationToken)) {
                Place(band);
            }

            designBottom = top + item.Rectangle.Height;
        }

        if (section.BodyHeight > designBottom) {
            Place(ReportBand.Space(section.BodyHeight - designBottom));
        }

        EndPage();
    }
}
