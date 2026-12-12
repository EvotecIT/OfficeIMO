using System.Globalization;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private IEnumerable<AccessReportPage> PaginateColumns(IEnumerable<AccessReportSection> sections,
            AccessReportPageSettings settings, AccessReportColumns columns, int capacity, CultureInfo culture,
            AccessReportSection? header, AccessReportSection? footer, CancellationToken cancellation) {
            if (GroupField != null)
                throw new NotSupportedException("Detail columns require an ungrouped report.");
            var detail = _sections[AccessSection.Detail];
            int width = columns.ItemWidth ?? Definition.Width!.Value;
            int height = columns.ItemHeight ?? detail.Height!.Value;
            long across = (long)columns.Count * width + (long)(columns.Count - 1) * columns.ColumnSpacing;
            if (across > settings.Width - settings.LeftMargin - settings.RightMargin || height > capacity ||
                detail.Children.Any(c => c.Left + c.Width > width || c.Top + c.Height > height))
                throw new ArgumentException("All columns must fit the page and each control must fit its cell.", nameof(settings));
            return PlaceColumns(sections, settings, columns, width, height, culture, header, footer, cancellation);
        }

        private static IEnumerable<AccessReportPage> PlaceColumns(IEnumerable<AccessReportSection> sections,
            AccessReportPageSettings settings, AccessReportColumns columns, int width, int height, CultureInfo culture,
            AccessReportSection? header, AccessReportSection? footer, CancellationToken cancellation) {
            int number = 1, top = 0, usedBottom = 0;
            int bottom = settings.Height - settings.BottomMargin - (footer?.Layout.Height ?? 0);
            long stepX = (long)width + columns.ColumnSpacing, stepY = (long)height + columns.RowSpacing;
            long index = 0, rows = 0;
            bool hasReportFooter = false;
            var page = new PageContents();

            void Start(AccessReportSection? title) {
                top = settings.TopMargin;
                if (title != null) {
                    page.Add(title, settings.LeftMargin, top, title.Layout.Height!.Value);
                    top += title.Layout.Height.Value;
                }
                if (header != null) {
                    page.Add(header, settings.LeftMargin, top, header.Layout.Height!.Value);
                    top += header.Layout.Height.Value;
                }
                usedBottom = top;
                // The last cell needs no trailing gap. A report heading can leave
                // fewer rows on the first page than on subsequent pages.
                rows = (bottom - top + (long)columns.RowSpacing) / stepY;
                index = 0;
            }

            AccessReportPage Finish() {
                cancellation.ThrowIfCancellationRequested();
                if (footer != null) page.Add(footer, settings.LeftMargin, bottom, footer.Layout.Height!.Value);
                var result = new AccessReportPage(number++, settings, culture, page.Placements);
                page = new PageContents();
                return result;
            }

            foreach (var section in sections) {
                cancellation.ThrowIfCancellationRequested();
                if (section.Section == AccessSection.ReportHeader) {
                    hasReportFooter = true; // Report sections are always paired.
                    Start(section);
                    continue;
                }
                if (page.Placements.Count == 0) Start(null);
                if (section.Section == AccessSection.ReportFooter) {
                    int footerHeight = section.Layout.Height!.Value;
                    if (footerHeight > bottom - usedBottom) {
                        yield return Finish();
                        cancellation.ThrowIfCancellationRequested();
                        Start(null);
                    }
                    page.Add(section, settings.LeftMargin, usedBottom, footerHeight);
                    continue;
                }
                if (index == rows * columns.Count) {
                    yield return Finish();
                    cancellation.ThrowIfCancellationRequested();
                    Start(null);
                }

                bool horizontal = columns.Order == AccessReportColumnOrder.AcrossThenDown;
                long column = horizontal ? index % columns.Count : index / rows;
                long row = horizontal ? index / columns.Count : index % rows;
                int left = checked((int)(settings.LeftMargin + column * stepX));
                int y = checked((int)(top + row * stepY));
                page.Add(section, left, y, height);
                usedBottom = Math.Max(usedBottom, y + height);
                // A short report footer can still fit below the last complete row.
                // With no footer, yield a full sheet before reading another record.
                if (++index == rows * columns.Count && !hasReportFooter) {
                    yield return Finish();
                    cancellation.ThrowIfCancellationRequested();
                }
            }
            if (page.Placements.Count != 0) yield return Finish();
        }
    }
}
