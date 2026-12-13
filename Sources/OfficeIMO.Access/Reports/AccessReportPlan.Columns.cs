using System.Globalization;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private IEnumerable<AccessReportPage> PaginateColumns(IEnumerable<AccessReportSection> sections,
            AccessReportPageSettings settings, AccessReportColumns columns, int capacity, CultureInfo culture,
            Func<int, AccessReportSection>? header, Func<int, AccessReportSection>? footer, CancellationToken cancellation) {
            var (width, height) = columns.Measure(_sections[AccessSection.Detail], Definition.Width!.Value, settings, capacity);
            if (columns.Order == AccessReportColumnOrder.DownThenAcross &&
                _sections.Where(p => p.Key is AccessSection.GroupHeader or AccessSection.GroupFooter)
                    .Any(p => p.Value.Children.Any(c => c.Left + c.Width > width)))
                throw new ArgumentException("Group controls must fit within a column.", nameof(settings));
            return PlaceColumns(MeasureGroups(sections, capacity, columns), settings, columns, width, height,
                culture, header, footer, cancellation);
        }

        private IEnumerable<AccessReportPage> PlaceColumns(
            IEnumerable<(AccessReportSection Section, int Required)> sections, AccessReportPageSettings settings,
            AccessReportColumns columns, int width, int height, CultureInfo culture,
            Func<int, AccessReportSection>? header, Func<int, AccessReportSection>? footer, CancellationToken cancellation) {
            bool across = columns.Order == AccessReportColumnOrder.AcrossThenDown;
            int bottom = settings.Height - settings.BottomMargin - (PageFooter?.Height ?? 0);
            long step = (long)width + columns.ColumnSpacing;
            int number = 1, column = 0, start = 0, top = 0, lowest = 0;
            bool previousDetail = false;
            bool detailOnly = GroupField == null && !_sections.ContainsKey(AccessSection.ReportFooter);
            var page = new PageContents();

            void Start(AccessReportSection? title) {
                column = 0;
                previousDetail = false;
                start = settings.TopMargin;
                if (title != null) {
                    page.Add(title, settings.LeftMargin, start, title.Layout.Height!.Value);
                    start += title.Layout.Height.Value;
                }
                if (header != null) {
                    var heading = header(number);
                    page.Add(heading, settings.LeftMargin, start, heading.Layout.Height!.Value);
                    start += heading.Layout.Height.Value;
                }
                lowest = top = start;
            }

            AccessReportPage Finish() {
                cancellation.ThrowIfCancellationRequested();
                if (footer != null) page.Add(footer(number), settings.LeftMargin, bottom, PageFooter!.Height!.Value);
                var result = new AccessReportPage(number++, settings, culture, page.Placements, _labelStyle.Font, _labelStyle.Color);
                page = new PageContents();
                return result;
            }

            foreach (var (section, required) in sections) {
                cancellation.ThrowIfCancellationRequested();
                if (section.Section == AccessSection.ReportHeader) {
                    Start(section);
                    continue;
                }
                if (page.Placements.Count == 0) Start(null);
                bool detail = section.Section == AccessSection.Detail;
                bool summary = section.Section == AccessSection.ReportFooter;
                // Horizontal groups close a partially filled row before the next band.
                // Vertical groups flow down each column until a full-width report total.
                if (summary || (across && !detail)) {
                    column = 0;
                    top = lowest;
                }
                if (detail && previousDetail && (!across || column == 0)) {
                    int gap = columns.RowSpacing;
                    top = gap > bottom - top ? bottom : top + gap;
                }
                if (required > bottom - top) {
                    if (!across && !summary && column + 1 < columns.Count && required <= bottom - start) {
                        column++;
                        top = start;
                    } else {
                        yield return Finish();
                        cancellation.ThrowIfCancellationRequested();
                        Start(null);
                    }
                }
                int size = detail ? height : section.Layout.Height!.Value;
                int left = checked((int)(settings.LeftMargin + column * step));
                page.Add(section, left, top, size);
                lowest = Math.Max(lowest, top + size);
                if (across && detail) {
                    if (++column == columns.Count) {
                        column = 0;
                        top = lowest;
                    }
                } else top += size;
                previousDetail = detail;

                // Without group bands or totals a full sheet can be returned
                // immediately, before asking the caller for another record.
                if (detailOnly && (across ? column == 0 : column == columns.Count - 1) &&
                    (long)height + columns.RowSpacing > bottom - top) {
                    yield return Finish();
                    cancellation.ThrowIfCancellationRequested();
                }
            }
            if (page.Placements.Count != 0) yield return Finish();
        }
    }
}
