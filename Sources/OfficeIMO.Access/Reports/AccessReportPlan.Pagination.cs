using System.Globalization;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        /// <summary>Lays out fixed-height pages for records in report order.</summary>
        /// <param name="rows">Records of the table or query named by RecordSource, in group and detail order.</param>
        /// <param name="settings">Paper size, margins and columns. Null uses the settings stored in the report.</param>
        /// <param name="cancellationToken">Cancels pagination.</param>
        /// <remarks>Each page holds at most 10,000 sections and controls combined. Expressions using [Pages] buffer
        /// up to 10,000 page bodies, 100,000 sections and controls, and four million text characters.
        /// Other reports stream. Complete enumeration before publishing output.</remarks>
        public IEnumerable<AccessReportPage> Paginate(IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            AccessReportPageSettings? settings = null, CancellationToken cancellationToken = default) {
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            cancellationToken.ThrowIfCancellationRequested();
            return Paginate(rows, settings ?? _storedSettings(), _options.CreateContext(), cancellationToken);
        }

        internal IEnumerable<AccessReportPage> Paginate(IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            AccessReportPageSettings settings, AccessExpressionContext inputs, CancellationToken cancellationToken) {
            var sections = Read(rows, inputs, cancellationToken);
            var (capacity, width, height) = MeasurePage(settings);
            var bodies = settings.Columns is AccessReportColumns columns
                ? PlaceColumns(MeasureGroups(sections, capacity, columns), settings, columns, width, height, cancellationToken)
                : Place(MeasureGroups(sections, capacity), settings, cancellationToken);
            return CompletePages(bodies, settings, inputs, cancellationToken);
        }

        // Validate print edits and pagination against the same section and cell bounds.
        internal (int Capacity, int Width, int Height) MeasurePage(AccessReportPageSettings settings) {
            if (Definition.WidthTwips!.Value > settings.WidthTwips - settings.LeftMarginTwips - settings.RightMarginTwips)
                throw new ArgumentException("The report is wider than the printable area.", nameof(settings));
            int capacity = settings.HeightTwips - settings.TopMarginTwips - settings.BottomMarginTwips -
                (PageHeader?.HeightTwips ?? 0) - (PageFooter?.HeightTwips ?? 0);
            if (_sections.Any(pair => pair.Key is not (AccessSection.PageHeader or AccessSection.PageFooter) &&
                (settings.Columns == null || pair.Key != AccessSection.Detail) && pair.Value.HeightTwips!.Value > capacity))
                throw new ArgumentException("Each report section must fit between the page header and footer.", nameof(settings));

            if (settings.Columns is not AccessReportColumns columns)
                return (capacity, Definition.WidthTwips.Value, _sections[AccessSection.Detail].HeightTwips!.Value);
            var (width, height) = columns.Measure(_sections[AccessSection.Detail], Definition.WidthTwips!.Value, settings, capacity);
            if (columns.Order == AccessReportColumnOrder.DownThenAcross &&
                _sections.Where(p => p.Key is AccessSection.GroupHeader or AccessSection.GroupFooter)
                    .Any(p => p.Value.Children.Any(c => c.LeftTwips + c.WidthTwips > width)))
                throw new ArgumentException("Group controls must fit within a column.", nameof(settings));
            return (capacity, width, height);
        }

        // Fixed-height page bands reserve space during layout. Resolve their values
        // after placement so both column orders use the same physical page count.
        private IEnumerable<AccessReportPage> CompletePages(IEnumerable<PageContents> bodies,
            AccessReportPageSettings settings, AccessExpressionContext inputs, CancellationToken cancellation) {
            cancellation.ThrowIfCancellationRequested();
            int? total = null;
            if (RequiresPageCount) {
                var buffered = BufferPages(bodies, cancellation);
                total = buffered.Count;
                bodies = Drain(buffered);
            }
            Func<int, AccessReportSection>? header = null, footer = null;
            int number = 0;
            foreach (var page in bodies) {
                cancellation.ThrowIfCancellationRequested();
                if (number++ == 0) {
                    header = PageBand(AccessSection.PageHeader, PageHeader);
                    footer = PageBand(AccessSection.PageFooter, PageFooter);
                }
                if (header != null) {
                    var first = page.Placements[0];
                    bool title = first.Content.Section == AccessSection.ReportHeader;
                    int top = settings.TopMarginTwips + (title ? first.HeightTwips : 0);
                    page.Add(header(number), settings.LeftMarginTwips, top, PageHeader!.HeightTwips!.Value, title ? 1 : 0);
                }
                if (footer != null) {
                    int height = PageFooter!.HeightTwips!.Value;
                    page.Add(footer(number), settings.LeftMarginTwips, settings.HeightTwips - settings.BottomMarginTwips - height, height);
                }
                yield return new AccessReportPage(number, settings, inputs.Culture, page.Placements, _options.Font ?? _labelStyle.Font, _labelStyle.Color);
            }

            Func<int, AccessReportSection>? PageBand(AccessSection kind, AccessDesignerNode? band) {
                if (band == null) return null;
                if (band.Children.Any(c => _expressions.TryGetValue(c.Name!, out var expression) && expression.Fields.Count != 0)) {
                    return page => EvaluateSection(kind, new AccessExpressionContext(inputs,
                        new AccessRowValues { ["Page"] = page, ["Pages"] = total }), null, null, cancellation);
                }
                var content = EvaluateSection(kind, inputs, null, null, cancellation);
                return _ => content;
            }
        }

        // Release each buffered body before adding its evaluated bands. The buffer
        // never retains generated header or footer text from already emitted pages.
        private static IEnumerable<PageContents> Drain(Queue<PageContents> pages) {
            while (pages.Count != 0) yield return pages.Dequeue();
        }

        private static Queue<PageContents> BufferPages(IEnumerable<PageContents> bodies, CancellationToken cancellation) {
            var pages = new Queue<PageContents>();
            int items = 100000, text = 4000000;
            foreach (var page in bodies) {
                cancellation.ThrowIfCancellationRequested();
                items -= page.ItemCount;
                text -= page.TextLength;
                foreach (var placement in page.Placements)
                    if (placement.Content.GroupKey is string key) text -= key.Length;
                if (pages.Count == 10000 || items < 0 || text < 0)
                    throw new InvalidOperationException("[Pages] exceeds the report buffer limit of 10,000 pages, 100,000 sections and controls or four million text characters.");
                pages.Enqueue(page);
            }
            return pages;
        }

        private IEnumerable<(AccessReportSection Section, int Required)> MeasureGroups(
            IEnumerable<AccessReportSection> sections, int capacity, AccessReportColumns? columns = null) {
            var pending = new List<AccessReportSection>();
            int detail = columns?.ItemHeightTwips ?? _sections[AccessSection.Detail].HeightTwips!.Value;
            int perRow = columns?.Order == AccessReportColumnOrder.AcrossThenDown ? columns.Count : 1;
            int records = 0, items = 0, text = 0;
            long height = 0;
            int Size(AccessReportSection part) => part.Section == AccessSection.Detail ? detail : part.Layout.HeightTwips!.Value;
            foreach (var section in sections) {
                int size = Size(section);
                if (pending.Count != 0 && section.Section is AccessSection.GroupHeader or AccessSection.ReportFooter) {
                    foreach (var entry in Flush()) yield return entry;
                }
                if (KeepTogether == AccessGroupKeepTogether.WholeGroup &&
                    (pending.Count != 0 || section.Section == AccessSection.GroupHeader)) {
                    pending.Add(section);
                    if (section.Section == AccessSection.GroupHeader) records = 0;
                    if (section.Section != AccessSection.Detail) height += size;
                    else if (records++ % perRow == 0)
                        height += (long)size + (records == 1 ? 0 : columns?.RowSpacingTwips ?? 0);
                    items += 1 + section.Layout.Children.Count;
                    foreach (var value in section.Values.Values)
                        if (value is string content) text += content.Length;
                    // Stop reading ahead as soon as the group cannot fit on a single page.
                    if (height > capacity || items > 10000 || text > 1000000) {
                        height = 0;
                    } else if (section.Section != AccessSection.GroupFooter) continue;
                    foreach (var entry in Flush()) yield return entry;
                } else {
                    long required = size;
                    if (section.Section == AccessSection.GroupHeader && KeepTogether == AccessGroupKeepTogether.WithFirstDetail)
                        required += detail;
                    yield return (section, required <= capacity ? (int)required : size);
                }
            }
            foreach (var entry in Flush()) yield return entry;

            IEnumerable<(AccessReportSection, int)> Flush() {
                foreach (var part in pending) {
                    yield return (part, Math.Max((int)height, Size(part)));
                    height = 0;
                }
                pending.Clear();
                items = text = 0;
            }
        }

        private sealed class PageContents {
            internal readonly List<AccessReportPlacement> Placements = new();
            internal int ItemCount { get; private set; }
            internal int TextLength { get; private set; }

            internal void Add(AccessReportSection section, int left, int top, int height, int? index = null) {
                ItemCount += 1 + section.Layout.Children.Count;
                if (ItemCount > 10000) throw new InvalidOperationException("The report page exceeds 10,000 sections and controls.");
                foreach (var value in section.Values.Values) {
                    if (value is string text) TextLength += text.Length;
                    if (TextLength > 1000000) throw new InvalidOperationException("The report page exceeds one million text characters.");
                }
                Placements.Insert(index ?? Placements.Count, new AccessReportPlacement(section, left, top, height));
            }
        }

        private IEnumerable<PageContents> Place(IEnumerable<(AccessReportSection Section, int Required)> sections,
            AccessReportPageSettings settings, CancellationToken cancellation) {
            int top = settings.TopMarginTwips, continued = 0;
            int bottom = settings.HeightTwips - settings.BottomMarginTwips - (PageFooter?.HeightTwips ?? 0);
            var page = new PageContents();

            void Add(AccessReportSection section, int height) {
                page.Add(section, settings.LeftMarginTwips, top, height);
                top += height;
            }

            foreach (var (section, required) in sections) {
                cancellation.ThrowIfCancellationRequested();
                int height = section.Layout.HeightTwips!.Value;
                if (page.Placements.Count == 0) {
                    // The report heading precedes the first repeating page heading.
                    if (section.Section == AccessSection.ReportHeader) Add(section, height);
                    top += PageHeader?.HeightTwips ?? 0;
                    if (section.Section == AccessSection.ReportHeader) continue;
                }

                int remaining = bottom - top;
                if (required > remaining) {
                    // Access can split the blank tail of a Detail, but never split a control.
                    bool carry = remaining > 0 && section.Section == AccessSection.Detail &&
                        !KeepDetailTogether &&
                        section.Layout.Children.Count != 0 && section.Layout.Children.All(c => c.LayoutTop + c.HeightTwips <= remaining);
                    if (carry) {
                        Add(section, remaining);
                        continued = height - remaining;
                        continue;
                    }
                    yield return page;
                    cancellation.ThrowIfCancellationRequested();
                    page = new PageContents();
                    top = settings.TopMarginTwips;
                    top += PageHeader?.HeightTwips ?? 0;
                    // A final blank tail never creates a page on its own.
                    if (continued <= bottom - top - required) top += continued;
                    continued = 0;
                }
                Add(section, height);
            }
            if (page.Placements.Count != 0) yield return page;
        }
    }
}
