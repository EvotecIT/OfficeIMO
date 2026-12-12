using System.Globalization;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        /// <summary>Stream fixed-height pages for explicit paper geometry and records in report order.</summary>
        /// <remarks>Each page holds at most 10,000 sections and controls combined. Complete enumeration before publishing output.</remarks>
        public IEnumerable<AccessReportPage> Paginate(string recordSource, IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            CultureInfo culture, DateTime asOf, AccessReportPageSettings settings, CancellationToken cancellationToken = default) {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            var sections = Evaluate(recordSource, rows, culture, asOf, cancellationToken);
            if (Definition.Width!.Value > settings.Width - settings.LeftMargin - settings.RightMargin)
                throw new ArgumentException("The report is wider than the printable area.", nameof(settings));
            int capacity = settings.Height - settings.TopMargin - settings.BottomMargin -
                (PageHeader?.Height ?? 0) - (PageFooter?.Height ?? 0);
            if (_sections.Any(pair => pair.Key is not (AccessSection.PageHeader or AccessSection.PageFooter) &&
                pair.Value.Height!.Value > capacity))
                throw new ArgumentException("Each report section must fit between the page header and footer.", nameof(settings));

            var inputs = new AccessExpressionContext(culture, asOf);
            var header = PageHeader == null ? null : EvaluateSection(AccessSection.PageHeader, inputs, null, null, cancellationToken);
            var footer = PageFooter == null ? null : EvaluateSection(AccessSection.PageFooter, inputs, null, null, cancellationToken);
            return Place(sections, settings, inputs.Culture, header, footer, cancellationToken);
        }

        private static IEnumerable<AccessReportPage> Place(IEnumerable<AccessReportSection> sections,
            AccessReportPageSettings settings, CultureInfo culture, AccessReportSection? header, AccessReportSection? footer,
            CancellationToken cancellation) {
            int number = 1, top = settings.TopMargin, items = 0, continued = 0;
            int bottom = settings.Height - settings.BottomMargin - (footer?.Layout.Height ?? 0);
            var placements = new List<AccessReportPlacement>();
            int remainingText = 1000000;

            void Add(AccessReportSection section, int height) {
                items += 1 + section.Layout.Children.Count;
                if (items > 10000) throw new InvalidOperationException("The report page exceeds 10,000 sections and controls.");
                foreach (var value in section.Values.Values) {
                    if (value is string text) remainingText -= text.Length;
                    if (remainingText < 0) throw new InvalidOperationException("The report page exceeds one million text characters.");
                }
                placements.Add(new AccessReportPlacement(section, top, height));
                top += height;
            }

            AccessReportPage Finish() {
                cancellation.ThrowIfCancellationRequested();
                if (footer != null) {
                    top = bottom;
                    Add(footer, footer.Layout.Height!.Value);
                }
                return new AccessReportPage(number, settings, culture, placements);
            }

            foreach (var section in sections) {
                cancellation.ThrowIfCancellationRequested();
                int height = section.Layout.Height!.Value;
                if (placements.Count == 0) {
                    // The report heading precedes the first repeating page heading.
                    if (section.Section == AccessSection.ReportHeader) Add(section, height);
                    if (header != null) Add(header, header.Layout.Height!.Value);
                    if (section.Section == AccessSection.ReportHeader) continue;
                }

                int remaining = bottom - top;
                if (height > remaining) {
                    // Access can split the blank tail of a Detail, but never split a control.
                    bool carry = remaining > 0 && section.Section == AccessSection.Detail &&
                        section.Layout.Children.Count != 0 && section.Layout.Children.All(c => c.Top + c.Height <= remaining);
                    if (carry) {
                        Add(section, remaining);
                        continued = height - remaining;
                        continue;
                    }
                    yield return Finish();
                    cancellation.ThrowIfCancellationRequested();
                    placements = new List<AccessReportPlacement>();
                    items = 0;
                    remainingText = 1000000;
                    number++;
                    top = settings.TopMargin;
                    if (header != null) Add(header, header.Layout.Height!.Value);
                    // A final blank tail never creates a page on its own.
                    if (continued <= bottom - top - height) top += continued;
                    continued = 0;
                }
                Add(section, height);
            }
            if (placements.Count != 0) yield return Finish();
        }
    }
}
