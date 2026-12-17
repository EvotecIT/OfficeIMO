using System.Collections.ObjectModel;

namespace OfficeIMO.PowerPoint {
    /// <summary>Configures deterministic table continuation slides.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointTablePaginationOptions {
        private OfficeLength _minimumRowHeight = OfficeLength.Points(24);
        private int? _maximumDataRowsPerSlide;

        /// <summary>Table placement available on every generated slide.</summary>
        public OfficeRect TableBounds { get; set; } = new OfficeIMO.OfficeRect(OfficeIMO.OfficeLength.Inches(0.75),OfficeIMO.OfficeLength.Inches(1.35),OfficeIMO.OfficeLength.Inches(8.5),OfficeIMO.OfficeLength.Inches(3.7));

        /// <summary>Slide master index used for generated pages.</summary>
        public int MasterIndex { get; set; }

        /// <summary>Slide layout index used for generated pages.</summary>
        public int LayoutIndex { get; set; }

        /// <summary>Whether the first generated table includes column headers.</summary>
        public bool IncludeHeaderRow { get; set; } = true;

        /// <summary>Whether continuation pages repeat column headers.</summary>
        public bool RepeatHeaders { get; set; } = true;

        /// <summary>Minimum row height used to derive page capacity from <see cref="TableBounds"/>.</summary>
        public OfficeLength MinimumRowHeight {
            get => _minimumRowHeight;
            set {
                if (value <= OfficeLength.Zero) {
                    throw new ArgumentOutOfRangeException(nameof(MinimumRowHeight),
                        "Minimum row height must be positive.");
                }
                _minimumRowHeight = value;
            }
        }

        /// <summary>Optional explicit data-row capacity. Null derives capacity from the table height.</summary>
        public int? MaxDataRowsPerSlide {
            get => _maximumDataRowsPerSlide;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(MaxDataRowsPerSlide),
                        "Maximum rows per slide must be positive.");
                }
                _maximumDataRowsPerSlide = value;
            }
        }

        /// <summary>Called after each page slide is created and before its table is added.</summary>
        public Action<PowerPointSlide, PowerPointTablePageContext>? ConfigureSlide { get; set; }

        /// <summary>Called after each page table is populated and row heights are applied.</summary>
        public Action<PowerPointTable, PowerPointTablePageContext>? ConfigureTable { get; set; }
    }

    /// <summary>Context supplied while a paginated table page is built.</summary>
    public sealed class PowerPointTablePageContext {
        internal PowerPointTablePageContext(int pageIndex, int pageCount, int firstDataRowIndex,
            int dataRowCount, bool includesHeaders) {
            PageIndex = pageIndex;
            PageCount = pageCount;
            FirstDataRowIndex = firstDataRowIndex;
            DataRowCount = dataRowCount;
            IncludesHeaders = includesHeaders;
        }

        /// <summary>Zero-based page index.</summary>
        public int PageIndex { get; }

        /// <summary>Total page count.</summary>
        public int PageCount { get; }

        /// <summary>Zero-based source data-row index of the first row on this page.</summary>
        public int FirstDataRowIndex { get; }

        /// <summary>Number of source data rows on this page.</summary>
        public int DataRowCount { get; }

        /// <summary>Whether this page repeats the table headers.</summary>
        public bool IncludesHeaders { get; }

        /// <summary>Whether this page follows an earlier page.</summary>
        public bool IsContinuation => PageIndex > 0;
    }

    /// <summary>Slides and native editable tables produced by one pagination operation.</summary>
    public sealed class PowerPointPaginatedTableResult {
        internal PowerPointPaginatedTableResult(int sourceRowCount, IList<PowerPointSlide> slides,
            IList<PowerPointTable> tables) {
            SourceRowCount = sourceRowCount;
            Slides = new ReadOnlyCollection<PowerPointSlide>(new List<PowerPointSlide>(slides));
            Tables = new ReadOnlyCollection<PowerPointTable>(new List<PowerPointTable>(tables));
        }

        /// <summary>Number of input data rows represented by the result.</summary>
        public int SourceRowCount { get; }

        /// <summary>Generated continuation slides.</summary>
        public IReadOnlyList<PowerPointSlide> Slides { get; }

        /// <summary>Generated native PowerPoint tables in page order.</summary>
        public IReadOnlyList<PowerPointTable> Tables { get; }

        /// <summary>Number of generated pages.</summary>
        public int PageCount => Slides.Count;
    }

    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Adds as many slides as required to represent every data row in native PowerPoint tables.
        ///     Capacity is measured from the table box and minimum row height, and headers repeat by default.
        /// </summary>
        public PowerPointPaginatedTableResult AddTableSlides<T>(IEnumerable<T> data,
            IEnumerable<PowerPointTableColumn<T>> columns, PowerPointTablePaginationOptions? options = null) {
            ArgumentNullException.ThrowIfNull(data);
            ArgumentNullException.ThrowIfNull(columns);

            List<T> rows = data.ToList();
            if (rows.Count == 0) {
                throw new ArgumentException("Paginated table data cannot be empty.", nameof(data));
            }
            List<PowerPointTableColumn<T>> bindings = columns.ToList();
            if (bindings.Count == 0) {
                throw new ArgumentException("Paginated tables require at least one column.", nameof(columns));
            }

            PowerPointTablePaginationOptions resolved = options ?? new PowerPointTablePaginationOptions();
            ValidateTableBounds(resolved.TableBounds);
            List<PageSlice> pages = CreatePageSlices(rows.Count, resolved);
            var slides = new List<PowerPointSlide>(pages.Count);
            var tables = new List<PowerPointTable>(pages.Count);

            for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
                PageSlice page = pages[pageIndex];
                bool includeHeaderRow = pageIndex == 0 ? resolved.IncludeHeaderRow : resolved.RepeatHeaders;
                var context = new PowerPointTablePageContext(pageIndex, pages.Count, page.Offset, page.Count,
                    includeHeaderRow);
                PowerPointSlide slide = AddSlide(resolved.MasterIndex, resolved.LayoutIndex);
                resolved.ConfigureSlide?.Invoke(slide, context);

                int physicalRows = page.Count + (includeHeaderRow ? 1 : 0);
                OfficeLength tableHeight = OfficeLength.Emus(Math.Min(resolved.TableBounds.Height.ToEmus(),
                    checked((long)physicalRows * resolved.MinimumRowHeight.ToEmus())));
                OfficeRect tableBounds = new OfficeRect(resolved.TableBounds.Left,
                    resolved.TableBounds.Top, resolved.TableBounds.Width, tableHeight);
                PowerPointTable table = slide.AddTable(rows.GetRange(page.Offset, page.Count), bindings,
                    new PowerPointTableOptions {
                        IncludeHeaderRow = includeHeaderRow, Left = tableBounds.Left, Top = tableBounds.Top,
                        Width = tableBounds.Width, Height = tableBounds.Height
                    });
                ApplyRowHeights(table, resolved.MinimumRowHeight);
                resolved.ConfigureTable?.Invoke(table, context);
                slides.Add(slide);
                tables.Add(table);
            }

            return new PowerPointPaginatedTableResult(rows.Count, slides, tables);
        }

        private static List<PageSlice> CreatePageSlices(int rowCount, PowerPointTablePaginationOptions options) {
            int physicalCapacity = (int)Math.Min(int.MaxValue, Math.Max(1L,
                options.TableBounds.Height.ToEmus() / options.MinimumRowHeight.ToEmus()));
            int offset = 0;
            int pageIndex = 0;
            var pages = new List<PageSlice>();
            while (offset < rowCount) {
                bool includeHeaderRow = pageIndex == 0 ? options.IncludeHeaderRow : options.RepeatHeaders;
                int derivedDataCapacity = physicalCapacity - (includeHeaderRow ? 1 : 0);
                if (derivedDataCapacity <= 0) {
                    throw new InvalidOperationException(
                        "The table bounds must fit at least one data row in addition to the repeated header.");
                }

                int capacity = options.MaxDataRowsPerSlide.HasValue
                    ? Math.Min(derivedDataCapacity, options.MaxDataRowsPerSlide.Value)
                    : derivedDataCapacity;
                int count = Math.Min(capacity, rowCount - offset);
                pages.Add(new PageSlice(offset, count));
                offset += count;
                pageIndex++;
            }
            return pages;
        }

        private static void ApplyRowHeights(PowerPointTable table, OfficeLength rowHeight) {
            IReadOnlyList<PowerPointTableRow> rows = table.Rows;
            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                rows[rowIndex].Height = rowHeight;
            }
        }

        private static void ValidateTableBounds(OfficeRect bounds) {
            if (bounds.Left.ToEmus() < 0L || bounds.Top.ToEmus() < 0L || bounds.Width.ToEmus() <= 0L || bounds.Height.ToEmus() <= 0L) {
                throw new ArgumentOutOfRangeException(nameof(bounds),
                    "Table bounds must use non-negative coordinates and positive dimensions.");
            }
        }

        private readonly struct PageSlice {
            internal PageSlice(int offset, int count) {
                Offset = offset;
                Count = count;
            }

            internal int Offset { get; }
            internal int Count { get; }
        }
    }
}
