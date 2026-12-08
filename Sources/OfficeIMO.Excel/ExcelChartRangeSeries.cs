using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>Category-chart series that reference their own worksheet ranges, validated before any part is written.</summary>
    internal sealed partial class ExcelChartRangeSeries {
        private readonly IReadOnlyList<ExcelChartSeriesRange> _source;
        private readonly Vector _categories;
        private readonly Vector[] _values;

        private ExcelChartRangeSeries(IReadOnlyList<ExcelChartSeriesRange> source, Vector categories, Vector[] values) {
            _source = source;
            _categories = categories;
            _values = values;
        }

        internal int PointCount => _categories.Count;

        internal static ExcelChartRangeSeries Resolve(ExcelSheet owner, IReadOnlyList<ExcelChartSeriesRange> ranges) {
            if (ranges.Count == 0) throw new ArgumentException("At least one series range is required.", nameof(ranges));
            Vector? categories = null;
            var values = new Vector[ranges.Count];
            for (int i = 0; i < ranges.Count; i++) {
                ExcelChartSeriesRange item = ranges[i] ?? throw new ArgumentNullException(nameof(ranges), "Series ranges cannot contain null.");
                if (item.BubbleSizeRangeA1 != null) {
                    throw new ArgumentException("Bubble size ranges apply only to bubble charts.", nameof(ranges));
                }

                Vector itemCategories = Vector.Parse(owner, item.XRangeA1);
                if (categories == null) {
                    categories = itemCategories;
                } else if (!categories.SameCells(itemCategories)) {
                    throw new ArgumentException("Every series of a category chart must use the same category range.", nameof(ranges));
                }

                values[i] = Vector.Parse(owner, item.YRangeA1);
                if (values[i].Count != categories.Count) {
                    throw new ArgumentException($"Values range '{item.YRangeA1}' has {values[i].Count} cells but the category range has {categories.Count}.", nameof(ranges));
                }
            }

            return new ExcelChartRangeSeries(ranges, categories!, values);
        }

        internal void ValidateCache(ExcelChartData data) {
            if (data.Series.Count != _values.Length || data.Categories.Count != PointCount
                || data.Series.Any(series => series.Values.Count != PointCount)) {
                throw new ArgumentException("Cached chart data must have one series per range and one category and value per referenced cell.", nameof(data));
            }
        }

        /// <summary>
        /// Resolves a single-row or single-column range, unqualified on <paramref name="owner"/>, to its sheet-qualified
        /// formula and the numbers its cells hold now.
        /// </summary>
        internal static (string Formula, IReadOnlyList<double> Values) ResolveNumbers(ExcelSheet owner, string rangeA1, string parameterName) {
            Vector vector;
            try {
                vector = Vector.Parse(owner, rangeA1);
            } catch (ArgumentException exception) {
                throw new ArgumentException(exception.Message, parameterName, exception);
            }
            string?[] texts = ReadTexts(vector);
            var values = new double[texts.Length];
            for (int i = 0; i < values.Length; i++) values[i] = ExcelDocument.ParseChartNumber(texts[i]);
            return (vector.Formula, values);
        }

        /// <summary>Reads the snapshot cache from the referenced cells, the same way linked range charts do.</summary>
        internal ExcelChartData ReadCache() {
            string?[] categoryTexts = ReadTexts(_categories);
            var categories = new string[PointCount];
            for (int i = 0; i < categories.Length; i++) categories[i] = categoryTexts[i] ?? string.Empty;

            var series = new List<ExcelChartSeries>(_values.Length);
            for (int s = 0; s < _values.Length; s++) {
                string?[] raw = ReadTexts(_values[s]);
                var points = new double[raw.Length];
                for (int i = 0; i < points.Length; i++) points[i] = ExcelDocument.ParseChartNumber(raw[i]);
                series.Add(ExcelChartSeries.CreateOwned(NameAt(s, null), points));
            }

            return new ExcelChartData(categories, series);
        }

        /// <summary>
        /// Reads a range's cell texts, from deferred table rows when they hold them so the rows stay on the direct
        /// writer, otherwise from the cells; an empty cell reads as null.
        /// </summary>
        private static string?[] ReadTexts(Vector vector) {
            ExcelSheet sheet = vector.Sheet;
            if (sheet.Document.TryReadDeferredTabularCellTexts(sheet, vector.Count, vector.Cell, out string?[] deferred)) return deferred;
            var texts = new string?[vector.Count];
            for (int i = 0; i < texts.Length; i++) {
                (int row, int column) = vector.Cell(i);
                texts[i] = sheet.TryGetCellText(row, column, out string? text) ? text : null;
            }

            return texts;
        }

        internal IReadOnlyList<string> ResolveNames(ExcelChartData? data) {
            var names = new string[_values.Length];
            for (int i = 0; i < names.Length; i++) names[i] = NameAt(i, data);
            return names;
        }

        private string NameAt(int index, ExcelChartData? data) {
            if (!string.IsNullOrWhiteSpace(_source[index].Name)) return _source[index].Name;
            string? cached = data != null && index < data.Series.Count ? data.Series[index].Name : null;
            return string.IsNullOrWhiteSpace(cached) ? $"Series {index + 1}" : cached!;
        }

        /// <summary>Points each category-chart series at its own category and values ranges.</summary>
        internal void ApplyFormulas(ExcelPartRef chartPart) {
            OfficeXmlNode plotArea = chartPart.Root.Child(C, "chart").Child(C, "plotArea");
            if (plotArea.IsNone) return;
            string categoryFormula = _categories.Formula;
            foreach (OfficeXmlNode categories in plotArea.Descendants(C, "cat")) {
                OfficeXmlNode formula = categories.Child(C, "strRef").Child(C, "f");
                if (formula.IsNone) formula = categories.Child(C, "numRef").Child(C, "f");
                if (formula.Exists) formula.SetInnerText(categoryFormula);
            }

            foreach (OfficeXmlNode values in plotArea.Descendants(C, "val")) {
                if (!values.Parent.Is(C, "ser")) continue;
                uint? index = values.Parent.Child(C, "idx").UInt32Val();
                OfficeXmlNode formula = values.Child(C, "numRef").Child(C, "f");
                if (formula.Exists && index.HasValue && index.Value < (uint)_values.Length) {
                    formula.SetInnerText(_values[(int)index.Value].Formula);
                }
            }
        }

        /// <summary>A single-row or single-column worksheet range.</summary>
        private sealed class Vector {
            private Vector(ExcelSheet sheet, int top, int left, int bottom, int right) {
                Sheet = sheet;
                Top = top;
                Left = left;
                Bottom = bottom;
                Right = right;
            }

            internal ExcelSheet Sheet { get; }
            private int Top { get; }
            private int Left { get; }
            private int Bottom { get; }
            private int Right { get; }
            internal int Count => Math.Max(Bottom - Top, Right - Left) + 1;
            internal string Formula => ExcelChartUtils.BuildSheetQualifiedRange(Sheet.Name, ExcelChartUtils.BuildRangeA1(Top, Left, Bottom, Right));

            internal (int Row, int Column) Cell(int index) => Top == Bottom ? (Top, Left + index) : (Top + index, Left);

            internal bool SameCells(Vector other) =>
                ReferenceEquals(Sheet, other.Sheet) &&
                Top == other.Top && Left == other.Left && Bottom == other.Bottom && Right == other.Right;

            internal static Vector Parse(ExcelSheet owner, string rangeA1) {
                string qualified = ExcelChartUtils.EnsureSheetQualifiedRange(owner.Name, rangeA1);
                if (!ExcelChartUtils.TryParseSheetQualifiedRange(qualified, out string sheetName, out string reference)) {
                    throw new ArgumentException($"Invalid range '{rangeA1}'.", nameof(rangeA1));
                }

                int top, left, bottom, right;
                if (reference.Contains(":")) {
                    if (!ExcelA1.TryParseRange(reference, out top, out left, out bottom, out right)) {
                        throw new ArgumentException($"Invalid range '{rangeA1}'.", nameof(rangeA1));
                    }
                } else {
                    (top, left) = ExcelA1.ParseCellRef(reference);
                    bottom = top;
                    right = left;
                }

                if (top <= 0 || left <= 0 || bottom > ExcelA1.MaxRows || right > ExcelA1.MaxColumns) {
                    throw new ArgumentException($"Invalid range '{rangeA1}'.", nameof(rangeA1));
                }
                if (top != bottom && left != right) {
                    throw new ArgumentException($"Range '{rangeA1}' must be a single row or a single column.", nameof(rangeA1));
                }
                // The owning sheet needs no workbook lookup, which would materialize bulk-written rows.
                ExcelSheet? sheet = owner;
                if (!string.Equals(sheetName, owner.Name, StringComparison.OrdinalIgnoreCase) &&
                    (!owner.Document.TryGetSheet(sheetName, out sheet) || sheet == null)) {
                    throw new ArgumentException($"Range '{rangeA1}' refers to a missing sheet '{sheetName}'.", nameof(rangeA1));
                }

                return new Vector(sheet, top, left, bottom, right);
            }
        }
    }
}
