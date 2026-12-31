using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        private const double MinimumColumnGapPoints = 12D;
        private const double MaximumColumnGapPoints = 36D;

        /// <summary>One stretch of the page with its own number of columns; it becomes a continuous Word section.</summary>
        private sealed class ColumnRegion {
            internal ColumnRegion(int start, ImportItem? first) {
                Start = start;
                First = first;
            }

            internal int Start { get; }
            /// <summary>The item the region begins with; null on a page without items.</summary>
            internal ImportItem? First { get; }
            internal List<SourceColumn> Columns { get; } = new();
            /// <summary>Items that were read out of the order of the columns.</summary>
            internal int Misplaced { get; set; }
            /// <summary>Items that begin a column which Word would not begin there by itself.</summary>
            internal HashSet<ImportItem> ColumnBreaks { get; } = new();
        }

        private sealed class SourceColumn {
            internal SourceColumn(int start, ItemBounds bounds) {
                Start = start;
                Left = bounds.Left;
                Top = bounds.Top;
                Right = bounds.Right;
                Bottom = bounds.Bottom;
            }

            internal int Start { get; }
            internal double Left { get; private set; }
            internal double Top { get; private set; }
            internal double Right { get; private set; }
            internal double Bottom { get; private set; }

            internal void Add(ItemBounds bounds) {
                Left = Math.Min(Left, bounds.Left);
                Top = Math.Min(Top, bounds.Top);
                Right = Math.Max(Right, bounds.Right);
                Bottom = Math.Max(Bottom, bounds.Bottom);
            }
        }

        /// <summary>
        /// Finds the columns of a page from the places of its items in reading order: text that continues to the right of
        /// the text before it, and beside it, is the next column. The region ends with the first item below all columns.
        /// A page without columns is one region.
        /// </summary>
        private static List<ColumnRegion> FindColumnRegions(PdfCore.PdfLogicalPage page, List<ImportItem> items) {
            const double tolerance = 3D;
            (double pageWidth, double pageHeight) = page.GetVisualPageSize();
            var regions = new List<ColumnRegion>();
            var region = new ColumnRegion(0, items.Count > 0 ? items[0] : null);
            regions.Add(region);
            for (int index = 0; index < items.Count; index++) {
                if (index > 0 && items[index].SpansColumns != items[index - 1].SpansColumns) {
                    region = new ColumnRegion(index, items[index]);
                    regions.Add(region);
                }
                if (items[index].Bounds is not ItemBounds bounds) continue;
                List<SourceColumn> columns = region.Columns;
                if (columns.Count == 0) {
                    columns.Add(new SourceColumn(index, bounds));
                    continue;
                }

                SourceColumn last = columns[columns.Count - 1];
                int beside = FindItemsBeside(items, last.Start, index, bounds, tolerance);
                if (beside < index) {
                    if (columns.Count == 1) {
                        // A heading over both columns is not part of the first one.
                        while (beside < index - 1 && items[beside].Kind == ImportItemKind.Heading &&
                            (items[beside].Bounds is not ItemBounds heading || heading.Bottom <= bounds.Top + tolerance)) beside++;
                        if (beside > last.Start) {
                            region = new ColumnRegion(beside, items[beside]);
                            regions.Add(region);
                        }
                        SourceColumn first = CollectColumn(items, beside, index);
                        region.Columns.Clear();
                        region.Columns.Add(first);
                        region.Columns.Add(new SourceColumn(index, bounds));
                        continue;
                    }
                    if (beside == last.Start) {
                        columns.Add(new SourceColumn(index, bounds));
                        continue;
                    }
                }

                if (columns.Count > 1 && bounds.Left < columns[columns.Count - 2].Right - tolerance) {
                    if (bounds.Top >= columns.Max(static column => column.Bottom) - tolerance) {
                        region = new ColumnRegion(index, items[index]);
                        region.Columns.Add(new SourceColumn(index, bounds));
                        regions.Add(region);
                    } else {
                        region.Misplaced++;
                    }
                    continue;
                }
                last.Add(bounds);
            }

            for (int index = 0; index < regions.Count; index++) {
                int end = index + 1 < regions.Count ? regions[index + 1].Start : items.Count;
                if (!HasRealColumns(regions[index], items, end, pageWidth)) KeepFirstColumn(regions[index]);
            }
            for (int index = regions.Count - 1; index > 0; index--) {
                if (regions[index].Columns.Count < 2 && regions[index - 1].Columns.Count < 2) regions.RemoveAt(index);
            }
            for (int index = 0; index < regions.Count; index++) FindColumnBreaks(regions[index], items, isLast: index == regions.Count - 1, pageHeight);
            return regions;
        }

        /// <summary>
        /// Moves tables and pictures that reach over several columns out of the text that flows around them: before the
        /// columns, or after them when the columns begin in the middle of a sentence.
        /// </summary>
        private static void MoveItemsAcrossColumns(PdfCore.PdfLogicalPage page, List<ImportItem> items) {
            double[] widths = items.Where(static item => item.Kind == ImportItemKind.Paragraph && item.Lines.Count >= 3 && item.Bounds != null)
                .Select(static item => item.Bounds!.Value.Right - item.Bounds!.Value.Left).OrderBy(static width => width).ToArray();
            if (widths.Length < 4) return;
            double limit = widths[widths.Length / 2] * 1.4D;
            bool IsWide(ImportItem item) => item.Bounds is ItemBounds bounds && bounds.Right - bounds.Left > limit;
            for (int index = 0; index < items.Count; index++) {
                if (items[index].SpansColumns || !IsWide(items[index]) || items[index].Kind is not (ImportItemKind.Table or ImportItemKind.Image or ImportItemKind.Figure)) continue;
                // Its heading and notes go with it.
                int start = index, end = index + 1;
                while (start > 0 && IsWide(items[start - 1]) || start > 1 && items[start - 1].Bounds == null && IsWide(items[start - 2])) start--;
                while (end < items.Count && IsWide(items[end])) end++;
                List<ImportItem> rest = items.Where((item, position) => position < start || position >= end).ToList();
                List<ColumnRegion> regions = FindColumnRegions(page, rest);
                int regionIndex = regions.FindLastIndex(region => region.Start < start);
                if (regionIndex < 0 || regions[regionIndex].Columns.Count < 2) continue;
                int regionStart = regions[regionIndex].Start, regionEnd = regionIndex + 1 < regions.Count ? regions[regionIndex + 1].Start : rest.Count;
                if (start >= regionEnd) continue;
                ImportItem? first = rest.Skip(regionStart).FirstOrDefault(static item => item.Lines.Count > 0);
                bool after = first?.Kind == ImportItemKind.Paragraph && first.Lines[0].Text.Length > 0 && char.IsLower(first.Lines[0].Text[0]);
                List<ImportItem> wide = items.GetRange(start, end - start);
                foreach (ImportItem item in wide) item.SpansColumns = true;
                rest.InsertRange(after ? regionEnd : regionStart, wide);
                items.Clear();
                items.AddRange(rest);
                index = -1;
            }
        }

        /// <summary>
        /// The first of the items before <paramref name="index"/> that all lie left of the given bounds, when they reach
        /// down beside them; otherwise <paramref name="index"/>.
        /// </summary>
        private static int FindItemsBeside(List<ImportItem> items, int first, int index, ItemBounds bounds, double tolerance) {
            int start = index;
            double bottom = double.NegativeInfinity;
            for (int candidate = index - 1; candidate >= first; candidate--) {
                if (items[candidate].Bounds is ItemBounds before) {
                    if (before.Right > bounds.Left + tolerance) break;
                    bottom = Math.Max(bottom, before.Bottom);
                }
                start = candidate;
            }
            return bottom > bounds.Top + tolerance ? start : index;
        }

        private static SourceColumn CollectColumn(List<ImportItem> items, int start, int end) {
            SourceColumn? column = null;
            for (int index = start; index < end; index++) {
                if (items[index].Bounds is not ItemBounds bounds) continue;
                if (column == null) column = new SourceColumn(start, bounds);
                else column.Add(bounds);
            }
            return column!;
        }

        private static void KeepFirstColumn(ColumnRegion region) {
            if (region.Columns.Count > 1) region.Columns.RemoveRange(1, region.Columns.Count - 1);
        }

        /// <summary>Labels beside their values, or short captions beside a drawing, are no columns of running text.</summary>
        private static bool HasRealColumns(ColumnRegion region, List<ImportItem> items, int end, double pageWidth) {
            if (region.Columns.Count < 2 || region.Misplaced * 5 > end - region.Start) return false;
            for (int index = 0; index < region.Columns.Count; index++) {
                SourceColumn column = region.Columns[index];
                if (column.Right - column.Left < pageWidth * 0.15D) return false;
                if (index > 0 && Math.Min(column.Bottom, region.Columns[index - 1].Bottom) - Math.Max(column.Top, region.Columns[index - 1].Top) < 24D) return false;
                int columnEnd = index + 1 < region.Columns.Count ? region.Columns[index + 1].Start : end;
                int lines = 0;
                bool hasObject = false;
                for (int item = column.Start; item < columnEnd; item++) {
                    lines += items[item].ListItem?.Lines.Count ?? items[item].Lines.Count;
                    hasObject |= items[item].Kind is ImportItemKind.Image or ImportItemKind.Table or ImportItemKind.Figure;
                }
                if (lines < 3 && !hasObject) return false;
            }
            return true;
        }

        /// <summary>
        /// Text flows from one column to the next by itself. A column that ends well above the others, or above the end of
        /// the page when nothing follows, needs a break to keep its content.
        /// </summary>
        private static void FindColumnBreaks(ColumnRegion region, List<ImportItem> items, bool isLast, double pageHeight) {
            if (region.Columns.Count < 2) return;
            double limit = (isLast ? pageHeight * 0.9D : region.Columns.Max(static column => column.Bottom)) - pageHeight * 0.12D;
            for (int index = 1; index < region.Columns.Count; index++) {
                if (region.Columns[index - 1].Bottom < limit) region.ColumnBreaks.Add(items[region.Columns[index].Start]);
            }
        }

        /// <summary>Gives the section the columns of the region, widened in proportion to the text width of the section.</summary>
        private static void ApplyColumns(WordSection section, ColumnRegion? region) {
            if (region == null || region.Columns.Count < 2) {
                UseOneColumn();
                return;
            }

            int count = region.Columns.Count;
            var widths = new double[count];
            var gaps = new double[count];
            for (int index = 0; index < count; index++) {
                SourceColumn column = region.Columns[index];
                if (index + 1 < count) {
                    double next = region.Columns[index + 1].Left;
                    gaps[index] = Math.Max(MinimumColumnGapPoints, Math.Min(MaximumColumnGapPoints, next - column.Right));
                    widths[index] = Math.Max(1D, next - column.Left - gaps[index]);
                } else {
                    // Ragged lines end before the column does; it is usually as wide as the one before it.
                    double width = column.Right - column.Left;
                    widths[index] = width < widths[index - 1] && width > widths[index - 1] * 0.75D ? widths[index - 1] : width;
                }
            }

            double available = GetSectionTextWidth(section) - gaps.Sum();
            double total = widths.Sum();
            if (available < count * 36D) {
                region.ColumnBreaks.Clear();
                UseOneColumn();
                return;
            }
            bool equal = widths.Max() - widths.Min() <= total / count * 0.08D && gaps.Take(count - 1).Max() - gaps.Take(count - 1).Min() < 1D;
            // Rounded up to whole twips, the columns would be wider than the text area.
            section.ColumnDefinitions = equal
                ? Array.Empty<WordSectionColumn>()
                : widths.Select((width, index) => new WordSectionColumn(OfficeLength.Points(Math.Floor((width / total * available - 0.05D) * 20D) / 20D),
                    index + 1 < count ? OfficeLength.Points(gaps[index]) : (OfficeLength?)null)).ToArray();
            if (!equal) return;
            section.ColumnCount = count;
            section.ColumnsSpace = OfficeLength.Points(gaps[0]);

            // A new section starts with the columns of the one before it.
            void UseOneColumn() {
                if (section.ColumnCount <= 1) return;
                section.ColumnDefinitions = Array.Empty<WordSectionColumn>();
                section.ColumnCount = 1;
            }
        }

        private static double GetSectionTextWidth(WordSection section) =>
            (section.PageSetup.Size.Width?.ToPoints() ?? 612D) -
            (section.PageSetup.Margins.Left?.ToPoints() ?? 0D) - (section.PageSetup.Margins.Right?.ToPoints() ?? 0D);

        /// <summary>The width of the narrowest column of the section.</summary>
        private static double GetSectionColumnWidth(WordSection section) {
            IReadOnlyList<WordSectionColumn> definitions = section.ColumnDefinitions;
            if (definitions.Count > 0) return definitions.Min(static column => column.Width.ToPoints());
            int count = Math.Max(1, section.ColumnCount ?? 1);
            return (GetSectionTextWidth(section) - (count - 1) * (section.ColumnsSpace?.ToPoints() ?? 36D)) / count;
        }

        /// <summary>
        /// Joins a sentence that the end of a column cut in two, so that it stays one paragraph when the text reflows.
        /// </summary>
        private static void JoinParagraphsAcrossColumns(List<ImportItem> items, List<ColumnRegion> regions, PdfCore.PdfLineBreakWords? words) {
            var joined = new HashSet<ImportItem>();
            foreach (ColumnRegion region in regions) {
                // From the last column back, so that a paragraph can run through several columns.
                for (int index = region.Columns.Count - 1; index > 0; index--) {
                    int start = region.Columns[index].Start;
                    ImportItem next = items[start], previous = items[start - 1];
                    if (region.ColumnBreaks.Contains(next) || next.Kind != ImportItemKind.Paragraph || previous.Kind != ImportItemKind.Paragraph ||
                        next.Lines.Count == 0 || previous.Lines.Count == 0 ||
                        Math.Abs(next.Lines[0].FontSize - previous.Lines[previous.Lines.Count - 1].FontSize) > 0.5D ||
                        !ContinuesSentence(previous.Lines[previous.Lines.Count - 1].Text, next.Lines[0].Text)) continue;
                    ItemBounds? bounds = previous.Bounds;
                    previous.Append(next, words);
                    previous.Bounds = bounds;
                    joined.Add(next);
                }
            }
            items.RemoveAll(joined.Contains);
        }

        /// <summary>Starts the next column with the paragraph.</summary>
        private static void BreakColumnBefore(WordParagraph paragraph) {
            const int W = OfficeXmlNamespaces.WordprocessingML;
            OfficeXmlNode node = paragraph.ParagraphNode;
            OfficeXmlNode run = node.CreateElement(W, "r");
            run.Append(run.CreateElement(W, "br")).SetAttribute(W, "type", "column");
            OfficeXmlNode properties = node.Child(W, "pPr");
            node.InsertBefore(run, properties.Exists ? properties.NextSibling : node.FirstChild);
        }
    }
}
