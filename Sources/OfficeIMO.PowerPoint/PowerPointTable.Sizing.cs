using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTable {

        /// <summary>
        ///     Sets the width of a specific column as a physical length.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetColumnWidth(int columnIndex, OfficeLength width) {
            long nativeWidth = width.ToEmus();
            ArgumentOutOfRangeException.ThrowIfNegative(columnIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columnIndex, ColumnCount);
            NthChild(GridNode, "gridCol", columnIndex).SetInt64Attribute("w", nativeWidth);
            SyncFrameWidthToGrid();
            MarkEdited();
            return this;
        }

        /// <summary>
        ///     Keeps the graphic frame equal to the table grid (sum of column widths and row heights). Office applications
        ///     draw the grid, so a frame that disagrees misplaces selection handles and makes
        ///     frame-based renderers stretch the table.
        /// </summary>
        internal void SyncFrameToGrid() {
            SyncFrameWidthToGrid();
            SyncFrameHeightToGrid();
        }

        internal void SyncFrameWidthToGrid() {
            long width = GridWidth();
            OfficeXmlNode extents = FrameExtents;
            if (!extents.IsNone && width > 0) {
                extents.SetInt64Attribute("cx", width);
                MarkEdited();
            }
        }

        internal void SyncFrameHeightToGrid() {
            long height = GridHeight();
            OfficeXmlNode extents = FrameExtents;
            if (!extents.IsNone && height > 0) {
                extents.SetInt64Attribute("cy", height);
                MarkEdited();
            }
        }

        /// <summary>Scales the column widths to a new frame width, so that the drawn table takes the size the frame was given.</summary>
        internal void ScaleColumnsToFrame() => ScaleToFrame(GridNode.Children(D, "gridCol").ToList(), "w", Width.ToEmus());

        /// <summary>Scales the row heights to a new frame height.</summary>
        internal void ScaleRowsToFrame() => ScaleToFrame(TableNode.Children(D, "tr").ToList(), "h", Height.ToEmus());

        private void ScaleToFrame(List<OfficeXmlNode> tracks, string attribute, long target) {
            // A frame without a size says nothing about the proportions, which could not be restored afterwards.
            if (target <= 0 || tracks.Count == 0) return;
            long[] sizes = tracks.Select(track => Math.Max(0L, track.Int64Attribute(attribute) ?? 0L)).ToArray();
            if (sizes.Sum() == 0) sizes = tracks.Select(static _ => 1L).ToArray();
            double total = sizes.Sum();
            long passed = 0, edge = 0;
            for (int i = 0; i < tracks.Count; i++) {
                // Rounding the edges instead of the sizes keeps the sum equal to the frame.
                passed += sizes[i];
                long next = (long)Math.Round(passed / total * target);
                tracks[i].SetInt64Attribute(attribute, next - edge);
                edge = next;
            }
            MarkEdited();
        }

        // The frame's a:ext in its p:xfrm, or none.
        private OfficeXmlNode FrameExtents => XmlElement.Child(OfficeXmlNamespaces.PresentationML, "xfrm").Child(D, "ext");

        private long GridWidth() {
            long width = 0;
            foreach (OfficeXmlNode column in GridNode.Children(D, "gridCol")) width += column.Int64Attribute("w") ?? 0L;
            return width;
        }

        private long GridHeight() {
            long height = 0;
            foreach (OfficeXmlNode row in TableNode.Children(D, "tr")) height += row.Int64Attribute("h") ?? 0L;
            return height;
        }


        /// <summary>
        ///     Gets the width of a specific column as a physical length.
        /// </summary>
        internal OfficeLength GetColumnWidth(int columnIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(columnIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columnIndex, ColumnCount);
            return OfficeLength.Emus(NthChild(GridNode, "gridCol", columnIndex).Int64Attribute("w") ?? 0L);
        }
        /// <summary>Sets physical sizes for the first rows or columns supplied.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetColumnWidths(params OfficeLength[] widths) {
            ArgumentNullException.ThrowIfNull(widths);
            int count = Math.Min(widths.Length, ColumnCount);
            for (int i = 0; i < count; i++) {
                SetColumnWidth(i, widths[i]);
            }
            return this;
        }

        /// <summary>
        ///     Sets column widths proportionally using ratios.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetColumnWidthsByRatio(params double[] ratios) {
            ArgumentNullException.ThrowIfNull(ratios);
            if (ratios.Length == 0) {
                throw new ArgumentException("At least one ratio is required.", nameof(ratios));
            }

            int count = Math.Min(ratios.Length, ColumnCount);
            double totalRatio = 0;
            for (int i = 0; i < count; i++) {
                if (ratios[i] <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(ratios), "Ratios must be positive.");
                }
                totalRatio += ratios[i];
            }

            long totalWidth = Width.ToEmus();
            if (totalWidth <= 0) {
                totalWidth = GridWidth();
            }
            if (totalWidth <= 0) {
                throw new InvalidOperationException("Table width is not available.");
            }

            long assigned = 0;
            for (int i = 0; i < count; i++) {
                long width = (long)Math.Round(totalWidth * (ratios[i] / totalRatio));
                SetColumnWidth(i, OfficeLength.Emus(width));
                assigned += width;
            }

            if (assigned != totalWidth && count > 0) {
                int adjustIndex = count - 1;
                OfficeXmlNode column = NthChild(GridNode, "gridCol", adjustIndex);
                column.SetInt64Attribute("w", (column.Int64Attribute("w") ?? 0) + (totalWidth - assigned));
            }
            SyncFrameWidthToGrid();
            MarkEdited();
            return this;
        }

        /// <summary>
        ///     Sets column widths evenly across the table width.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetColumnWidthsEvenly() {
            if (ColumnCount == 0) {
                return this;
            }
            SetColumnWidthsByRatio(Enumerable.Repeat(1d, ColumnCount).ToArray());
            return this;
        }

        /// <summary>
        ///     Sets the height of a specific row as a physical length.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetRowHeight(int rowIndex, OfficeLength height) {
            long nativeHeight = height.ToEmus();
            ArgumentOutOfRangeException.ThrowIfNegative(rowIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(rowIndex, RowCount);
            NthChild(TableNode, "tr", rowIndex).SetInt64Attribute("h", nativeHeight);
            SyncFrameHeightToGrid();
            MarkEdited();
            return this;
        }

        /// <summary>
        ///     Gets the height of a specific row as a physical length.
        /// </summary>
        internal OfficeLength GetRowHeight(int rowIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(rowIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(rowIndex, RowCount);
            return OfficeLength.Emus(NthChild(TableNode, "tr", rowIndex).Int64Attribute("h") ?? 0L);
        }
        /// <summary>Sets physical sizes for the first rows or columns supplied.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetRowHeights(params OfficeLength[] heights) {
            ArgumentNullException.ThrowIfNull(heights);
            int count = Math.Min(heights.Length, RowCount);
            for (int i = 0; i < count; i++) {
                SetRowHeight(i, heights[i]);
            }
            return this;
        }

        /// <summary>
        ///     Sets row heights evenly across the table height.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetRowHeightsEvenly() {
            if (RowCount == 0) {
                return this;
            }

            long totalHeight = Height.ToEmus();
            if (totalHeight <= 0) {
                totalHeight = GridHeight();
            }
            if (totalHeight <= 0) {
                return this;
            }

            long rowHeight = (long)Math.Floor(totalHeight / (double)RowCount);
            long assigned = 0;
            for (int i = 0; i < RowCount; i++) {
                SetRowHeight(i, OfficeLength.Emus(rowHeight));
                assigned += rowHeight;
            }

            if (assigned != totalHeight && RowCount > 0) {
                int adjustIndex = RowCount - 1;
                OfficeXmlNode row = NthChild(TableNode, "tr", adjustIndex);
                row.SetInt64Attribute("h", (row.Int64Attribute("h") ?? 0) + (totalHeight - assigned));
            }
            SyncFrameHeightToGrid();
            MarkEdited();
            return this;
        }

        /// <summary>
        ///     Sets row heights proportionally using ratios.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTable SetRowHeightsByRatio(params double[] ratios) {
            ArgumentNullException.ThrowIfNull(ratios);
            if (ratios.Length == 0) {
                throw new ArgumentException("At least one ratio is required.", nameof(ratios));
            }

            int count = Math.Min(ratios.Length, RowCount);
            double totalRatio = 0;
            for (int i = 0; i < count; i++) {
                if (ratios[i] <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(ratios), "Ratios must be positive.");
                }
                totalRatio += ratios[i];
            }

            long totalHeight = Height.ToEmus();
            if (totalHeight <= 0) {
                totalHeight = GridHeight();
            }
            if (totalHeight <= 0) {
                throw new InvalidOperationException("Table height is not available.");
            }

            long assigned = 0;
            for (int i = 0; i < count; i++) {
                long height = (long)Math.Round(totalHeight * (ratios[i] / totalRatio));
                SetRowHeight(i, OfficeLength.Emus(height));
                assigned += height;
            }

            if (assigned != totalHeight && count > 0) {
                int adjustIndex = count - 1;
                OfficeXmlNode row = NthChild(TableNode, "tr", adjustIndex);
                row.SetInt64Attribute("h", (row.Int64Attribute("h") ?? 0) + (totalHeight - assigned));
            }
            SyncFrameHeightToGrid();
            MarkEdited();
            return this;
        }

        private static long ToEmus(double points) {
            return (long)Math.Round(points * EmusPerPoint);
        }
    }
}
