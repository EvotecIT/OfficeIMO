using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// The cells a drawing covers on a sheet whose hidden rows and columns take no space. A drawing that starts in a hidden
    /// cell starts at the next visible one instead. One that moves and sizes with its cells covers the visible part of them;
    /// one that only moves keeps its size. Image and PDF output place pictures, charts, shapes and objects with this.
    /// </summary>
    internal readonly struct ExcelVisibleDrawingAnchor {
        private ExcelVisibleDrawingAnchor(Axis row, Axis column) {
            (Row, OffsetY, ToRow, ToOffsetY, Height) = (row.Index, OfficeLength.Emus(row.Offset), row.To, OfficeLength.Emus(row.ToOffset), OfficeLength.Emus(row.Size));
            (Column, OffsetX, ToColumn, ToOffsetX, Width) = (column.Index, OfficeLength.Emus(column.Offset), column.To, OfficeLength.Emus(column.ToOffset), OfficeLength.Emus(column.Size));
            IsHidden = row.IsHidden || column.IsHidden;
            IsAdjusted = row.IsAdjusted || column.IsAdjusted;
        }

        /// <summary>One-based cell the drawing starts in; the authored one when the drawing is hidden.</summary>
        internal int Row { get; }
        internal int Column { get; }
        internal OfficeLength OffsetX { get; }
        internal OfficeLength OffsetY { get; }
        /// <summary>One-based cell the drawing ends in, or null when the drawing has a size of its own.</summary>
        internal int? ToRow { get; }
        internal int? ToColumn { get; }
        internal OfficeLength ToOffsetX { get; }
        internal OfficeLength ToOffsetY { get; }
        /// <summary>The size on the sheet, around the turned outline of a drawing turned a quarter.</summary>
        internal OfficeLength Width { get; }
        internal OfficeLength Height { get; }
        /// <summary>True for a drawing that lies in hidden rows or columns alone.</summary>
        internal bool IsHidden { get; }
        /// <summary>True when the drawing starts or ends in a hidden row or column, so it differs from what the file says.</summary>
        internal bool IsAdjusted { get; }

        /// <summary>Reads a cell anchor. Without <paramref name="hiddenCells"/> hidden cells count as shown.</summary>
        internal static ExcelVisibleDrawingAnchor Read(OfficeXmlNode anchor, OfficeXmlNode transform, OpenXml.ExcelPartRef drawingsPart,
            OfficeLength width, OfficeLength height, ExcelWorksheetGeometryIndex? hiddenCells, bool defaultRowsHidden = false) {
            int? toRow = ExcelDrawingAnchorGeometry.TryGetToRow(anchor, out int endRow) ? endRow + 1 : null;
            int? toColumn = ExcelDrawingAnchorGeometry.TryGetToColumn(anchor, out int endColumn) ? endColumn + 1 : null;
            bool movesOnly = anchor.Attribute("editAs") is "oneCell" or "absolute";
            if (movesOnly) {
                // The ending marker of such a drawing only says where it ended when the file was saved.
                long storedWidth = ExcelDrawingAnchorGeometry.GetExtentCx(anchor, transform, drawingsPart);
                long storedHeight = ExcelDrawingAnchorGeometry.GetExtentCy(anchor, transform, drawingsPart);
                if (storedWidth > 0L && storedHeight > 0L) {
                    (toRow, toColumn) = (null, null);
                    (width, height) = (OfficeLength.Emus(storedWidth), OfficeLength.Emus(storedHeight));
                }
            }
            return Resolve(
                (ExcelDrawingAnchorGeometry.FromRow(anchor) + 1, ExcelDrawingAnchorGeometry.FromRowOffset(anchor), toRow, ExcelDrawingAnchorGeometry.ToRowOffset(anchor)),
                (ExcelDrawingAnchorGeometry.FromColumn(anchor) + 1, ExcelDrawingAnchorGeometry.FromColumnOffset(anchor), toColumn, ExcelDrawingAnchorGeometry.ToColumnOffset(anchor)),
                width, height, hiddenCells, defaultRowsHidden, anchor.Attribute("editAs") == "absolute");
        }

        internal static ExcelVisibleDrawingAnchor Resolve((int From, long Offset, int? To, long ToOffset) rows, (int From, long Offset, int? To, long ToOffset) columns,
            OfficeLength width, OfficeLength height, ExcelWorksheetGeometryIndex? hiddenCells, bool defaultRowsHidden = false, bool staysInPlace = false) =>
            new(ResolveAxis(rows, height.ToEmus(), hiddenCells, false, defaultRowsHidden, staysInPlace),
                ResolveAxis(columns, width.ToEmus(), hiddenCells, true, false, staysInPlace));

        private static Axis ResolveAxis((int From, long Offset, int? To, long ToOffset) marker, long size, ExcelWorksheetGeometryIndex? cells,
            bool horizontal, bool defaultRowsHidden, bool staysInPlace) {
            var authored = new Axis(marker.From, marker.Offset, marker.To, marker.ToOffset, size, false, false);
            int sheetEnd = horizontal ? ExcelA1.MaxColumns : ExcelA1.MaxRows;
            if (cells == null || marker.From < 1 || marker.From > sheetEnd) return authored;
            bool IsHiddenCell(int index) => cells.IsHidden(index, horizontal, defaultRowsHidden);
            bool moved = IsHiddenCell(marker.From);
            int? to = marker.To >= marker.From ? marker.To : null;
            bool endsHidden = to is int end && IsHiddenCell(end);
            // The size that the file gives leaves out rows hidden by themselves, but not those hidden by default.
            bool spansUndefinedRows = defaultRowsHidden && !horizontal && to > marker.From;
            if (!moved && !endsHidden && !spansUndefinedRows) return authored;

            // An offset into a hidden cell has no length left.
            long offset = moved ? 0L : marker.Offset, toOffset = endsHidden ? 0L : marker.ToOffset;
            int start = marker.From;
            var hidden = new Axis(marker.From, marker.Offset, marker.To, marker.ToOffset, size, true, true);
            if (moved) {
                // A file can name any ending cell, so the search ends with the sheet or the longest supported anchor.
                int limit = Math.Min(Math.Min(sheetEnd, marker.From + ExcelImageExportLimits.MaximumAnchorSpanCells), to ?? int.MaxValue);
                decimal remaining = (decimal)marker.Offset + size;
                while (IsHiddenCell(start)) {
                    // A drawing with its own size reaches as far as it would with the hidden cells shown.
                    if (to == null && !staysInPlace && (remaining -= cells.GetShownLength(start, horizontal).ToEmus()) <= 0M) return hidden;
                    if (++start > limit) return hidden;
                }
                if (start == to && toOffset <= 0L) return hidden;
            }
            if (to is int last && ExcelImageExportLimits.IsValidMarkerSpan(start - 1, last - 1, sheetEnd)) {
                decimal visible = (decimal)toOffset - offset;
                for (int index = start; index < last; index++) {
                    if (!IsHiddenCell(index)) visible += (horizontal ? cells.GetColumnLength(index) : cells.GetRowLength(index)).ToEmus();
                }
                // What is left lies in the hidden cells the drawing ends in.
                if (visible <= 0M) return hidden;
                size = (long)Math.Min(long.MaxValue, visible);
            }
            return new Axis(start, offset, to, toOffset, size, false, true);
        }

        private readonly struct Axis {
            internal Axis(int index, long offset, int? to, long toOffset, long size, bool isHidden, bool isAdjusted) =>
                (Index, Offset, To, ToOffset, Size, IsHidden, IsAdjusted) = (index, offset, to, toOffset, size, isHidden, isAdjusted);

            internal int Index { get; }
            internal long Offset { get; }
            internal int? To { get; }
            internal long ToOffset { get; }
            internal long Size { get; }
            internal bool IsHidden { get; }
            internal bool IsAdjusted { get; }
        }
    }
}
