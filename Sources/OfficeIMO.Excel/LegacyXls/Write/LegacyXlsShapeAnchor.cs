using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>The cells that a picture or chart covers, as a BIFF8 worksheet drawing stores them.</summary>
    internal readonly struct LegacyXlsShapeAnchor {
        private const int LastColumn = 255, LastRow = 65535;
        private readonly int[] _values;

        private LegacyXlsShapeAnchor(bool isCut, params int[] values) {
            IsCut = isCut;
            _values = values;
        }

        /// <summary>Whether the object starts before the first cell or reaches past the BIFF8 grid, and so isn't quite where it should be.</summary>
        internal bool IsCut { get; }

        /// <summary>Finds the cells of a drawing object, or returns false when it starts beyond the BIFF8 grid.</summary>
        internal static bool TryCreate(OfficeXmlNode element, ExcelPartRef part, ExcelWorksheetGeometryIndex geometry, out LegacyXlsShapeAnchor result) {
            result = default;
            OfficeXmlNode anchor = ExcelDrawingAnchorGeometry.FindAnchor(element);
            bool isAbsolute = anchor.LocalName == "absoluteAnchor", hasTwoCells = anchor.LocalName == "twoCellAnchor";
            int startColumn = ExcelDrawingAnchorGeometry.FromColumn(anchor), startRow = ExcelDrawingAnchorGeometry.FromRow(anchor);
            long startX = ExcelDrawingAnchorGeometry.FromColumnOffset(anchor), startY = ExcelDrawingAnchorGeometry.FromRowOffset(anchor);
            long endX = ExcelDrawingAnchorGeometry.ToColumnOffset(anchor), endY = ExcelDrawingAnchorGeometry.ToRowOffset(anchor);
            int endColumn = 0, endRow = 0;
            int flags = ExcelDrawingAnchorGeometry.GetPlacement(anchor) switch {
                ExcelDrawingPlacement.MoveAndSize => 0,
                ExcelDrawingPlacement.MoveOnly => 2,
                _ => 3
            };
            // An offset may point outside its cell, and an object that doesn't resize with its cells keeps its own size when they
            // change. Such objects get the cells that they really cover.
            OfficeXmlNode size = TransformOf(element).Child(ExcelChartXml.A, "ext");
            bool hasOwnSize = flags != 0 && size.Int64Attribute("cx") > 0 && size.Int64Attribute("cy") > 0;
            bool isCut = false;
            bool IsInside(long offset, OfficeLength size) => offset >= 0 && offset <= size.ToEmus();
            if (!hasTwoCells || hasOwnSize || !ExcelDrawingAnchorGeometry.TryGetToRow(anchor, out endRow) || !ExcelDrawingAnchorGeometry.TryGetToColumn(anchor, out endColumn)
                || !IsInside(startX, geometry.GetColumnLength(startColumn + 1)) || !IsInside(startY, geometry.GetRowLength(startRow + 1))
                || !IsInside(endX, geometry.GetColumnLength(endColumn + 1)) || !IsInside(endY, geometry.GetRowLength(endRow + 1))) {
                if (!isAbsolute) {
                    if (!hasTwoCells) flags = 2;
                    if (startColumn > LastColumn || startRow > LastRow) return false;
                }
                (long x, long y, long width, long height) = GetBounds(element, part, geometry);
                // Nothing can start before the first cell.
                isCut = x < 0 || y < 0;
                (startColumn, startX) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, x, horizontal: true);
                (startRow, startY) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, y, horizontal: false);
                (endColumn, endX) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, x + width, horizontal: true);
                (endRow, endY) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, y + height, horizontal: false);
            }
            if (startColumn is < 0 or > LastColumn || startRow is < 0 or > LastRow) return false;
            // An object that runs past the grid ends at its last cell.
            isCut |= endColumn > LastColumn + 1 || endColumn == LastColumn + 1 && endX > 0 || endRow > LastRow + 1 || endRow == LastRow + 1 && endY > 0;
            if (endColumn > LastColumn) (endColumn, endX) = (LastColumn, long.MaxValue);
            if (endRow > LastRow) (endRow, endY) = (LastRow, long.MaxValue);
            result = new LegacyXlsShapeAnchor(isCut, flags,
                startColumn, Fraction(startX, geometry.GetColumnLength(startColumn + 1), 1024), startRow, Fraction(startY, geometry.GetRowLength(startRow + 1), 256),
                endColumn, Fraction(endX, geometry.GetColumnLength(endColumn + 1), 1024), endRow, Fraction(endY, geometry.GetRowLength(endRow + 1), 256));
            return true;
        }

        /// <summary>Uses the cells of a form control: the column and row of two corners, each followed by its offset in EMUs.</summary>
        internal static bool TryCreate(long[] corners, int placement, ExcelWorksheetGeometryIndex geometry, out LegacyXlsShapeAnchor result) {
            result = default;
            if (corners[0] is < 0 or > LastColumn || corners[2] is < 0 or > LastRow) return false;
            var values = new int[9];
            values[0] = placement;
            for (int index = 0; index < corners.Length; index += 2) {
                bool isColumn = index % 4 == 0;
                int last = isColumn ? LastColumn : LastRow, units = isColumn ? 1024 : 256, cell = (int)Math.Max(0, Math.Min(last, corners[index]));
                values[index + 1] = cell;
                values[index + 2] = corners[index] > last ? units - 1 : Fraction(corners[index + 1], isColumn ? geometry.GetColumnLength(cell + 1) : geometry.GetRowLength(cell + 1), units);
            }
            result = new LegacyXlsShapeAnchor(corners[4] > LastColumn || corners[6] > LastRow, values);
            return true;
        }

        /// <summary>The place of the object in columns and rows.</summary>
        internal (double Left, double Top, double Right, double Bottom) Bounds =>
            (_values[1] + _values[2] / 1024D, _values[3] + _values[4] / 256D, _values[5] + _values[6] / 1024D, _values[7] + _values[8] / 256D);

        // A chart has its transform directly in its frame.
        private static OfficeXmlNode TransformOf(OfficeXmlNode element) => element.LocalName == "graphicFrame"
            ? element.Child(ExcelChartXml.Xdr, "xfrm") : ExcelDrawingAnchorGeometry.TransformOf(element);

        /// <summary>The place and size of a drawing object. One without a size of its own has that of the cells it is anchored to.</summary>
        internal static (long X, long Y, long Width, long Height) GetBounds(OfficeXmlNode element, ExcelPartRef part, ExcelWorksheetGeometryIndex geometry) {
            OfficeXmlNode anchor = ExcelDrawingAnchorGeometry.FindAnchor(element);
            (long x, long y, long width, long height) = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(anchor, TransformOf(element), part, geometry);
            if (width <= 0 && ExcelDrawingAnchorGeometry.TryGetToColumn(anchor, out int column))
                width = Math.Max(0, ExcelDrawingAnchorGeometry.ColumnStartEmu(geometry, column) + ExcelDrawingAnchorGeometry.ToColumnOffset(anchor) - x);
            if (height <= 0 && ExcelDrawingAnchorGeometry.TryGetToRow(anchor, out int row))
                height = Math.Max(0, ExcelDrawingAnchorGeometry.RowStartEmu(geometry, row) + ExcelDrawingAnchorGeometry.ToRowOffset(anchor) - y);
            return (x, y, width, height);
        }

        // BIFF8 measures into a cell in fractions of its width (1/1024) and height (1/256).
        private static int Fraction(long offset, OfficeLength length, int units) {
            long size = length.ToEmus();
            return size <= 0 || offset <= 0 ? 0 : (int)Math.Min(units - 1, Math.Round((double)offset / size * units));
        }

        internal byte[] ToBytes() {
            using var stream = new MemoryStream();
            foreach (int value in _values) LegacyXlsOfficeArt.WriteUInt16(stream, checked((ushort)value));
            return stream.ToArray();
        }
    }
}
