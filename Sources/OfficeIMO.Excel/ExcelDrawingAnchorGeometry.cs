using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Reads and edits the one-cell, two-cell and absolute anchors that position pictures and shapes on a worksheet
    /// drawing. <c>transform</c> is the drawing's own <c>a:xfrm</c>, kept in step with the anchor extent.
    /// </summary>
    internal static class ExcelDrawingAnchorGeometry {
        internal static bool IsAnchor(OfficeXmlNode node)
            => node.Is(Xdr, "oneCellAnchor") || node.Is(Xdr, "twoCellAnchor") || node.Is(Xdr, "absoluteAnchor");

        /// <summary>The anchor that holds <paramref name="content"/>, including content nested in a group.</summary>
        internal static OfficeXmlNode FindAnchor(OfficeXmlNode content) {
            for (OfficeXmlNode node = content.Parent; !node.IsNone; node = node.Parent) {
                if (IsAnchor(node)) return node;
            }
            throw new InvalidOperationException("The drawing is not in a drawing anchor.");
        }

        internal static ExcelImagePlacement GetPlacement(OfficeXmlNode anchor) {
            if (!anchor.Is(Xdr, "twoCellAnchor")) return ExcelImagePlacement.FreeFloating;
            string? editAs = anchor.Attribute("editAs");
            if (editAs == "oneCell") return ExcelImagePlacement.MoveOnly;
            if (editAs == "absolute") return ExcelImagePlacement.FreeFloating;
            return ExcelImagePlacement.MoveAndSize;
        }

        internal static int FromRow(OfficeXmlNode anchor) => ParseMarkerIndex(anchor.Child(Xdr, "from").ChildText(Xdr, "row"));
        internal static int FromColumn(OfficeXmlNode anchor) => ParseMarkerIndex(anchor.Child(Xdr, "from").ChildText(Xdr, "col"));
        internal static long FromColumnOffset(OfficeXmlNode anchor) => ParseMarkerOffset(anchor.Child(Xdr, "from").ChildText(Xdr, "colOff"));
        internal static long FromRowOffset(OfficeXmlNode anchor) => ParseMarkerOffset(anchor.Child(Xdr, "from").ChildText(Xdr, "rowOff"));

        internal static bool TryGetToRow(OfficeXmlNode anchor, out int row)
            => int.TryParse(anchor.Child(Xdr, "to").ChildText(Xdr, "row"), out row) && row >= 0;

        internal static bool TryGetToColumn(OfficeXmlNode anchor, out int column)
            => int.TryParse(anchor.Child(Xdr, "to").ChildText(Xdr, "col"), out column) && column >= 0;

        internal static long ToColumnOffset(OfficeXmlNode anchor) => ParseMarkerOffset(anchor.Child(Xdr, "to").ChildText(Xdr, "colOff"));
        internal static long ToRowOffset(OfficeXmlNode anchor) => ParseMarkerOffset(anchor.Child(Xdr, "to").ChildText(Xdr, "rowOff"));

        internal static long GetExtentCx(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart)
            => GetExtent(anchor, transform, drawingsPart, horizontal: true);

        internal static long GetExtentCy(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart)
            => GetExtent(anchor, transform, drawingsPart, horizontal: false);

        private static long GetExtent(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, bool horizontal) {
            if (TryGetTwoCellAnchorSizeEmu(anchor, drawingsPart, horizontal, out long twoCellEmu)) {
                return twoCellEmu;
            }

            string attribute = horizontal ? "cx" : "cy";
            long? anchorExtent = anchor.Child(Xdr, "ext").Int64Attribute(attribute);
            if (anchorExtent.HasValue && anchorExtent.Value > 0) {
                return anchorExtent.Value;
            }

            long? shapeExtent = transform.Child(A, "ext").Int64Attribute(attribute);
            return shapeExtent.HasValue && shapeExtent.Value > 0 ? shapeExtent.Value : 0L;
        }

        internal static bool TryGetAbsoluteBounds(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart,
            out OfficeLength x, out OfficeLength y, out OfficeLength width, out OfficeLength height) {
            x = y = width = height = OfficeLength.Zero;
            if (!anchor.Is(Xdr, "absoluteAnchor")) return false;
            OfficeXmlNode position = anchor.Child(Xdr, "pos");
            OfficeXmlNode extent = anchor.Child(Xdr, "ext");
            x = OfficeLength.Emus(position.Int64Attribute("x") ?? 0L);
            y = OfficeLength.Emus(position.Int64Attribute("y") ?? 0L);
            width = OfficeLength.Emus(extent.Int64Attribute("cx") ?? 0L);
            height = OfficeLength.Emus(extent.Int64Attribute("cy") ?? 0L);
            if (width <= OfficeLength.Zero || height <= OfficeLength.Zero) {
                width = OfficeLength.Emus(GetExtentCx(anchor, transform, drawingsPart));
                height = OfficeLength.Emus(GetExtentCy(anchor, transform, drawingsPart));
            }
            return width > OfficeLength.Zero && height > OfficeLength.Zero;
        }

        internal static void SetTwoCellEndingMarker(OfficeXmlNode anchor, int toRow, int toColumn, OfficeLength toOffsetX, OfficeLength toOffsetY) {
            ArgumentOutOfRangeException.ThrowIfLessThan(toRow, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(toColumn, 1);
            OfficeXmlNode toMarker = anchor.Is(Xdr, "twoCellAnchor") ? anchor.Child(Xdr, "to") : default;
            if (toMarker.IsNone) {
                throw new InvalidOperationException("Only two-cell anchored drawings expose an ending marker.");
            }

            SetMarkerText(toMarker, "row", (toRow - 1).ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "col", (toColumn - 1).ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "rowOff", toOffsetY.ToEmus().ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "colOff", toOffsetX.ToEmus().ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>Sets the extent of any anchor kind; a two-cell anchor moves its ending marker to cover the size.</summary>
        internal static void SetSize(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, OfficeLength width, OfficeLength height) {
            long cx = width.ToEmus();
            long cy = height.ToEmus();
            OfficeXmlNode extent = anchor.Child(Xdr, "ext");
            if (extent.Exists) {
                extent.SetInt64Attribute("cx", cx);
                extent.SetInt64Attribute("cy", cy);
            } else if (anchor.Is(Xdr, "twoCellAnchor")) {
                ResizeTwoCellAnchor(anchor, drawingsPart, width, height);
            }

            OfficeXmlNode transformExtents = transform.Child(A, "ext");
            if (transformExtents.Exists) {
                transformExtents.SetInt64Attribute("cx", cx);
                transformExtents.SetInt64Attribute("cy", cy);
            }
        }

        /// <summary>Moves a cell-anchored drawing to a new starting cell, keeping its size.</summary>
        internal static void MoveTo(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart,
            int row, int column, OfficeLength offsetX, OfficeLength offsetY) {
            if (row <= 0 || row > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(row), "Row must be between 1 and the Excel row limit.");
            if (column <= 0 || column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(column), "Column must be between 1 and the Excel column limit.");

            OfficeXmlNode marker = anchor.Child(Xdr, "from");
            if (marker.IsNone) {
                throw new NotSupportedException("Only drawings anchored to worksheet cells can be moved. Absolute anchors do not have a cell marker.");
            }

            OfficeLength width = OfficeLength.Emus(GetExtentCx(anchor, transform, drawingsPart));
            OfficeLength height = OfficeLength.Emus(GetExtentCy(anchor, transform, drawingsPart));
            int previousColumn = ParseMarkerIndex(marker.ChildText(Xdr, "col"));
            int previousRow = ParseMarkerIndex(marker.ChildText(Xdr, "row"));
            long previousColumnOffset = ParseMarkerOffset(marker.ChildText(Xdr, "colOff"));
            long previousRowOffset = ParseMarkerOffset(marker.ChildText(Xdr, "rowOff"));
            long targetColumnOffset = offsetX.ToEmus();
            long targetRowOffset = offsetY.ToEmus();

            MoveTwoCellEndMarkerIfNeeded(anchor,
                column - 1 - previousColumn,
                row - 1 - previousRow,
                (decimal)targetColumnOffset - previousColumnOffset,
                (decimal)targetRowOffset - previousRowOffset);

            SetMarkerText(marker, "col", (column - 1).ToString(CultureInfo.InvariantCulture));
            SetMarkerText(marker, "colOff", targetColumnOffset.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(marker, "row", (row - 1).ToString(CultureInfo.InvariantCulture));
            SetMarkerText(marker, "rowOff", targetRowOffset.ToString(CultureInfo.InvariantCulture));
            // Columns and rows differ in size, so the end marker is placed from the drawing's size at the new origin.
            if (anchor.Is(Xdr, "twoCellAnchor") && width > OfficeLength.Zero && height > OfficeLength.Zero) {
                ResizeTwoCellAnchor(anchor, drawingsPart, width, height);
            }
        }

        private static void MoveTwoCellEndMarkerIfNeeded(OfficeXmlNode anchor, int columnDelta, int rowDelta, decimal columnOffsetDelta, decimal rowOffsetDelta) {
            OfficeXmlNode toMarker = anchor.Child(Xdr, "to");
            if (toMarker.IsNone) {
                return;
            }

            int targetColumn = ParseMarkerIndex(toMarker.ChildText(Xdr, "col")) + columnDelta;
            int targetRow = ParseMarkerIndex(toMarker.ChildText(Xdr, "row")) + rowDelta;
            if (targetColumn < 0 || targetColumn >= ExcelA1.MaxColumns) {
                throw new ArgumentOutOfRangeException("column", "Moving this two-cell drawing would place its end marker outside the Excel column limit.");
            }

            if (targetRow < 0 || targetRow >= ExcelA1.MaxRows) {
                throw new ArgumentOutOfRangeException("row", "Moving this two-cell drawing would place its end marker outside the Excel row limit.");
            }

            long targetOffsetX = checked((long)(ParseMarkerOffset(toMarker.ChildText(Xdr, "colOff")) + columnOffsetDelta));
            long targetOffsetY = checked((long)(ParseMarkerOffset(toMarker.ChildText(Xdr, "rowOff")) + rowOffsetDelta));
            SetMarkerText(toMarker, "col", targetColumn.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "colOff", targetOffsetX.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "row", targetRow.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "rowOff", targetOffsetY.ToString(CultureInfo.InvariantCulture));
        }

        private static void ResizeTwoCellAnchor(OfficeXmlNode anchor, ExcelPartRef drawingsPart, OfficeLength width, OfficeLength height) {
            OfficeXmlNode fromMarker = anchor.Child(Xdr, "from");
            OfficeXmlNode toMarker = anchor.Child(Xdr, "to");
            if (fromMarker.IsNone || toMarker.IsNone) {
                return;
            }

            ExcelWorksheetGeometryIndex geometry = drawingsPart.ParentWorksheet.CreateWorksheetGeometry();
            var columnMarker = ResolveEndMarker(
                ParseMarkerIndex(fromMarker.ChildText(Xdr, "col")),
                ParseMarkerOffset(fromMarker.ChildText(Xdr, "colOff")),
                width.ToEmus(),
                ExcelA1.MaxColumns,
                index => geometry.GetColumnLength(index + 1).ToEmus());
            var rowMarker = ResolveEndMarker(
                ParseMarkerIndex(fromMarker.ChildText(Xdr, "row")),
                ParseMarkerOffset(fromMarker.ChildText(Xdr, "rowOff")),
                height.ToEmus(),
                ExcelA1.MaxRows,
                index => geometry.GetRowLength(index + 1).ToEmus());

            SetMarkerText(toMarker, "col", columnMarker.Index.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "colOff", columnMarker.OffsetEmu.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "row", rowMarker.Index.ToString(CultureInfo.InvariantCulture));
            SetMarkerText(toMarker, "rowOff", rowMarker.OffsetEmu.ToString(CultureInfo.InvariantCulture));
        }

        private static (int Index, long OffsetEmu) ResolveEndMarker(
            int startIndex, long startOffsetEmu, long sizeEmu, int limit, Func<int, long> segmentSizeEmu) {
            int index = Math.Max(0, startIndex);
            decimal remaining = (decimal)sizeEmu + startOffsetEmu;
            int maximumIndex = Math.Min(limit - 1, index + ExcelImageExportLimits.MaximumAnchorSpanCells);
            while (index < maximumIndex) {
                long segment = segmentSizeEmu(index);
                if (remaining < segment) break;
                remaining -= segment;
                index++;
            }
            return (index, checked((long)remaining));
        }

        private static bool TryGetTwoCellAnchorSizeEmu(OfficeXmlNode anchor, ExcelPartRef drawingsPart, bool horizontal, out long emu) {
            emu = 0;
            if (!anchor.Is(Xdr, "twoCellAnchor")) {
                return false;
            }
            OfficeXmlNode fromMarker = anchor.Child(Xdr, "from");
            OfficeXmlNode toMarker = anchor.Child(Xdr, "to");
            if (fromMarker.IsNone || toMarker.IsNone) {
                return false;
            }

            string? editAs = anchor.Attribute("editAs");
            if (editAs != null && (editAs == "oneCell" || editAs == "absolute")) {
                return false;
            }

            string indexName = horizontal ? "col" : "row";
            string offsetName = horizontal ? "colOff" : "rowOff";
            int from = ParseMarkerIndex(fromMarker.ChildText(Xdr, indexName));
            int to = ParseMarkerIndex(toMarker.ChildText(Xdr, indexName));
            int maximumMarker = horizontal ? 16384 : 1048576;
            if (!ExcelImageExportLimits.IsValidMarkerSpan(from, to, maximumMarker) || to < from) {
                return false;
            }

            long fromOffset = ParseMarkerOffset(fromMarker.ChildText(Xdr, offsetName));
            long toOffset = ParseMarkerOffset(toMarker.ChildText(Xdr, offsetName));
            ExcelWorksheetGeometryIndex geometry = drawingsPart.ParentWorksheet.CreateWorksheetGeometry();
            decimal sizeEmu = 0M;
            for (int index = from; index < to; index++) {
                sizeEmu += horizontal
                    ? geometry.GetColumnLength(index + 1).ToEmus()
                    : geometry.GetRowLength(index + 1).ToEmus();
            }
            sizeEmu += (decimal)toOffset - fromOffset;
            emu = checked((long)Math.Max(1M, sizeEmu));
            return true;
        }

        // A typed marker property setter: replaces the child, or adds it in schema order.
        private static void SetMarkerText(OfficeXmlNode marker, string localName, string text) =>
            marker.SetOrdered(marker.NewText(Xdr, localName, text), ExcelDrawingXml.MarkerOrder);

        private static int ParseMarkerIndex(string? text)
            => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) && value >= 0 ? value : 0;

        private static long ParseMarkerOffset(string? text)
            => long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : 0L;
    }
}
