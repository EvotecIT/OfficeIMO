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

        internal static ExcelDrawingPlacement GetPlacement(OfficeXmlNode anchor) {
            if (!anchor.Is(Xdr, "twoCellAnchor")) return ExcelDrawingPlacement.FreeFloating;
            string? editAs = anchor.Attribute("editAs");
            if (editAs == "oneCell") return ExcelDrawingPlacement.MoveOnly;
            if (editAs == "absolute") return ExcelDrawingPlacement.FreeFloating;
            return ExcelDrawingPlacement.MoveAndSize;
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

        internal static long GetExtentCx(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, ExcelWorksheetGeometryIndex? geometry = null)
            => GetExtent(anchor, transform, drawingsPart, horizontal: true, geometry);

        internal static long GetExtentCy(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, ExcelWorksheetGeometryIndex? geometry = null)
            => GetExtent(anchor, transform, drawingsPart, horizontal: false, geometry);

        private static long GetExtent(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, bool horizontal, ExcelWorksheetGeometryIndex? geometry) {
            if (TryGetTwoCellAnchorSizeEmu(anchor, drawingsPart, horizontal, geometry, out long twoCellEmu)) {
                return twoCellEmu;
            }

            return GetStoredExtent(anchor, transform, horizontal);
        }

        private static long GetStoredExtent(OfficeXmlNode anchor, OfficeXmlNode transform, bool horizontal) {
            string attribute = horizontal ? "cx" : "cy";
            long? anchorExtent = anchor.Child(Xdr, "ext").Int64Attribute(attribute);
            if (anchorExtent.HasValue && anchorExtent.Value > 0) {
                return anchorExtent.Value;
            }

            // The transform holds the drawing's own frame; the anchor extent is its turned outline.
            if (IsQuarterTurned(transform)) attribute = horizontal ? "cy" : "cx";
            long? shapeExtent = transform.Child(A, "ext").Int64Attribute(attribute);
            return shapeExtent.HasValue && shapeExtent.Value > 0 ? shapeExtent.Value : 0L;
        }

        internal const string BrokenAnchorReason = "its anchor lies outside the worksheet";

        /// <summary>
        /// Whether an anchor has no place on a worksheet: it starts after the last row or column, or an offset, position or
        /// size that is used is larger than any drawing can have.
        /// </summary>
        internal static bool IsBroken(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart) {
            static bool StartsAfter(string? text, int limit) =>
                int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) && value >= limit;
            static bool IsFar(OfficeXmlNode node, string first, string second) =>
                ExcelImageExportLimits.IsOutOfRange(node.Attribute(first)) || ExcelImageExportLimits.IsOutOfRange(node.Attribute(second));
            OfficeXmlNode start = anchor.Child(Xdr, "from");
            if (StartsAfter(start.ChildText(Xdr, "row"), ExcelA1.MaxRows) || StartsAfter(start.ChildText(Xdr, "col"), ExcelA1.MaxColumns)
                || !HasReadableOffsets(anchor, "colOff") || !HasReadableOffsets(anchor, "rowOff")
                || IsFar(anchor.Child(Xdr, "pos"), "x", "y") || IsFar(anchor.Child(Xdr, "ext"), "cx", "cy")) return true;
            if (!IsFar(transform.Child(A, "ext"), "cx", "cy")) return false;
            // A drawing that ends in a cell takes its size from the cells instead.
            return IsGrouped(transform)
                || !TryGetTwoCellAnchorSizeEmu(anchor, drawingsPart, true, null, out _) && ExcelImageExportLimits.IsOutOfRange(GetStoredExtent(anchor, transform, true))
                || !TryGetTwoCellAnchorSizeEmu(anchor, drawingsPart, false, null, out _) && ExcelImageExportLimits.IsOutOfRange(GetStoredExtent(anchor, transform, false));
        }

        /// <summary>Whether the offsets of the starting and ending cell are in the range that Office keeps for drawings.</summary>
        internal static bool HasReadableOffsets(OfficeXmlNode anchor, string name) =>
            !ExcelImageExportLimits.IsOutOfRange(anchor.Child(Xdr, "from").ChildText(Xdr, name))
            && !ExcelImageExportLimits.IsOutOfRange(anchor.Child(Xdr, "to").ChildText(Xdr, name));

        /// <summary>
        /// The width and height of the drawing itself, before it is turned. A drawing in a group has its size in its own
        /// transform; the anchor belongs to the outermost group.
        /// </summary>
        internal static (long Width, long Height) GetFrameSizeEmu(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart,
            ExcelWorksheetGeometryIndex? geometry = null) {
            if (IsGrouped(transform)) {
                OfficeXmlNode extents = transform.Child(A, "ext");
                return (extents.Int64Attribute("cx") ?? 0L, extents.Int64Attribute("cy") ?? 0L);
            }
            long width = GetExtentCx(anchor, transform, drawingsPart, geometry);
            long height = GetExtentCy(anchor, transform, drawingsPart, geometry);
            return IsQuarterTurned(transform) ? (height, width) : (width, height);
        }

        // The transform sits in the shape properties of a drawing, or in a graphic frame itself. A drawing that is not in a
        // group can still be wrapped in compatibility markup.
        private static bool IsGrouped(OfficeXmlNode transform) {
            OfficeXmlNode drawing = transform.Parent.Is(Xdr, "graphicFrame") ? transform.Parent : transform.Parent.Parent;
            for (OfficeXmlNode node = drawing.Parent; node.Exists && !IsAnchor(node); node = node.Parent) {
                if (node.Is(Xdr, "grpSp")) return true;
            }
            return false;
        }

        /// <summary>
        /// Turns a drawing and keeps its size. A cell anchor keeps its starting cell; an absolute anchor keeps the
        /// position of the unturned drawing. <paramref name="rotation"/> is in 60,000ths of a degree.
        /// </summary>
        internal static void SetRotation(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, int? rotation) {
            KeepSize(anchor, transform, drawingsPart, IsQuarterTurn(rotation ?? 0, HasOneFlip(transform)), () => transform.SetInt32Attribute("rot", rotation));
        }

        /// <summary>Mirrors a drawing and keeps its size.</summary>
        internal static void SetFlips(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, bool horizontal, bool vertical) {
            KeepSize(anchor, transform, drawingsPart, IsQuarterTurn(transform.Int64Attribute("rot") ?? 0L, horizontal != vertical), () => {
                transform.SetAttribute("flipH", horizontal ? "1" : null);
                transform.SetAttribute("flipV", vertical ? "1" : null);
            });
        }

        private static void KeepSize(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, bool quarterTurned, Action change) {
            if (IsGrouped(transform) || IsQuarterTurned(transform) == quarterTurned) {
                change();
                return;
            }
            (long width, long height) = GetFrameSizeEmu(anchor, transform, drawingsPart);
            (long X, long Y)? position = AbsoluteFramePosition(anchor, transform, drawingsPart);
            change();
            if (width > 0 || height > 0) SetFrameSize(anchor, transform, drawingsPart, width, height, position);
        }

        private static (long X, long Y)? AbsoluteFramePosition(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart) =>
            TryGetAbsoluteBounds(anchor, transform, drawingsPart, out OfficeLength x, out OfficeLength y, out _, out _, allowOneZeroExtent: true)
                ? (x.ToEmus(), y.ToEmus()) : null;

        /// <summary>
        /// Reads an absolute anchor's position and size, before the drawing is turned. Pictures need both extents; a shape
        /// may have one zero extent, as a horizontal or vertical line does, but not both.
        /// </summary>
        internal static bool TryGetAbsoluteBounds(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart,
            out OfficeLength x, out OfficeLength y, out OfficeLength width, out OfficeLength height, bool allowOneZeroExtent = false) {
            x = y = width = height = OfficeLength.Zero;
            if (!anchor.Is(Xdr, "absoluteAnchor")) return false;
            OfficeXmlNode position = anchor.Child(Xdr, "pos");
            OfficeXmlNode extent = anchor.Child(Xdr, "ext");
            x = OfficeLength.Emus(position.Int64Attribute("x") ?? 0L);
            y = OfficeLength.Emus(position.Int64Attribute("y") ?? 0L);
            width = OfficeLength.Emus(extent.Int64Attribute("cx") ?? 0L);
            height = OfficeLength.Emus(extent.Int64Attribute("cy") ?? 0L);
            if (!HasUsableExtent(width, height, allowOneZeroExtent)) {
                width = OfficeLength.Emus(GetExtentCx(anchor, transform, drawingsPart));
                height = OfficeLength.Emus(GetExtentCy(anchor, transform, drawingsPart));
            }
            if (!IsGrouped(transform) && IsQuarterTurned(transform)) {
                var frame = SwapForQuarterTurn((x.ToEmus(), y.ToEmus(), width.ToEmus(), height.ToEmus()), transform);
                x = OfficeLength.Emus(frame.X);
                y = OfficeLength.Emus(frame.Y);
                width = OfficeLength.Emus(frame.Width);
                height = OfficeLength.Emus(frame.Height);
            }
            return HasUsableExtent(width, height, allowOneZeroExtent);
        }

        private static bool HasUsableExtent(OfficeLength width, OfficeLength height, bool allowOneZeroExtent) {
            if (width < OfficeLength.Zero || height < OfficeLength.Zero) return false;
            return allowOneZeroExtent ? width > OfficeLength.Zero || height > OfficeLength.Zero : width > OfficeLength.Zero && height > OfficeLength.Zero;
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

        /// <summary>
        /// Sets the size of a drawing in any anchor kind, measured before the drawing is turned. A two-cell anchor moves
        /// its ending marker to cover the drawing.
        /// </summary>
        internal static void SetSize(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, OfficeLength width, OfficeLength height) =>
            SetFrameSize(anchor, transform, drawingsPart, width.ToEmus(), height.ToEmus(),
                IsQuarterTurned(transform) ? AbsoluteFramePosition(anchor, transform, drawingsPart) : null);

        private static void SetFrameSize(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingsPart, long cx, long cy,
            (long X, long Y)? absolutePosition) {
            (long outlineCx, long outlineCy) = IsQuarterTurned(transform) ? (cy, cx) : (cx, cy);
            OfficeXmlNode extent = anchor.Child(Xdr, "ext");
            if (extent.Exists) {
                extent.SetInt64Attribute("cx", outlineCx);
                extent.SetInt64Attribute("cy", outlineCy);
            } else if (anchor.Is(Xdr, "twoCellAnchor")) {
                ResizeTwoCellAnchor(anchor, drawingsPart, OfficeLength.Emus(outlineCx), OfficeLength.Emus(outlineCy));
            }
            if (absolutePosition is { } frame) {
                var outline = OutlineOf((frame.X, frame.Y, cx, cy), IsQuarterTurned(transform));
                OfficeXmlNode position = anchor.Child(Xdr, "pos");
                position.SetInt64Attribute("x", outline.X);
                position.SetInt64Attribute("y", outline.Y);
            }

            OfficeXmlNode transformExtents = transform.Child(A, "ext");
            if (transformExtents.Exists) {
                transformExtents.SetInt64Attribute("cx", cx);
                transformExtents.SetInt64Attribute("cy", cy);
            }
        }

        internal static (int Row, int Column) ParseTargetCell(string cell) {
            ArgumentNullException.ThrowIfNull(cell);
            (int row, int column) = ExcelA1.ParseCellRef(cell);
            if (row == 0) throw new ArgumentException($"'{cell}' is not a cell reference such as G2.", nameof(cell));
            return (row, column);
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
            int startIndex, long startOffsetEmu, long sizeEmu, int limit, Func<int, long> segmentSizeEmu,
            int maximumSpan = ExcelImageExportLimits.MaximumAnchorSpanCells) {
            int index = Math.Max(0, startIndex);
            decimal remaining = (decimal)sizeEmu + startOffsetEmu;
            int maximumIndex = Math.Min(limit - 1, index + maximumSpan);
            while (index < maximumIndex) {
                long segment = segmentSizeEmu(index);
                if (remaining < segment) break;
                remaining -= segment;
                index++;
            }
            return (index, checked((long)remaining));
        }

        private static bool TryGetTwoCellAnchorSizeEmu(OfficeXmlNode anchor, ExcelPartRef drawingsPart, bool horizontal, ExcelWorksheetGeometryIndex? geometry, out long emu) {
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
            if (!ExcelImageExportLimits.IsValidMarkerSpan(from, to, maximumMarker) || to < from || !HasReadableOffsets(anchor, offsetName)) {
                return false;
            }

            long fromOffset = ParseMarkerOffset(fromMarker.ChildText(Xdr, offsetName));
            long toOffset = ParseMarkerOffset(toMarker.ChildText(Xdr, offsetName));
            geometry ??= drawingsPart.ParentWorksheet.CreateWorksheetGeometry();
            decimal sizeEmu = 0M;
            for (int index = from; index < to; index++) {
                sizeEmu += horizontal
                    ? geometry.GetColumnLength(index + 1).ToEmus()
                    : geometry.GetRowLength(index + 1).ToEmus();
            }
            sizeEmu += (decimal)toOffset - fromOffset;
            emu = (long)Math.Max(1M, sizeEmu);
            return true;
        }

        /// <summary>
        /// The drawing's position and size in EMUs from the worksheet's top-left corner: an absolute anchor's position,
        /// or a cell marker measured across the columns and rows before it.
        /// </summary>
        internal static (long X, long Y, long Width, long Height) GetAbsoluteBoundsEmu(OfficeXmlNode anchor, OfficeXmlNode transform,
            ExcelPartRef drawingsPart, ExcelWorksheetGeometryIndex geometry) {
            long width = GetExtentCx(anchor, transform, drawingsPart, geometry);
            long height = GetExtentCy(anchor, transform, drawingsPart, geometry);
            if (anchor.Is(Xdr, "absoluteAnchor")) {
                OfficeXmlNode position = anchor.Child(Xdr, "pos");
                return (position.Int64Attribute("x") ?? 0L, position.Int64Attribute("y") ?? 0L, width, height);
            }
            long x = ColumnStartEmu(geometry, FromColumn(anchor)) + FromColumnOffset(anchor);
            long y = RowStartEmu(geometry, FromRow(anchor)) + FromRowOffset(anchor);
            return (x, y, width, height);
        }

        /// <summary>The <c>a:xfrm</c> of a shape, connector, picture or group.</summary>
        internal static OfficeXmlNode TransformOf(OfficeXmlNode element) =>
            element.Child(Xdr, element.Is(Xdr, "grpSp") ? "grpSpPr" : "spPr").Child(A, "xfrm");

        /// <summary>
        /// Converts between a drawing's anchor box and its transform frame. Office stores a drawing turned by about a
        /// quarter turn with its anchor around the turned outline, so its frame swaps width and height around the same
        /// center; the conversion is its own inverse.
        /// </summary>
        internal static (long X, long Y, long Width, long Height) SwapForQuarterTurn((long X, long Y, long Width, long Height) box, OfficeXmlNode transform) {
            if (!IsQuarterTurned(transform)) return box;
            long centerX = box.X + box.Width / 2, centerY = box.Y + box.Height / 2;
            return (centerX - box.Height / 2, centerY - box.Width / 2, box.Height, box.Width);
        }

        /// <summary>Whether Office anchors the drawing around its turned outline rather than its own frame.</summary>
        internal static bool IsQuarterTurned(OfficeXmlNode transform) => IsQuarterTurn(transform.Int64Attribute("rot") ?? 0L, HasOneFlip(transform));

        private static bool HasOneFlip(OfficeXmlNode transform) => (transform.BooleanAttribute("flipH") == true) != (transform.BooleanAttribute("flipV") == true);

        /// <summary>
        /// Whether a rotation in 60,000ths of a degree turns a drawing by about a quarter turn. Excel measures the rotation of a drawing
        /// with one flip the other way round, which matters at exactly 45, 135, 225 and 315 degrees.
        /// </summary>
        internal static bool IsQuarterTurn(long rotation, bool hasOneFlip = false) {
            rotation %= 21600000L;
            if (hasOneFlip) rotation = -rotation;
            if (rotation < 0) rotation += 21600000L;
            return (rotation >= 2700000L && rotation < 8100000L) || (rotation >= 13500000L && rotation < 18900000L);
        }

        /// <summary>Converts degrees to the 60,000ths of a degree a transform stores.</summary>
        internal static int RotationUnits(double degrees) => (int)Math.Round(degrees * 60000.0);

        /// <summary>
        /// The anchor box of a drawing whose own frame is <paramref name="frame"/>. A frame inside the worksheet gets an
        /// anchor inside it too, because Excel has no place for one that starts left of or above the first cell.
        /// </summary>
        internal static (long X, long Y, long Width, long Height) OutlineOf((long X, long Y, long Width, long Height) frame, bool quarterTurned) {
            if (!quarterTurned) return frame;
            long x = frame.X + frame.Width / 2 - frame.Height / 2, y = frame.Y + frame.Height / 2 - frame.Width / 2;
            return (frame.X >= 0 ? Math.Max(0L, x) : x, frame.Y >= 0 ? Math.Max(0L, y) : y, frame.Height, frame.Width);
        }

        /// <summary>Sets the offset and extents of a transform, creating them when they are missing.</summary>
        internal static void SetFrame(OfficeXmlNode transform, long x, long y, long width, long height) {
            OfficeXmlNode offset = transform.Child(A, "off");
            if (offset.IsNone) offset = transform.InsertBefore(transform.CreateElement(A, "off"), transform.FirstChild);
            offset.SetInt64Attribute("x", x);
            offset.SetInt64Attribute("y", y);
            OfficeXmlNode extents = transform.Child(A, "ext");
            if (extents.IsNone) extents = offset.InsertAfterSelf(transform.CreateElement(A, "ext"));
            extents.SetInt64Attribute("cx", width);
            extents.SetInt64Attribute("cy", height);
        }

        /// <summary>The distance from the worksheet's left edge to a zero-based column.</summary>
        internal static long ColumnStartEmu(ExcelWorksheetGeometryIndex geometry, int column) {
            long emu = 0;
            int last = Math.Min(column, ExcelA1.MaxColumns);
            for (int index = 0; index < last; index++) emu += geometry.GetColumnLength(index + 1).ToEmus();
            return emu;
        }

        /// <summary>The distance from the worksheet's top edge to a zero-based row.</summary>
        internal static long RowStartEmu(ExcelWorksheetGeometryIndex geometry, int row) {
            long emu = 0;
            int last = Math.Min(row, ExcelA1.MaxRows);
            for (int index = 0; index < last; index++) emu += geometry.GetRowLength(index + 1).ToEmus();
            return emu;
        }

        /// <summary>The zero-based column or row and the offset into it at a distance from the worksheet's edge.</summary>
        internal static (int Index, long OffsetEmu) MarkerAt(ExcelWorksheetGeometryIndex geometry, long distanceEmu, bool horizontal) =>
            geometry.MarkerAt(Math.Max(0L, distanceEmu), horizontal);

        // A typed marker property setter: replaces the child, or adds it in schema order.
        private static void SetMarkerText(OfficeXmlNode marker, string localName, string text) =>
            marker.SetOrdered(marker.NewText(Xdr, localName, text), ExcelDrawingXml.MarkerOrder);

        internal static int ParseMarkerIndex(string? text)
            => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) && value is >= 0 and < int.MaxValue ? value : 0;

        internal static long ParseMarkerOffset(string? text)
            => long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : 0L;
    }
}
