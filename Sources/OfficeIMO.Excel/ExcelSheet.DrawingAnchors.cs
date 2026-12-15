using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private enum DrawingAnchorKind { OneCell, TwoCell, Absolute }

        /// <summary>
        /// Where a new picture or shape goes: a one-cell anchor (start marker and extent), a two-cell anchor (start and
        /// end markers) or an absolute anchor (position and extent). Marker indexes are zero-based, as stored.
        /// </summary>
        private readonly struct DrawingAnchorSpec {
            private DrawingAnchorSpec(DrawingAnchorKind kind, long fromColumn, long fromColumnOffset, long fromRow, long fromRowOffset,
                long toColumn, long toColumnOffset, long toRow, long toRowOffset, ExcelDrawingPlacement placement, long widthEmu, long heightEmu) {
                Kind = kind;
                FromColumn = fromColumn;
                FromColumnOffset = fromColumnOffset;
                FromRow = fromRow;
                FromRowOffset = fromRowOffset;
                ToColumn = toColumn;
                ToColumnOffset = toColumnOffset;
                ToRow = toRow;
                ToRowOffset = toRowOffset;
                Placement = placement;
                WidthEmu = widthEmu;
                HeightEmu = heightEmu;
            }

            internal DrawingAnchorKind Kind { get; }
            internal long FromColumn { get; }
            internal long FromColumnOffset { get; }
            internal long FromRow { get; }
            internal long FromRowOffset { get; }
            internal long ToColumn { get; }
            internal long ToColumnOffset { get; }
            internal long ToRow { get; }
            internal long ToRowOffset { get; }
            internal ExcelDrawingPlacement Placement { get; }
            internal long WidthEmu { get; }
            internal long HeightEmu { get; }

            /// <summary>A one-cell anchor at a one-based cell.</summary>
            internal static DrawingAnchorSpec OneCell(int row, int column, long offsetX, long offsetY, long widthEmu, long heightEmu)
                => new(DrawingAnchorKind.OneCell, column - 1, offsetX, row - 1, offsetY, 0, 0, 0, 0, ExcelDrawingPlacement.MoveOnly, widthEmu, heightEmu);

            /// <summary>A two-cell anchor over a one-based cell range; the end marker is the boundary after the last cell.</summary>
            internal static DrawingAnchorSpec Range(int startRow, int startColumn, int endRow, int endColumn, long offsetX, long offsetY,
                long endOffsetX, long endOffsetY, ExcelDrawingPlacement placement, long widthEmu, long heightEmu)
                => new(DrawingAnchorKind.TwoCell, startColumn - 1, offsetX, startRow - 1, offsetY, endColumn, endOffsetX, endRow, endOffsetY,
                    placement, widthEmu, heightEmu);

            /// <summary>An absolute anchor at a position on the worksheet.</summary>
            internal static DrawingAnchorSpec Absolute(long x, long y, long widthEmu, long heightEmu)
                => new(DrawingAnchorKind.Absolute, x, 0, y, 0, 0, 0, 0, 0, ExcelDrawingPlacement.FreeFloating, widthEmu, heightEmu);
        }

        /// <summary>
        /// Anchors detached drawing content (made in the drawing part's tree) on the worksheet drawing, last or before
        /// another anchor, saves the part and returns the content as it is now held under its anchor.
        /// </summary>
        private OfficeXmlNode AppendAnchoredDrawing(ExcelPartRef drawingPart, in DrawingAnchorSpec spec, OfficeXmlNode content,
            OfficeXmlNode insertBefore = default) {
            OfficeXmlNode worksheetDrawing = drawingPart.Root;
            OfficeXmlNode anchor;
            switch (spec.Kind) {
                case DrawingAnchorKind.TwoCell:
                    anchor = worksheetDrawing.New(Xdr, "twoCellAnchor");
                    anchor.SetAttribute("editAs", ToEditAsValue(spec.Placement));
                    anchor.With(
                        NewMarker(anchor, "from", spec.FromColumn, spec.FromColumnOffset, spec.FromRow, spec.FromRowOffset),
                        NewMarker(anchor, "to", spec.ToColumn, spec.ToColumnOffset, spec.ToRow, spec.ToRowOffset),
                        content,
                        anchor.New(Xdr, "clientData"));
                    break;
                case DrawingAnchorKind.Absolute:
                    anchor = worksheetDrawing.New(Xdr, "absoluteAnchor");
                    anchor.With(
                        anchor.New(Xdr, "pos").Attr("x", spec.FromColumn).Attr("y", spec.FromRow),
                        anchor.New(Xdr, "ext").Attr("cx", spec.WidthEmu).Attr("cy", spec.HeightEmu),
                        content,
                        anchor.New(Xdr, "clientData"));
                    break;
                default:
                    anchor = worksheetDrawing.New(Xdr, "oneCellAnchor");
                    anchor.With(
                        NewMarker(anchor, "from", spec.FromColumn, spec.FromColumnOffset, spec.FromRow, spec.FromRowOffset),
                        anchor.New(Xdr, "ext").Attr("cx", spec.WidthEmu).Attr("cy", spec.HeightEmu),
                        content,
                        anchor.New(Xdr, "clientData"));
                    break;
            }

            anchor = insertBefore.IsNone ? worksheetDrawing.Append(anchor) : worksheetDrawing.InsertBefore(anchor, insertBefore);
            drawingPart.SaveRoot();
            ExcelPartRef.SaveWorksheetElement(this);
            _excelDocument.MarkPackageDirty();
            return anchor.Child(content.NamespaceId, content.LocalName);
        }
    }
}
