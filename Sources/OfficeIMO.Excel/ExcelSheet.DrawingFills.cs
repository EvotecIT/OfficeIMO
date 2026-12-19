using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal OfficeTheme DrawingTheme => _excelDocument.EffectiveCreationTheme;

        /// <summary>
        /// Replaces the fill of shape or group properties. A picture fill stores its image in the drawing part, sharing
        /// identical media; an image the previous fill used is released when nothing else in the drawing shows it.
        /// The caller holds the write lock and saves the drawing part.
        /// </summary>
        internal void SetDrawingFill(OfficeXmlNode properties, ExcelPartRef drawingPart, OfficeShapeFill? fill) {
            var previous = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode blipFill in properties.Children(A, "blipFill")) {
                ExcelDrawingXml.CollectRelationshipAttributeValues(blipFill, previous);
            }
            ExcelDrawingShapeWriter.SetFill(properties, fill, DrawingTheme, (blipFill, bytes, contentType) => {
                (byte[] data, string type) = PrepareReplacementImage(bytes, contentType, null, nameof(fill));
                return CreatePictureBlip(drawingPart, blipFill, data, type, deduplicate: true);
            });
            RemoveUnreferencedDrawingRelationships(drawingPart, previous);
        }

        /// <summary>A two-cell anchor over absolute worksheet bounds in EMUs.</summary>
        private static DrawingAnchorSpec AnchorOverBounds(ExcelWorksheetGeometryIndex geometry, long x, long y, long width, long height,
            ExcelDrawingPlacement placement) {
            (int fromColumn, long fromColumnOffset) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, x, horizontal: true);
            (int fromRow, long fromRowOffset) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, y, horizontal: false);
            (int toColumn, long toColumnOffset) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, x + width, horizontal: true);
            (int toRow, long toRowOffset) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, y + height, horizontal: false);
            return DrawingAnchorSpec.Range(fromRow + 1, fromColumn + 1, toRow, toColumn, fromColumnOffset, fromRowOffset,
                toColumnOffset, toRowOffset, placement, width, height);
        }
    }
}
