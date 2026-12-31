using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>The worksheet's drawing part, for an importer that builds its drawings itself.</summary>
        // Each part added to the worksheet makes it read its relationships again, so the drawing is looked up only once while a file is loaded.
        private ExcelPartRef _importedDrawingPart;

        internal ExcelPartRef GetImportedDrawingPart() => _importedDrawingPart.Exists ? _importedDrawingPart : _importedDrawingPart = GetOrCreateDrawingsPart();

        internal static uint NextImportedDrawingId(ExcelPartRef drawingPart) => NextDrawingId(drawingPart);

        /// <summary>Anchors a drawing made in the drawing part's tree between two cells, given by zero-based places and offsets in EMUs.</summary>
        internal OfficeXmlNode AppendImportedDrawing(ExcelPartRef drawingPart, OfficeXmlNode content, (int Column, long ColumnOffset, int Row, long RowOffset) from,
            (int Column, long ColumnOffset, int Row, long RowOffset) to, ExcelDrawingPlacement placement) =>
            AppendAnchoredDrawing(drawingPart, DrawingAnchorSpec.Range(from.Row + 1, from.Column + 1, to.Row, to.Column, from.ColumnOffset, from.RowOffset,
                to.ColumnOffset, to.RowOffset, placement, 0L, 0L), content);

        /// <summary>Adds a picture to an imported group and returns it.</summary>
        internal ExcelImage AppendImportedPicture(ExcelPartRef drawingPart, OfficeXmlNode group, byte[] bytes, string contentType, string name, string? altText,
            bool lockAspectRatio, long width, long height, double rotation, Dictionary<byte[], ExcelPartRef> storedParts) {
            OfficeXmlNode picture = group.New(Xdr, "pic"), fill = picture.New(Xdr, "blipFill");
            OfficeXmlNode blip = CreatePictureBlip(drawingPart, fill, bytes, contentType, deduplicate: false, storedParts);
            picture = group.Append(FillPicture(picture, fill, NextDrawingId(drawingPart), name, blip, altText, null, lockAspectRatio, width, height, rotation));
            return new ExcelImage(picture, ExcelDrawingAnchorGeometry.FindAnchor(group), drawingPart, this);
        }

        /// <summary>Moves the drawing that was added last behind the ones after a place, and counts only anchored drawings.</summary>
        internal void MoveLastDrawing(int index) {
            ExcelPartRef drawingPart = GetOrCreateDrawingsPart();
            List<OfficeXmlNode> anchors = drawingPart.Root.Children().ToList()
                .Where(static child => ExcelDrawingAnchorGeometry.IsAnchor(child) || child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")).ToList();
            if (index >= anchors.Count - 1) return;
            OfficeXmlNode moved = anchors[anchors.Count - 1];
            moved.Remove();
            drawingPart.Root.InsertBefore(moved, anchors[index]);
            drawingPart.SaveRoot();
        }
    }
}
