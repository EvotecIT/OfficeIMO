using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>The picture a worksheet shows for an embedded object, with the cells it covers.</summary>
    internal sealed class ExcelObjectPreview {
        private readonly ExcelPartRef _image;

        private ExcelObjectPreview(ExcelPartRef image, string name, OfficeImageSourceCrop crop, int[] from, long[] offsets, (long Width, long Height) size) {
            _image = image;
            Name = name;
            Crop = crop;
            (RowIndex, ColumnIndex, ToRowIndex, ToColumnIndex) = (from[0], from[1], from[2], from[3]);
            (OffsetY, OffsetX, ToOffsetY, ToOffsetX) = (OfficeLength.Emus(offsets[0]), OfficeLength.Emus(offsets[1]), OfficeLength.Emus(offsets[2]), OfficeLength.Emus(offsets[3]));
            Width = OfficeLength.Emus(size.Width);
            Height = OfficeLength.Emus(size.Height);
        }

        internal string Name { get; }
        internal OfficeImageSourceCrop Crop { get; }
        internal int RowIndex { get; }
        internal int ColumnIndex { get; }
        internal int ToRowIndex { get; }
        internal int ToColumnIndex { get; }
        internal OfficeLength OffsetX { get; }
        internal OfficeLength OffsetY { get; }
        internal OfficeLength ToOffsetX { get; }
        internal OfficeLength ToOffsetY { get; }
        internal OfficeLength Width { get; }
        internal OfficeLength Height { get; }

        /// <summary>The cells the picture covers. With <paramref name="hiddenCells"/> hidden rows and columns take no space.</summary>
        internal ExcelVisibleDrawingAnchor ReadCellAnchor(ExcelWorksheetGeometryIndex? hiddenCells, bool defaultRowsHidden = false) =>
            ExcelVisibleDrawingAnchor.Resolve((RowIndex, OffsetY.ToEmus(), ToRowIndex, ToOffsetY.ToEmus()), (ColumnIndex, OffsetX.ToEmus(), ToColumnIndex, ToOffsetX.ToEmus()),
                Width, Height, hiddenCells, defaultRowsHidden);

        internal string ContentType => _image.ContentType;

        internal bool TryReadBytes(long remainingBytes, out byte[] bytes) {
            using Stream source = _image.OpenRead();
            return ExcelImageExportLimits.TryReadSourceImageBytes(source, remainingBytes, out bytes);
        }

        /// <summary>Reads the objects Excel shows. Excel 2010 and later write the picture beside the object; older files only have it in the VML drawing.</summary>
        internal static List<ExcelObjectPreview> Read(ExcelSheet sheet, ExcelPartRef worksheet, List<string>? broken = null) {
            var previews = new List<ExcelObjectPreview>();
            Dictionary<string, OfficeVmlPicture>? shapes = null;
            ExcelPartRef vml = default;
            ExcelWorksheetGeometryIndex? geometry = null;
            foreach (OfficeXmlNode element in ExcelSheet.MarkupElements(worksheet.Root, "oleObject")) {
                OfficeXmlNode properties = element.Child(OfficeXmlNamespaces.SpreadsheetML, "objectPr");
                OfficeXmlNode anchor = properties.Child(OfficeXmlNamespaces.SpreadsheetML, "anchor");
                ExcelPartRef image = worksheet.GetPartById(properties.RelationshipAttribute("id"));
                int[] cells;
                long[] offsets;
                OfficeVmlPicture? shape = null;
                if (image.Kind != ExcelPartKind.Image || anchor.IsNone) {
                    if (shapes == null) {
                        vml = worksheet.GetPartById(worksheet.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "legacyDrawing").RelationshipAttribute("id"));
                        shapes = vml.Kind == ExcelPartKind.VmlDrawing ? ReadShapes(vml) : new Dictionary<string, OfficeVmlPicture>();
                    }
                    if (!shapes.TryGetValue("_x0000_s" + element.Attribute("shapeId"), out shape) || shape.CellAnchor is not { } at) continue;
                    image = vml.GetPartById(shape.RelationshipId);
                    cells = new[] { at[2], at[0], at[6], at[4] };
                    offsets = new[] { Pixels(at[3]), Pixels(at[1]), Pixels(at[7]), Pixels(at[5]) };
                } else {
                    OfficeXmlNode from = anchor.Child(OfficeXmlNamespaces.SpreadsheetML, "from"), to = anchor.Child(OfficeXmlNamespaces.SpreadsheetML, "to");
                    cells = new[] { ExcelDrawingAnchorGeometry.ParseMarkerIndex(from.ChildText(Xdr, "row")), ExcelDrawingAnchorGeometry.ParseMarkerIndex(from.ChildText(Xdr, "col")),
                        ExcelDrawingAnchorGeometry.ParseMarkerIndex(to.ChildText(Xdr, "row")), ExcelDrawingAnchorGeometry.ParseMarkerIndex(to.ChildText(Xdr, "col")) };
                    offsets = new[] { ExcelDrawingAnchorGeometry.ParseMarkerOffset(from.ChildText(Xdr, "rowOff")), ExcelDrawingAnchorGeometry.ParseMarkerOffset(from.ChildText(Xdr, "colOff")),
                        ExcelDrawingAnchorGeometry.ParseMarkerOffset(to.ChildText(Xdr, "rowOff")), ExcelDrawingAnchorGeometry.ParseMarkerOffset(to.ChildText(Xdr, "colOff")) };
                }
                if (image.Kind != ExcelPartKind.Image) continue;
                string name = element.Attribute("progId") ?? "Object";
                if (!ExcelImageExportLimits.IsValidMarkerSpan(cells[0], cells[2], ExcelA1.MaxRows)
                    || !ExcelImageExportLimits.IsValidMarkerSpan(cells[1], cells[3], ExcelA1.MaxColumns)
                    || offsets.Any(ExcelImageExportLimits.IsOutOfRange)) {
                    broken?.Add(name);
                    continue;
                }
                geometry ??= worksheet.CreateWorksheetGeometry();
                decimal height = (decimal)offsets[2] - offsets[0], width = (decimal)offsets[3] - offsets[1];
                for (int row = cells[0]; row < cells[2]; row++) height += geometry.GetRowLength(row + 1).ToEmus();
                for (int column = cells[1]; column < cells[3]; column++) width += geometry.GetColumnLength(column + 1).ToEmus();
                // Hidden rows or columns can leave no size; outputs that show them measure the cells themselves.
                if (cells[2] == cells[0] && offsets[2] <= offsets[0] || cells[3] == cells[1] && offsets[3] <= offsets[1]) continue;
                width = Math.Max(0M, width);
                height = Math.Max(0M, height);
                if (width > int.MaxValue || height > int.MaxValue) continue;
                for (int i = 0; i < cells.Length; i++) cells[i]++;
                previews.Add(new ExcelObjectPreview(image, name, shape?.Crop ?? OfficeImageSourceCrop.None,
                    cells, offsets, ((long)width, (long)height)));
            }
            return previews;
        }

        private static long Pixels(int value) => OfficeLength.Pixels(value).ToEmus();

        private static Dictionary<string, OfficeVmlPicture> ReadShapes(ExcelPartRef vml) {
            using Stream source = vml.OpenRead();
            return ExcelImageExportLimits.TryReadSourceImageBytes(source, OfficeVmlPictures.MaximumPartBytes, out byte[] markup)
                ? OfficeVmlPictures.Read(markup) : new Dictionary<string, OfficeVmlPicture>();
        }
    }
}
