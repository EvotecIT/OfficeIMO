using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Writes worksheet pictures as BIFF8 picture objects, and reports the drawing content that has no such form.</summary>
    internal static class LegacyXlsPictureWriter {
        // One drawing identifier covers 1024 shapes, and the first is the drawing itself.
        private const int MaximumShapesPerDrawing = 1023;
        private const int LastColumn = 255, LastRow = 65535;

        internal static void ReportSheetBeyondDrawingLimit(ExcelSheet sheet) {
            if (ExcelPartRef.WorksheetForMetadata(sheet).Drawings.Exists) Omit(sheet, "drawings beyond the BIFF8 drawing identifier limit");
        }

        internal static IReadOnlyList<PictureRecordSet> CreatePictureRecordSets(ExcelSheet sheet, LegacyXlsImageStore images, uint shapeIdBase) {
            var records = new List<PictureRecordSet>();
            ExcelPartRef drawings = ExcelPartRef.WorksheetForMetadata(sheet).Drawings;
            if (drawings.IsNone) return records;

            IReadOnlyList<ExcelImage> pictures = sheet.Images;
            if (drawings.Root.Children().ToList().Count(ExcelDrawingAnchorGeometry.IsAnchor) != pictures.Count) {
                Omit(sheet, "drawings, images, or charts other than single pictures");
            }

            int commentCount = LegacyXlsWriter.Omits(sheet, LegacyXlsWritePreflight.Codes.Comment) ? 0 : ExcelPartRef.WorksheetForMetadata(sheet).FirstPartOfKind(ExcelPartKind.WorksheetComments).Root
                .Child(OfficeXmlNamespaces.SpreadsheetML, "commentList").Children(OfficeXmlNamespaces.SpreadsheetML, "comment").Count;
            ExcelWorksheetGeometryIndex? geometry = null;
            foreach (ExcelImage picture in pictures) {
                if (records.Count + commentCount >= MaximumShapesPerDrawing) {
                    Omit(sheet, "more than 1,023 pictures and comments on a worksheet");
                    break;
                }
                geometry ??= ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();
                if (!TryCreateAnchor(picture, geometry, out Anchor anchor, out bool cut)) {
                    Omit(sheet, $"pictures that start beyond row 65,536 or column IV, such as '{picture.Name}'");
                    continue;
                }
                int image = StoreImage(sheet, picture, images);
                if (image == 0) {
                    Omit(sheet, images.IsFull ? $"more than {LegacyXlsImageStore.MaximumImages:N0} different images in a workbook"
                        : $"the image format of the picture '{picture.Name}'");
                    continue;
                }
                ReportLostFormatting(sheet, picture);
                if (cut) Approximate(sheet, "places before the first cell or beyond row 65,536 and column IV, so pictures that reach further end there");
                ushort objectId = checked((ushort)(records.Count + 1));
                records.Add(new PictureRecordSet(BuildShape(picture, anchor, image, shapeIdBase + objectId), BuildObjectPayload(picture, objectId)));
            }
            return records;
        }

        private static void Omit(ExcelSheet sheet, string content) => LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.Drawing, sheet,
            $"Native XLS saving does not yet support {content}. Save as .xlsx or remove this feature before saving as .xls.");

        private static int StoreImage(ExcelSheet sheet, ExcelImage picture, LegacyXlsImageStore images) {
            if (picture.TryGetRasterFallback(out byte[] fallback, out string fallbackType)) {
                int stored = images.Add(fallback, fallbackType);
                if (stored != 0) {
                    Approximate(sheet, "vector pictures (SVG), which are saved as the image shown by programs that can't draw them");
                    return stored;
                }
            }
            byte[] bytes = picture.ToBytes();
            int index = bytes.Length == 0 ? 0 : images.Add(bytes, picture.ContentType);
            if (index != 0 || bytes.Length == 0) return index;
            // PNG keeps every pixel of the raster formats BIFF8 has no type for, such as GIF and WebP.
            if (!OfficeRasterImageDecoder.TryDecodeFrames(bytes, out OfficeRasterFrames? frames) || frames == null || frames.Count == 0) return 0;
            if (frames.Count > 1) Approximate(sheet, "animated pictures, which keep their first frame");
            return images.Add(OfficePngWriter.Encode(frames[0].Image), "image/png");
        }

        private static void ReportLostFormatting(ExcelSheet sheet, ExcelImage picture) {
            OfficeXmlNode element = picture.DrawingHandle.Element, properties = element.Child(Xdr, "spPr");
            OfficeXmlNode line = properties.Child(A, "ln");
            OfficeXmlNode geometry = properties.Child(A, "prstGeom"), fill = element.Child(Xdr, "blipFill");
            bool plain = (line.IsNone || line.Child(A, "noFill").Exists)
                && (geometry.IsNone || geometry.Attribute("prst") == "rect")
                && element.Child(Xdr, "style").IsNone
                && properties.Children().ToList().All(child => child.LocalName is "xfrm" or "prstGeom" or "noFill" or "ln" or "extLst")
                && fill.Child(A, "blip").Children().ToList().All(child => child.LocalName == "extLst")
                && fill.Child(A, "tile").IsNone
                && new[] { "l", "t", "r", "b" }.All(side => (fill.Child(A, "stretch").Child(A, "fillRect").Attribute(side) ?? "0") is "0" or "0%");
            if (picture.AltTextTitle.Length != 0) Approximate(sheet, "titles of pictures, which only stand in for a missing alternative text");
            if (picture.Decorative) Approximate(sheet, "the mark that a picture is decorative");
            if (!string.IsNullOrEmpty(fill.Child(A, "blip").RelationshipAttribute("link"))) Approximate(sheet, "links from a picture to its image file, so the picture keeps the image only");
            OfficeXmlNode locks = element.Child(Xdr, "nvPicPr").Child(Xdr, "cNvPicPr").Child(A, "picLocks");
            if (new[] { "noGrp", "noSelect", "noRot", "noMove", "noResize", "noCrop" }.Any(name => locks.BooleanAttribute(name) == true)) {
                Approximate(sheet, "locks of single pictures other than the one for the aspect ratio");
            }
            if (!plain) Approximate(sheet, "borders, shapes, transparency and other effects of pictures, which are saved as plain pictures");
            if (element.Child(Xdr, "nvPicPr").Child(Xdr, "cNvPr").Children().ToList().Any(child => child.LocalName.StartsWith("hlink", StringComparison.Ordinal))) {
                Omit(sheet, "hyperlinks on pictures");
            }
        }

        private static void Approximate(ExcelSheet sheet, string content) => LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.Picture, sheet,
            $"The .xls format doesn't hold {content}.");

        private static bool TryCreateAnchor(ExcelImage picture, ExcelWorksheetGeometryIndex geometry, out Anchor anchor, out bool cut) {
            anchor = default;
            cut = false;
            int startColumn, startRow, endColumn, endRow;
            long startX, startY, endX, endY;
            ushort flags = picture.Placement switch {
                ExcelDrawingPlacement.MoveAndSize => 0,
                ExcelDrawingPlacement.MoveOnly => 2,
                _ => 3
            };
            // An offset may point outside its cell, and a picture that doesn't resize with its cells keeps its own size when they
            // change. Such pictures get the cells that they really cover.
            bool IsInside(OfficeLength offset, OfficeLength size) => offset.ToEmus() >= 0 && offset.ToEmus() <= size.ToEmus();
            bool hasOwnSize = picture.Placement != ExcelDrawingPlacement.MoveAndSize && picture.Width.ToEmus() > 0 && picture.Height.ToEmus() > 0;
            if (picture.HasTwoCellAnchor && !hasOwnSize && picture.ToRowIndex is int toRow && picture.ToColumnIndex is int toColumn
                && IsInside(picture.OffsetX, geometry.GetColumnLength(picture.ColumnIndex)) && IsInside(picture.OffsetY, geometry.GetRowLength(picture.RowIndex))
                && IsInside(picture.ToOffsetX, geometry.GetColumnLength(toColumn)) && IsInside(picture.ToOffsetY, geometry.GetRowLength(toRow))) {
                (startColumn, startX, startRow, startY) = (picture.ColumnIndex - 1, picture.OffsetX.ToEmus(), picture.RowIndex - 1, picture.OffsetY.ToEmus());
                (endColumn, endX, endRow, endY) = (toColumn - 1, picture.ToOffsetX.ToEmus(), toRow - 1, picture.ToOffsetY.ToEmus());
            } else {
                OfficeXmlNode element = picture.DrawingHandle.Element;
                OfficeXmlNode cellAnchor = ExcelDrawingAnchorGeometry.FindAnchor(element);
                if (!picture.HasAbsoluteAnchor) {
                    if (!picture.HasTwoCellAnchor) flags = 2;
                    if (picture.ColumnIndex > LastColumn + 1 || picture.RowIndex > LastRow + 1) return false;
                }
                (long x, long y, long width, long height) = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(cellAnchor,
                    ExcelDrawingAnchorGeometry.TransformOf(element), picture.DrawingHandle.Part, geometry);
                // A picture can't start before the first cell.
                cut = x < 0 || y < 0;
                (startColumn, startX) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, x, horizontal: true);
                (startRow, startY) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, y, horizontal: false);
                (endColumn, endX) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, x + width, horizontal: true);
                (endRow, endY) = ExcelDrawingAnchorGeometry.MarkerAt(geometry, y + height, horizontal: false);
            }
            if (startColumn is < 0 or > LastColumn || startRow is < 0 or > LastRow) return false;
            // A picture that runs past the grid ends at its last cell.
            cut |= endColumn > LastColumn + 1 || endColumn == LastColumn + 1 && endX > 0 || endRow > LastRow + 1 || endRow == LastRow + 1 && endY > 0;
            if (endColumn > LastColumn) (endColumn, endX) = (LastColumn, long.MaxValue);
            if (endRow > LastRow) (endRow, endY) = (LastRow, long.MaxValue);
            anchor = new Anchor(flags,
                startColumn, Fraction(startX, geometry.GetColumnLength(startColumn + 1), 1024), startRow, Fraction(startY, geometry.GetRowLength(startRow + 1), 256),
                endColumn, Fraction(endX, geometry.GetColumnLength(endColumn + 1), 1024), endRow, Fraction(endY, geometry.GetRowLength(endRow + 1), 256));
            return true;
        }

        // BIFF8 measures into a cell in fractions of its width (1/1024) and height (1/256).
        private static int Fraction(long offset, OfficeLength length, int units) {
            long size = length.ToEmus();
            return size <= 0 || offset <= 0 ? 0 : (int)Math.Min(units - 1, Math.Round((double)offset / size * units));
        }

        private static byte[] BuildShape(ExcelImage picture, Anchor anchor, int image, uint shapeId) {
            uint flags = 0x00000a00U | (picture.HorizontalFlip ? 0x40U : 0U) | (picture.VerticalFlip ? 0x80U : 0U);
            (byte[] properties, ushort propertyCount) = BuildProperties(picture, image);
            return BuildOfficeArtRecord(0xf004, instance: 0, version: 0x0f, Combine(
                BuildOfficeArtRecord(0xf00a, instance: 0x004b, version: 0x02, BuildShapePayload(shapeId, flags)),
                BuildOfficeArtRecord(0xf00b, propertyCount, version: 0x03, properties),
                BuildOfficeArtRecord(0xf010, instance: 0, version: 0x00, anchor.ToBytes()),
                BuildOfficeArtRecord(0xf011, instance: 0, version: 0x00, Array.Empty<byte>())));
        }

        private static (byte[] Payload, ushort Count) BuildProperties(ExcelImage picture, int image) {
            using var table = new MemoryStream();
            using var texts = new MemoryStream();
            ushort count = 0;
            void Add(ushort id, uint value) {
                WriteUInt16(table, id);
                WriteUInt32(table, value);
                count++;
            }
            void AddText(ushort id, string text) {
                if (text.Length == 0) return;
                byte[] bytes = Encoding.Unicode.GetBytes(text + "\0");
                Add((ushort)(id | 0x8000), checked((uint)bytes.Length));
                texts.Write(bytes, 0, bytes.Length);
            }
            void AddFraction(ushort id, double value) {
                if (value != 0d) Add(id, unchecked((uint)(int)Math.Round(value * 65536d)));
            }

            // The table is ordered by property number.
            AddFraction(0x0004, picture.Rotation);
            Add(0x007f, picture.LockAspectRatio ? 0x00800080U : 0x00800000U);
            OfficeImageSourceCrop crop = picture.Crop;
            AddFraction(0x0100, crop.Top);
            AddFraction(0x0101, crop.Bottom);
            AddFraction(0x0102, crop.Left);
            AddFraction(0x0103, crop.Right);
            Add(0x4104, checked((uint)image));
            Add(0x01bf, 0x00100000);
            Add(0x01ff, 0x00080000);
            AddText(0x0380, picture.Name);
            AddText(0x0381, picture.AltText.Length != 0 ? picture.AltText : picture.AltTextTitle);
            if (ExcelWorksheetDrawingObjectResolver.IsHiddenDrawing(picture.DrawingHandle.Element)) Add(0x03bf, 0x00020002);
            return (Combine(table.ToArray(), texts.ToArray()), count);
        }

        private static byte[] BuildObjectPayload(ExcelImage picture, ushort objectId) {
            OfficeXmlNode clientData = ExcelDrawingAnchorGeometry.FindAnchor(picture.DrawingHandle.Element).Child(Xdr, "clientData");
            ushort flags = 0x6000;
            if (clientData.BooleanAttribute("fLocksWithSheet") ?? true) flags |= 0x0001;
            if (clientData.BooleanAttribute("fPrintsWithSheet") ?? true) flags |= 0x0010;
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x0015); // Common object data: a picture.
            WriteUInt16(stream, 0x0012);
            WriteUInt16(stream, 0x0008);
            WriteUInt16(stream, objectId);
            WriteUInt16(stream, flags);
            stream.Write(new byte[12], 0, 12);
            WriteUInt16(stream, 0x0007); // Clipboard format: none in particular.
            WriteUInt16(stream, 0x0002);
            WriteUInt16(stream, 0xffff);
            WriteUInt16(stream, 0x0008); // Picture options: keep the image as it is.
            WriteUInt16(stream, 0x0002);
            WriteUInt16(stream, 0x0001);
            WriteUInt32(stream, 0);
            return stream.ToArray();
        }

        internal readonly struct PictureRecordSet {
            internal PictureRecordSet(byte[] drawingPayload, byte[] objectPayload) {
                DrawingPayload = drawingPayload;
                ObjectPayload = objectPayload;
            }

            internal byte[] DrawingPayload { get; }
            internal byte[] ObjectPayload { get; }
        }

        private readonly struct Anchor {
            private readonly int[] _values;

            internal Anchor(params int[] values) => _values = values;

            internal byte[] ToBytes() {
                using var stream = new MemoryStream();
                foreach (int value in _values) WriteUInt16(stream, checked((ushort)value));
                return stream.ToArray();
            }
        }
    }
}
