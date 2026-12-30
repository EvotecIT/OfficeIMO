using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Writes the pictures, charts and shapes of worksheets as BIFF8 objects, and reports the drawing content that has no such form.</summary>
    internal static class LegacyXlsPictureWriter {
        // One drawing identifier covers 1024 shapes, and the first is the drawing itself.
        private const int MaximumShapesPerDrawing = 1023;

        internal static void ReportSheetBeyondDrawingLimit(ExcelSheet sheet) {
            if (ExcelPartRef.WorksheetForMetadata(sheet).Drawings.Exists) Omit(sheet, "drawings beyond the BIFF8 drawing identifier limit");
        }

        internal static IReadOnlyList<ShapeRecordSet> CreateShapeRecordSets(ExcelSheet sheet, int sheetIndex, LegacyXlsImageStore images,
            LegacyXlsChartWriter.Resources resources, uint shapeIdBase) {
            var records = new List<ShapeRecordSet>();
            ExcelPartRef drawings = ExcelPartRef.WorksheetForMetadata(sheet).Drawings;
            if (drawings.IsNone) return records;

            ExcelChart[] charts = sheet.ClassicCharts.ToArray();
            var shapes = new LegacyXlsShapeWriter(sheet, images, resources.Fonts, shapeIdBase, records, WriteGroupedChart);
            int commentCount = LegacyXlsWriter.Omits(sheet, LegacyXlsWritePreflight.Codes.Comment) ? 0 : ExcelPartRef.WorksheetForMetadata(sheet).FirstPartOfKind(ExcelPartKind.WorksheetComments).Root
                .Child(OfficeXmlNamespaces.SpreadsheetML, "commentList").Children(OfficeXmlNamespaces.SpreadsheetML, "comment").Count;
            ExcelWorksheetGeometryIndex? geometry = null;

            bool WriteGroupedChart(OfficeXmlNode frame, byte[] anchorRecord, double width, double height, OfficeXmlNode clientData) {
                if (Array.Find(charts, item => item.DrawingLocation.Frame == frame) is not { } grouped) return false;
                AddChart(grouped, anchorRecord, isChild: true, width, height, clientData);
                return true;
            }

            bool AddChart(ExcelChart chart, byte[] anchorRecord, bool isChild, double width, double height, OfficeXmlNode clientData) {
                if (WriteChart(sheet, sheetIndex, chart, resources, width, height) is not { Length: > 0 } chartRecords) return false;
                ReportLostObjectDetails(sheet, chart.DrawingLocation.Frame.Child(Xdr, "nvGraphicFramePr").Child(Xdr, "cNvPr"));
                ushort objectId = checked((ushort)(records.Count + 1));
                records.Add(new ShapeRecordSet(BuildChartShape(chart, anchorRecord, isChild, shapeIdBase + objectId), BuildObjectPayload(clientData, objectId, isChart: true), chartRecords));
                return true;
            }

            foreach (OfficeXmlNode element in ExcelDrawingMarkup.Children(drawings.Root).Where(ExcelDrawingAnchorGeometry.IsAnchor)
                         .SelectMany(ExcelDrawingMarkup.Children).Where(static child => child.LocalName is not ("from" or "to" or "pos" or "ext" or "clientData"))) {
                geometry ??= ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();
                if (!LegacyXlsShapeAnchor.TryCreate(element, drawings, geometry, out LegacyXlsShapeAnchor anchor)) {
                    Omit(sheet, $"drawings that start beyond row 65,536 or column IV, such as '{NameOf(element)}'");
                    continue;
                }
                OfficeXmlNode clientData = ExcelDrawingAnchorGeometry.FindAnchor(element).Child(Xdr, "clientData");
                ExcelImage? picture = element.Is(Xdr, "pic") ? new ExcelImage(element, element.Parent, drawings, sheet) : null;
                ExcelChart? chart = element.Is(Xdr, "graphicFrame") ? Array.Find(charts, item => item.DrawingLocation.Frame == element) : null;
                OfficeXmlNode shape = default;
                ExcelPartRef shapePart = drawings;
                (long X, long Y, long Width, long Height) bounds = default;
                if (picture == null && chart == null) {
                    bounds = LegacyXlsShapeAnchor.GetBounds(element, drawings, geometry);
                    if (LegacyXlsShapeWriter.IsShape(element)) {
                        shape = element;
                    } else if (element.Is(Xdr, "graphicFrame")
                        && ExcelSmartArtDiagram.TryReadShapes(element, ExcelPartRef.WorksheetForMetadata(sheet).ParentParts().FirstOrDefault(static parent => parent.Kind == ExcelPartKind.Workbook),
                            drawings, bounds.Width, bounds.Height, out shape, out shapePart)) {
                        LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.Drawing, sheet, "The .xls format doesn't hold SmartArt diagrams, which are saved as groups of shapes.");
                    } else {
                        Omit(sheet, "drawings other than pictures, charts, shapes and SmartArt diagrams with a stored drawing");
                        continue;
                    }
                }
                if (records.Count + commentCount + (shape.Exists ? LegacyXlsShapeWriter.CountObjects(shape) : 1) > MaximumShapesPerDrawing) {
                    Omit(sheet, "more than 1,023 drawings and comments on a worksheet");
                    break;
                }
                if (shape.Exists) {
                    if (anchor.IsCut) ReportCut(sheet);
                    shapes.Write(shape, shapePart, anchor, bounds.Width, bounds.Height, clientData);
                    continue;
                }
                byte[] anchorRecord = BuildOfficeArtRecord(0xf010, instance: 0, version: 0x00, anchor.ToBytes());
                if (picture == null) {
                    (_, _, long width, long height) = LegacyXlsShapeAnchor.GetBounds(element, drawings, geometry);
                    if (AddChart(chart!, anchorRecord, isChild: false, OfficeLength.Emus(width).ToPoints(), OfficeLength.Emus(height).ToPoints(), clientData) && anchor.IsCut) ReportCut(sheet);
                    continue;
                }
                ushort objectId = checked((ushort)(records.Count + 1));
                if (TryBuildPicture(sheet, picture, images, anchorRecord, flags: 0U, shapeIdBase + objectId, out byte[] drawing)) {
                    if (anchor.IsCut) ReportCut(sheet);
                    records.Add(new ShapeRecordSet(drawing, BuildObjectPayload(clientData, objectId, isChart: false)));
                }
            }
            return records;
        }

        private static string NameOf(OfficeXmlNode element) =>
            element.Children().ToList().Select(static child => child.Child(Xdr, "cNvPr")).FirstOrDefault(static names => names.Exists).Attribute("name") ?? string.Empty;

        /// <summary>Builds a picture with the anchor record it is given, or reports that its image can't be stored and returns false.</summary>
        internal static bool TryBuildPicture(ExcelSheet sheet, ExcelImage picture, LegacyXlsImageStore images, byte[] anchorRecord, uint flags, uint shapeId, out byte[] drawing) {
            drawing = Array.Empty<byte>();
            int image = StoreImage(sheet, picture, images);
            if (image == 0) {
                Omit(sheet, images.IsFull ? $"more than {LegacyXlsImageStore.MaximumImages:N0} different images in a workbook"
                    : $"the image format of the picture '{picture.Name}'");
                return false;
            }
            ReportLostFormatting(sheet, picture);
            ReportLostObjectDetails(sheet, picture.DrawingHandle.Element.Child(Xdr, "nvPicPr").Child(Xdr, "cNvPr"));
            drawing = BuildShape(picture, anchorRecord, image, shapeId, flags);
            return true;
        }

        private static byte[]? WriteChart(ExcelSheet sheet, int sheetIndex, ExcelChart chart, LegacyXlsChartWriter.Resources resources, double width, double height) {
            LegacyXlsFontTable.PaletteState palette = resources.Fonts.SavePalette();
            byte[]? records = LegacyXlsChartWriter.TryWrite(chart, sheetIndex, resources, width, height,
                out IReadOnlyList<string> lost, out string? unsupported);
            if (records == null) {
                resources.Fonts.RestorePalette(palette);
                LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.Chart, sheet,
                    $"Native XLS saving does not yet support the chart '{chart.Name}', which has {unsupported}. Save as .xlsx or remove the chart before saving as .xls.");
            } else if (lost.Count != 0) {
                LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.Chart, sheet,
                    $"Native XLS saving writes the chart '{chart.Name}' without: {string.Join("; ", lost)}.");
            }
            return records;
        }

        private static byte[] BuildChartShape(ExcelChart chart, byte[] anchorRecord, bool isChild, uint shapeId) {
            using var table = new MemoryStream();
            using var texts = new MemoryStream();
            ushort count = 0;
            void Add(ushort id, uint value) {
                WriteUInt16(table, id);
                WriteUInt32(table, value);
                count++;
            }
            void AddText(ushort id, string? text) {
                if (string.IsNullOrEmpty(text)) return;
                byte[] bytes = Encoding.Unicode.GetBytes(text + "\0");
                Add((ushort)(id | 0x8000), checked((uint)bytes.Length));
                texts.Write(bytes, 0, bytes.Length);
            }
            // The chart draws itself, so its frame can't be grouped, rotated or typed into, and has no own fill.
            Add(0x007f, 0x01040104);
            Add(0x00bf, 0x00080008);
            Add(0x0181, 0x0800004e);
            Add(0x01bf, 0x00100010);
            AddText(0x0380, chart.Name);
            OfficeXmlNode properties = chart.DrawingLocation.Frame.Child(Xdr, "nvGraphicFramePr").Child(Xdr, "cNvPr");
            AddText(0x0381, properties.Attribute("descr") is { Length: > 0 } text ? text : properties.Attribute("title"));
            Add(0x03bf, ExcelWorksheetDrawingObjectResolver.IsHiddenDrawing(chart.DrawingLocation.Frame) ? 0x00020002U : 0x00020000U);
            return BuildOfficeArtRecord(0xf004, instance: 0, version: 0x0f, Combine(
                BuildOfficeArtRecord(0xf00a, instance: 0x00c9, version: 0x02, BuildShapePayload(shapeId, isChild ? 0x00000a02U : 0x00000a00U)),
                BuildOfficeArtRecord(0xf00b, count, version: 0x03, Combine(table.ToArray(), texts.ToArray())),
                anchorRecord,
                BuildOfficeArtRecord(0xf011, instance: 0, version: 0x00, Array.Empty<byte>())));
        }

        internal static void Omit(ExcelSheet sheet, string content) => LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.Drawing, sheet,
            $"Native XLS saving does not yet support {content}. Save as .xlsx or remove this feature before saving as .xls.");

        private static int StoreImage(ExcelSheet sheet, ExcelImage picture, LegacyXlsImageStore images) {
            if (picture.TryGetRasterFallback(out byte[] fallback, out string fallbackType)) {
                int stored = images.Add(fallback, fallbackType);
                if (stored != 0) {
                    Approximate(sheet, "vector pictures (SVG), which are saved as the image shown by programs that can't draw them");
                    return stored;
                }
            }
            return StoreRasterImage(sheet, picture.ToBytes(), picture.ContentType, images);
        }

        internal static int StoreRasterImage(ExcelSheet sheet, byte[] bytes, string contentType, LegacyXlsImageStore images) {
            int index = bytes.Length == 0 ? 0 : images.Add(bytes, contentType);
            if (index != 0 || bytes.Length == 0) return index;
            // PNG keeps every pixel of the raster formats BIFF8 has no type for, such as GIF and WebP.
            if (!OfficeRasterImageDecoder.TryDecodeFrames(bytes, out OfficeRasterFrames? frames) || frames == null || frames.Count == 0) return 0;
            if (frames.Count > 1) Approximate(sheet, "animated pictures, which keep their first frame");
            int added = images.Add(OfficePngWriter.Encode(frames[0].Image), "image/png");
            // The note of an animation can be about a later frame than the saved one.
            if (added != 0 && frames.DecodeInfo?.ColorNote != null) Approximate(sheet, "the exact colors of pictures that are converted to PNG and have a color profile that cannot be applied or HDR content");
            return added;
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
            if (!string.IsNullOrEmpty(fill.Child(A, "blip").RelationshipAttribute("link"))) Approximate(sheet, "links from a picture to its image file, so the picture keeps the image only");
            OfficeXmlNode locks = element.Child(Xdr, "nvPicPr").Child(Xdr, "cNvPicPr").Child(A, "picLocks");
            if (new[] { "noGrp", "noSelect", "noRot", "noMove", "noResize", "noCrop" }.Any(name => locks.BooleanAttribute(name) == true)) {
                Approximate(sheet, "locks of single pictures other than the one for the aspect ratio");
            }
            if (!plain) Approximate(sheet, "borders, shapes, transparency and other effects of pictures, which are saved as plain pictures");
        }

        // What pictures and charts have in common.
        private static void ReportLostObjectDetails(ExcelSheet sheet, OfficeXmlNode properties) {
            if (!string.IsNullOrEmpty(properties.Attribute("title"))) Approximate(sheet, "titles of pictures and charts, which only stand in for a missing alternative text");
            if (ExcelDrawingAccessibility.IsDecorative(properties)) Approximate(sheet, "the mark that a picture or chart is decorative");
            if (properties.Children().ToList().Any(child => child.LocalName.StartsWith("hlink", StringComparison.Ordinal))) {
                Omit(sheet, "hyperlinks on pictures and charts");
            }
        }

        private static void ReportCut(ExcelSheet sheet) => Approximate(sheet, "places before the first cell or beyond row 65,536 and column IV, so drawings that reach further end there");

        private static void Approximate(ExcelSheet sheet, string content) => LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.Picture, sheet,
            $"The .xls format doesn't hold {content}.");

        private static byte[] BuildShape(ExcelImage picture, byte[] anchorRecord, int image, uint shapeId, uint flags) {
            flags |= 0x00000a00U | (picture.HorizontalFlip ? 0x40U : 0U) | (picture.VerticalFlip ? 0x80U : 0U);
            (byte[] properties, ushort propertyCount) = BuildProperties(picture, image);
            return BuildOfficeArtRecord(0xf004, instance: 0, version: 0x0f, Combine(
                BuildOfficeArtRecord(0xf00a, instance: 0x004b, version: 0x02, BuildShapePayload(shapeId, flags)),
                BuildOfficeArtRecord(0xf00b, propertyCount, version: 0x03, properties),
                anchorRecord,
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
            AddFraction(0x0004, OfficeIMO.Drawing.Binary.OfficeArtShapeTransform.ConvertRotation(picture.Rotation, picture.HorizontalFlip, picture.VerticalFlip));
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

        internal static void WriteCommonObjectData(Stream stream, ushort objectType, ushort objectId, ushort flags, OfficeXmlNode clientData) {
            if (clientData.BooleanAttribute("fLocksWithSheet") ?? true) flags |= 0x0001;
            if (clientData.BooleanAttribute("fPrintsWithSheet") ?? true) flags |= 0x0010;
            WriteUInt16(stream, 0x0015);
            WriteUInt16(stream, 0x0012);
            WriteUInt16(stream, objectType);
            WriteUInt16(stream, objectId);
            WriteUInt16(stream, flags);
            stream.Write(new byte[12], 0, 12);
        }

        internal static byte[] BuildObjectPayload(OfficeXmlNode clientData, ushort objectId, bool isChart) {
            using var stream = new MemoryStream();
            WriteCommonObjectData(stream, (ushort)(isChart ? 5 : 8), objectId, (ushort)(isChart ? 0x4000 : 0x6000), clientData);
            if (isChart) {
                WriteUInt32(stream, 0);
                return stream.ToArray();
            }
            WriteUInt16(stream, 0x0007); // Clipboard format: none in particular.
            WriteUInt16(stream, 0x0002);
            WriteUInt16(stream, 0xffff);
            WriteUInt16(stream, 0x0008); // Picture options: keep the image as it is.
            WriteUInt16(stream, 0x0002);
            WriteUInt16(stream, 0x0001);
            WriteUInt32(stream, 0);
            return stream.ToArray();
        }

        internal readonly struct ShapeRecordSet {
            internal ShapeRecordSet(byte[] drawingPayload, byte[] objectPayload, byte[]? chartRecords = null, LegacyXlsShapeWriter.TextRecords? text = null) {
                DrawingPayload = drawingPayload;
                ObjectPayload = objectPayload;
                ChartRecords = chartRecords ?? Array.Empty<byte>();
                Text = text;
            }

            internal byte[] DrawingPayload { get; }
            internal byte[] ObjectPayload { get; }

            /// <summary>The records of a chart, which follow its object.</summary>
            internal byte[] ChartRecords { get; }

            /// <summary>The text of a shape, which follows its object.</summary>
            internal LegacyXlsShapeWriter.TextRecords? Text { get; }

            /// <summary>What the shape adds to the drawing, with the text box record that follows its object.</summary>
            internal int DrawingLength => DrawingPayload.Length + (Text == null ? 0 : LegacyXlsShapeWriter.TextRecords.TextBoxLength);
        }
    }
}
