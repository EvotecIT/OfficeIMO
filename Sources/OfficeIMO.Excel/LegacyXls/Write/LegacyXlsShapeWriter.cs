using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;
using ShapeRecordSet = OfficeIMO.Excel.LegacyXls.Write.LegacyXlsPictureWriter.ShapeRecordSet;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Writes text boxes, shapes, connectors, groups and SmartArt diagrams of a worksheet as BIFF8 drawing objects.</summary>
    internal sealed partial class LegacyXlsShapeWriter {
        private const ushort GroupObject = 0x0000, RectangleObject = 0x0002, OvalObject = 0x0003, TextObject = 0x0006, OfficeArtObject = 0x001e;
        private const uint HasAnchor = 0x200U, HasShapeType = 0x800U, IsConnector = 0x100U, IsChild = 0x2U, IsGroup = 0x1U;
        private const double EmusPerPoint = 12700D;
        private const uint FillTurnsWithShape = 0x00200020U;
        private const int PatternPixels = 8, LongestPaintedSide = 1024;

        private readonly ExcelSheet _sheet;
        private readonly ExcelPartRef _workbookPart;
        private readonly LegacyXlsImageStore _images;
        private readonly LegacyXlsFontTable _fonts;
        private readonly uint _shapeIdBase;
        private readonly List<ShapeRecordSet> _records;
        private readonly ChartFrameWriter _writeChart;

        /// <summary>Writes the chart of a frame inside a group, or returns false for a frame without one.</summary>
        internal delegate bool ChartFrameWriter(OfficeXmlNode frame, byte[] anchorRecord, double width, double height, OfficeXmlNode clientData);

        internal LegacyXlsShapeWriter(ExcelSheet sheet, LegacyXlsImageStore images, LegacyXlsFontTable fonts, uint shapeIdBase, List<ShapeRecordSet> records, ChartFrameWriter writeChart) {
            _sheet = sheet;
            _workbookPart = ExcelPartRef.WorksheetForMetadata(sheet).ParentParts().FirstOrDefault(static parent => parent.Kind == ExcelPartKind.Workbook);
            _images = images;
            _fonts = fonts;
            _shapeIdBase = shapeIdBase;
            _records = records;
            _writeChart = writeChart;
        }

        internal static bool IsShape(OfficeXmlNode element) => element.Is(Xdr, "sp") || element.Is(Xdr, "cxnSp") || element.Is(Xdr, "grpSp");

        /// <summary>How many BIFF8 objects a drawing takes: one for itself, and for a group one more for each drawing in it.</summary>
        internal static int CountObjects(OfficeXmlNode element) => element.Is(Xdr, "grpSp") ? 1 + GroupMembers(element).Sum(CountObjects) : 1;

        /// <summary>Writes a shape, connector or group that is anchored to the worksheet.</summary>
        /// <param name="element">The drawing.</param>
        /// <param name="part">The part that holds the images the drawing uses.</param>
        /// <param name="anchor">The cells the drawing covers.</param>
        /// <param name="width">Width of the anchor in EMUs.</param>
        /// <param name="height">Height of the anchor in EMUs.</param>
        /// <param name="clientData">The lock and print settings of the anchor.</param>
        internal void Write(OfficeXmlNode element, ExcelPartRef part, LegacyXlsShapeAnchor anchor, long width, long height, OfficeXmlNode clientData) {
            // The anchor of a quarter-turned drawing surrounds the turned outline.
            if (ExcelDrawingAnchorGeometry.IsQuarterTurned(ExcelDrawingAnchorGeometry.TransformOf(element))) (width, height) = (height, width);
            Write(element, part, new Placement(BuildOfficeArtRecord(0xf010, instance: 0, version: 0x00, anchor.ToBytes()), IsChild: false, width, height, 1D, 1D, clientData));
        }

        private void Write(OfficeXmlNode element, ExcelPartRef part, Placement placement) {
            if (element.Is(Xdr, "grpSp")) WriteGroup(element, part, placement);
            else if (element.Is(Xdr, "pic")) WritePicture(element, part, placement);
            else if (IsShape(element)) WriteShape(element, part, placement);
            else if (!element.Is(Xdr, "graphicFrame") || !_writeChart(element, placement.Record, placement.Width * placement.ScaleX / EmusPerPoint, placement.Height * placement.ScaleY / EmusPerPoint, placement.ClientData))
                LegacyXlsPictureWriter.Omit(_sheet, "SmartArt diagrams, newer charts and other graphic frames inside groups");
        }

        private static IEnumerable<OfficeXmlNode> GroupMembers(OfficeXmlNode group) => ExcelDrawingMarkup.Children(group)
            .Where(static child => child.NamespaceId == Xdr && child.LocalName is "sp" or "cxnSp" or "pic" or "grpSp" or "graphicFrame" or "contentPart");

        private void WriteGroup(OfficeXmlNode group, ExcelPartRef part, Placement placement) {
            OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(group), offset = transform.Child(A, "chOff"), extents = transform.Child(A, "chExt");
            long left = offset.Int64Attribute("x") ?? 0L, top = offset.Int64Attribute("y") ?? 0L;
            long width = extents.Int64Attribute("cx") ?? 0L, height = extents.Int64Attribute("cy") ?? 0L;
            // Without a size of their own the drawings are measured in the size of the group.
            if (width <= 0L) width = Math.Max(1L, placement.Width);
            if (height <= 0L) height = Math.Max(1L, placement.Height);
            // Coordinates have 32 bits. Those of a group far down a worksheet start at the group instead, in larger units if it is that large.
            double right = (double)left + width, bottom = (double)top + height, unit = 1D;
            long originX = 0L, originY = 0L;
            if (Math.Min(left, top) < int.MinValue || Math.Max(right, bottom) > int.MaxValue) (originX, originY, unit) = (left, top, Math.Max(1D, Math.Max(width, height) / 1E9D));
            byte[] Rectangle(long x, long y, long cx, long cy) =>
                BuildRectangle((long)Math.Round(((double)x - originX) / unit), (long)Math.Round(((double)y - originY) / unit), Extent(cx), Extent(cy));
            // A side stays longer than nothing in the larger units.
            long Extent(long length) => length <= 0L ? length : Math.Max(1L, (long)Math.Round(length / unit));

            int index = _records.Count;
            ushort objectId = NextObjectId();
            _records.Add(default);
            foreach (OfficeXmlNode child in GroupMembers(group)) {
                OfficeXmlNode childTransform = child.Is(Xdr, "graphicFrame") ? child.Child(Xdr, "xfrm") : ExcelDrawingAnchorGeometry.TransformOf(child);
                OfficeXmlNode childOffset = childTransform.Child(A, "off"), childExtents = childTransform.Child(A, "ext");
                var frame = (X: childOffset.Int64Attribute("x") ?? 0L, Y: childOffset.Int64Attribute("y") ?? 0L,
                    Width: Math.Max(0L, childExtents.Int64Attribute("cx") ?? 0L), Height: Math.Max(0L, childExtents.Int64Attribute("cy") ?? 0L));
                var outline = ExcelDrawingAnchorGeometry.SwapForQuarterTurn(frame, childTransform);
                Write(child, part, new Placement(BuildOfficeArtRecord(0xf00f, instance: 0, version: 0x00, Rectangle(outline.X, outline.Y, outline.Width, outline.Height)),
                    IsChild: true, frame.Width, frame.Height, placement.ScaleX * placement.Width / width, placement.ScaleY * placement.Height / height, placement.ClientData));
            }
            if (_records.Count == index + 1) {
                // Nothing in it could be written.
                _records.RemoveAt(index);
                return;
            }

            OfficeXmlNode names = group.Child(Xdr, "nvGrpSpPr").Child(Xdr, "cNvPr");
            ReportLostDetails(names);
            OfficeXmlNode properties = group.Child(Xdr, "grpSpPr");
            if (HasContent(properties.Child(A, "effectLst")) || HasContent(properties.Child(A, "effectDag")) || HasContent(properties.Child(A, "scene3d"))) Approximate("shadows and other effects of groups");
            var table = new OfficeArtPropertyTableWriter();
            AddRotation(table, transform);
            AddLocks(table, group.Child(Xdr, "nvGrpSpPr").Child(Xdr, "cNvGrpSpPr").Child(A, "grpSpLocks"));
            AddNames(table, names);
            byte[] own = BuildContainer(placement, shapeType: 0, HasAnchor | IsGroup | Flips(transform), objectId, table, hasText: false,
                BuildOfficeArtRecord(0xf009, instance: 0, version: 0x01, Rectangle(left, top, width, height)));
            // The group's container also counts its drawings, which follow in records of their own.
            int length = checked(own.Length + _records.Skip(index + 1).Sum(static record => record.DrawingLength));
            _records[index] = new ShapeRecordSet(Combine(BuildOfficeArtHeader(0xf003, instance: 0, version: 0x0f, length), own), BuildObject(GroupObject, objectId, placement.ClientData));
        }

        private void WritePicture(OfficeXmlNode element, ExcelPartRef part, Placement placement) {
            var picture = new ExcelImage(element, ExcelDrawingAnchorGeometry.FindAnchor(element), part, _sheet);
            ushort objectId = NextObjectId();
            if (LegacyXlsPictureWriter.TryBuildPicture(_sheet, picture, _images, placement.Record, placement.IsChild ? IsChild : 0U, _shapeIdBase + objectId, out byte[] drawing)) {
                _records.Add(new ShapeRecordSet(drawing, LegacyXlsPictureWriter.BuildObjectPayload(placement.ClientData, objectId, isChart: false)));
            }
        }

        private void WriteShape(OfficeXmlNode element, ExcelPartRef part, Placement placement) {
            bool isConnector = element.Is(Xdr, "cxnSp");
            OfficeXmlNode nonVisual = element.Child(Xdr, isConnector ? "nvCxnSpPr" : "nvSpPr"), names = nonVisual.Child(Xdr, "cNvPr"), properties = element.Child(Xdr, "spPr");
            if (names.Child(A, "extLst").Children(A, "ext").ToList().Any(static extension => extension.FirstChild.LocalName == "compatExt")) {
                LegacyXlsPictureWriter.Omit(_sheet, "form controls");
                return;
            }
            OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(element);
            OfficeXmlNode body = element.Child(Xdr, "txBody");
            var table = new OfficeArtPropertyTableWriter();
            bool isTextBox = nonVisual.Child(Xdr, "cNvSpPr").BooleanAttribute("txBox") == true;
            TextRecords? text = isConnector ? null : CreateText(element, body, isTextBox);
            if (!TryAddGeometry(table, properties, isConnector, placement, text != null, out ushort shapeType)) {
                LegacyXlsPictureWriter.Omit(_sheet, $"the outline of the shape '{names.Attribute("name")}'");
                return;
            }
            if (isTextBox && shapeType == 1) shapeType = OfficeArtPresetShapes.TextBox;

            ReportLostDetails(names);
            ReportLostShapeDetails(element, nonVisual, isConnector);
            AddRotation(table, transform);
            AddLocks(table, isConnector ? nonVisual.Child(Xdr, "cNvCxnSpPr").Child(A, "cxnSpLocks") : nonVisual.Child(Xdr, "cNvSpPr").Child(A, "spLocks"));
            AddFill(table, properties, part, isConnector, placement);
            AddLine(table, properties);
            AddEffects(table, element, properties, transform);
            if (text != null) AddTextFrame(table, body.Child(A, "bodyPr"), body);
            AddNames(table, names);

            ushort objectId = NextObjectId();
            if (text != null) table.Add(0x0080, _shapeIdBase + objectId);
            ushort objectType = shapeType switch {
                1 => RectangleObject,
                3 => OvalObject,
                OfficeArtPresetShapes.TextBox => TextObject,
                _ => OfficeArtObject
            };
            uint flags = HasAnchor | HasShapeType | Flips(transform) | (isConnector ? IsConnector : 0U);
            _records.Add(new ShapeRecordSet(BuildContainer(placement, shapeType, flags, objectId, table, text != null), BuildObject(objectType, objectId, placement.ClientData), text: text));
        }

        private ushort NextObjectId() => checked((ushort)(_records.Count + 1));

        /// <summary>
        /// Adds the outline. A preset with adjustments that the format measures differently, one it doesn't have, and a custom outline
        /// become a freeform.
        /// </summary>
        private bool TryAddGeometry(OfficeArtPropertyTableWriter table, OfficeXmlNode properties, bool isConnector, Placement placement, bool hasText, out ushort shapeType) {
            OfficeXmlNode preset = properties.Child(A, "prstGeom");
            shapeType = 0;
            OfficePresetShapeType type = default;
            bool isAdjusted = false, isKnown = properties.Child(A, "custGeom").IsNone
                && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(preset.Attribute("prst") ?? "rect", out type)
                && OfficeArtPresetShapes.TryGetShapeType(type, out shapeType)
                && (isConnector || !OfficeArtPresetShapes.IsConnector(shapeType));
            if (isKnown) {
                IReadOnlyDictionary<string, long> adjustments = OfficeDrawingGeometryReader.ReadAdjustmentValues(preset.Child(A, "avLst"));
                IReadOnlyDictionary<string, long> defaults = OfficeShapePresets.GetDefaultAdjustments(type.ToOpenXmlToken());
                string[] changed = adjustments.Where(pair => !defaults.TryGetValue(pair.Key, out long value) || value != pair.Value).Select(static pair => pair.Key).ToArray();
                isAdjusted = changed.Length != 0;
                IReadOnlyList<OfficeArtPresetAdjustment> known = OfficeArtPresetShapes.GetAdjustments(shapeType);
                if (!OfficeArtPresetShapes.IsDrawnDifferently(shapeType) && changed.All(name => known.Any(item => IsNamed(item, name)))) {
                    foreach (OfficeArtPresetAdjustment item in known.OrderBy(static item => item.Slot)) {
                        long? own = adjustments.Where(pair => IsNamed(item, pair.Key)).Select(static pair => (long?)pair.Value).FirstOrDefault();
                        // The defaults of the two formats differ, so a shape without adjustments can need one here.
                        if (item.FromDrawing(own, placement.Width, placement.Height) is int value) table.Add((ushort)(0x0147 + item.Slot), unchecked((uint)value));
                    }
                    return true;
                }
            }

            double width = placement.Width / EmusPerPoint, height = placement.Height / EmusPerPoint;
            if (ExcelSmartArtDiagram.CreateGeometry(properties, width, height, unitsPerPoint: 1D) is { } geometry
                && OfficeArtPathWriter.TryAdd(table, geometry, width, height, hasText)) {
                shapeType = OfficeArtPresetShapes.Freeform;
                if (preset.Exists) Approximate("the adjustments and names of some preset shapes, which are saved as freeform shapes with the same outline");
                if (geometry.Parts.Any(static part => part.Fill is not (OfficePresetPartFill.Normal or OfficePresetPartFill.None))) Approximate("lighter and darker parts of preset shapes, which get the fill of the shape");
                return true;
            }
            if (isAdjusted) Approximate("the adjustments of some preset shapes");
            return isKnown;
        }

        // The first adjustment is called adj or adj1.
        private static bool IsNamed(OfficeArtPresetAdjustment adjustment, string name) => adjustment.Name == name || adjustment.Name is "adj" or "adj1" && name is "adj" or "adj1";

        private static uint Flips(OfficeXmlNode transform) =>
            (transform.BooleanAttribute("flipH") == true ? 0x40U : 0U) | (transform.BooleanAttribute("flipV") == true ? 0x80U : 0U);

        private static void AddRotation(OfficeArtPropertyTableWriter table, OfficeXmlNode transform) {
            if (transform.Int64Attribute("rot") is long rotation && rotation % 21600000L != 0L) table.AddFixedPoint(0x0004,
                OfficeArtShapeTransform.ConvertRotation(rotation % 21600000L / 60000D, transform.BooleanAttribute("flipH") == true, transform.BooleanAttribute("flipV") == true));
        }

        private void AddLocks(OfficeArtPropertyTableWriter table, OfficeXmlNode locks) {
            if (locks.BooleanAttribute("noChangeAspect") == true) table.Add(0x007f, 0x00800080U);
            if (new[] { "noGrp", "noUngrp", "noSelect", "noRot", "noMove", "noResize", "noEditPoints", "noAdjustHandles", "noChangeArrowheads", "noChangeShapeType", "noTextEdit" }
                    .Any(name => locks.BooleanAttribute(name) == true)) Approximate("locks of single shapes other than the one for the aspect ratio");
        }

        private static void AddNames(OfficeArtPropertyTableWriter table, OfficeXmlNode names) {
            table.AddText(0x0380, names.Attribute("name"));
            table.AddText(0x0381, names.Attribute("descr") is { Length: > 0 } text ? text : names.Attribute("title"));
            table.Add(0x03bf, names.BooleanAttribute("hidden") == true ? 0x00020002U : 0x00020000U);
        }

        private void ReportLostDetails(OfficeXmlNode names) {
            if (!string.IsNullOrEmpty(names.Attribute("title"))) Approximate("titles of shapes, which only stand in for a missing alternative text");
            if (ExcelDrawingAccessibility.IsDecorative(names)) Approximate("the mark that a shape is decorative");
            if (names.Children().ToList().Any(static child => child.LocalName.StartsWith("hlink", StringComparison.Ordinal))) LegacyXlsPictureWriter.Omit(_sheet, "hyperlinks on shapes");
        }

        private void ReportLostShapeDetails(OfficeXmlNode element, OfficeXmlNode nonVisual, bool isConnector) {
            if (!string.IsNullOrEmpty(element.Attribute("macro"))) Approximate("macros that run when a shape is clicked");
            if (!string.IsNullOrEmpty(element.Attribute("textlink"))) Approximate("links from the text of a shape to a cell, so the shape keeps the text it shows now");
            OfficeXmlNode connections = nonVisual.Child(Xdr, "cNvCxnSpPr");
            if (isConnector && (connections.Child(A, "stCxn").Exists || connections.Child(A, "endCxn").Exists)) Approximate("the link between a connector and the shapes it joins, so the connector keeps its place");
        }

        private byte[] BuildContainer(Placement placement, ushort shapeType, uint flags, ushort objectId, OfficeArtPropertyTableWriter table, bool hasText, byte[]? groupRectangle = null) {
            // Excel stores that a fill turns with its shape in a table of its own.
            OfficeArtPropertyTableWriter main = new(), other = new();
            foreach ((ushort id, uint value, byte[]? data) in table.Properties) {
                main.Add(id, id == 0x01bf ? value & ~FillTurnsWithShape : value, data);
                if (id == 0x01bf && (value & FillTurnsWithShape) == FillTurnsWithShape) other.Add(id, FillTurnsWithShape);
            }
            byte[] content = Combine(
                groupRectangle ?? Array.Empty<byte>(),
                BuildOfficeArtRecord(0xf00a, shapeType, version: 0x02, BuildShapePayload(_shapeIdBase + objectId, flags | (placement.IsChild ? IsChild : 0U))),
                BuildOfficeArtRecord(0xf00b, checked((ushort)main.Count), version: 0x03, main.ToPayload()),
                other.Count == 0 ? Array.Empty<byte>() : BuildOfficeArtRecord(0xf122, checked((ushort)other.Count), version: 0x03, other.ToPayload()),
                placement.Record,
                BuildOfficeArtRecord(0xf011, instance: 0, version: 0x00, Array.Empty<byte>()));
            // The container counts the text box record, which follows the object in a record of its own.
            return Combine(BuildOfficeArtHeader(0xf004, instance: 0, version: 0x0f, content.Length + (hasText ? TextRecords.TextBoxLength : 0)), content);
        }

        private static byte[] BuildObject(ushort objectType, ushort objectId, OfficeXmlNode clientData) {
            using var stream = new MemoryStream();
            LegacyXlsPictureWriter.WriteCommonObjectData(stream, objectType, objectId, 0x6000, clientData);
            if (objectType == GroupObject) {
                WriteUInt16(stream, 0x0006); // Marks the object as a group.
                WriteUInt16(stream, 0x0002);
                WriteUInt16(stream, 0x0000);
            }
            WriteUInt32(stream, 0);
            return stream.ToArray();
        }

        private static byte[] BuildRectangle(long left, long top, long width, long height) {
            using var stream = new MemoryStream();
            foreach (long value in new[] { left, top, SafeAdd(left, width), SafeAdd(top, height) }) WriteUInt32(stream, unchecked((uint)(int)Math.Max(int.MinValue, Math.Min(int.MaxValue, value))));
            return stream.ToArray();

            static long SafeAdd(long start, long length) => start > long.MaxValue - length ? long.MaxValue : start + length;
        }

        private static bool HasContent(OfficeXmlNode node) => node.FirstChild.Exists;

        private void Approximate(string content) => LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.Drawing, _sheet, $"The .xls format doesn't hold {content}.");

        /// <summary>Where a drawing goes: its anchor record, its size before it is turned, and how much the groups around it stretch it.</summary>
        private readonly record struct Placement(byte[] Record, bool IsChild, long Width, long Height, double ScaleX, double ScaleY, OfficeXmlNode ClientData);
    }
}
