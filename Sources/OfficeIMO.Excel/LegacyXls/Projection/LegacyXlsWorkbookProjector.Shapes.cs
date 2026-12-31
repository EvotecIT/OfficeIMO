using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    // Text boxes, shapes, connectors and groups.
    internal static partial class LegacyXlsWorkbookProjector {
        private const double EmusPerPoint = 12700D;
        private const ushort HostControlShapeType = 201;
        private const uint GroupFlag = 0x1U, PatriarchFlag = 0x4U, DeletedFlag = 0x8U, ConnectorFlag = 0x100U;

        /// <summary>A shape of a drawing record: what its container holds, and where the group it opens ends in the drawing.</summary>
        private sealed class ShapeContainer {
            internal LegacyXlsDrawingShape? Shape { get; set; }
            internal LegacyXlsDrawingAnchor? Anchor { get; set; }
            internal LegacyXlsDrawingChildAnchor? ChildAnchor { get; set; }
            internal LegacyXlsDrawingChildAnchor? GroupBounds { get; set; }
            internal List<LegacyXlsDrawingShapeProperty> Properties { get; } = new();
            internal long Start { get; set; }
            internal long GroupEnd { get; set; }
            internal bool IsDeleted => (Shape!.Flags & DeletedFlag) != 0U;
            internal bool IsGroup => GroupBounds != null && (Shape!.Flags & GroupFlag) != 0U;
        }

        private readonly record struct OpenGroup(OfficeXmlNode Node, long End);

        private static void ProjectWorksheetDrawings(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet, CancellationToken cancellationToken) {
            // Shapes inside an embedded chart are placed within the chart.
            LegacyXlsDrawingRecord[] drawings = workbook.DrawingRecords
                .Where(record => string.Equals(record.SheetName, legacySheet.Name, StringComparison.Ordinal)
                    && !legacySheet.EmbeddedCharts.Any(chart => record.RecordOffset > chart.Offset && record.RecordOffset < chart.EndOffset)).ToArray();
            if (drawings.All(static drawing => drawing.Kind != LegacyXlsDrawingRecordKind.Drawing)) return;

            // Header and footer pictures have an image store of their own.
            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore = GetImageStore(workbook, headerFooter: false);
            ExcelWorksheetGeometryIndex? geometryIndex = null;
            ExcelWorksheetGeometryIndex Geometry() => geometryIndex ??= ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();
            var imageBytes = new Dictionary<LegacyXlsDrawingBlipStoreEntry, byte[]>();
            var imageParts = new Dictionary<byte[], ExcelPartRef>();
            var groups = new Stack<OpenGroup>();
            long position = 0L;
            for (int index = 0; index < drawings.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                LegacyXlsDrawingRecord drawing = drawings[index];
                if (drawing.Kind != LegacyXlsDrawingRecordKind.Drawing) continue;
                List<ShapeContainer> containers = ReadShapeContainers(drawing, position);
                position += drawing.PayloadLength;
                for (int place = 0; place < containers.Count; place++) {
                    ShapeContainer source = containers[place];
                    // The object record that follows a shape holds its kind and its lock and print settings, and the text comes after it.
                    LegacyXlsDrawingRecord? item = place == containers.Count - 1 && index + 1 < drawings.Length && drawings[index + 1].Kind == LegacyXlsDrawingRecordKind.Object
                        ? drawings[index + 1] : null;
                    if (source.Anchor != null) groups.Clear();
                    while (groups.Count > 0 && source.Start >= groups.Peek().End) groups.Pop();
                    OfficeXmlNode group = groups.Count == 0 ? default : groups.Peek().Node;
                    // The shapes of a group that was left out go with it.
                    bool isPlaced = !source.IsDeleted && (source.Anchor != null || group.Exists && source.ChildAnchor != null);
                    OfficeXmlNode node = default;
                    if (isPlaced && !source.IsGroup && IsPicture(source)) {
                        if (TryResolveImage(source, imageStore) is not { HasImportableImagePayload: true } image) continue;
                        // Many pictures can show one stored image, which is copied out of the store once.
                        if (!imageBytes.TryGetValue(image, out byte[]? bytes)) imageBytes.Add(image, bytes = image.EmbeddedBlipPayloadBytes);
                        if (group.Exists) {
                            ProjectGroupedImage(workbook, legacySheet, sheet, group, drawing.RecordOffset, source, image, bytes, imageParts);
                        } else if (ProjectWorksheetImage(workbook, legacySheet, sheet, Geometry(), drawing.RecordOffset, source, source.Anchor!, image, bytes, imageParts, item?.ObjectFlags)) {
                            legacySheet.ProjectedDrawings.Add(drawing.RecordOffset);
                        }
                        continue;
                    }

                    // The chart itself follows once every worksheet is there.
                    if (isPlaced && item?.ObjectTypeKind == LegacyXlsDrawingObjectType.Chart) {
                        if (group.IsNone) {
                            legacySheet.ChartProperties[item.RecordOffset] = source.Properties.Select(static property => property.Property).ToArray();
                            continue;
                        }
                        legacySheet.GroupedCharts[item.RecordOffset] = AddChartFrame(workbook, legacySheet, drawing.RecordOffset, sheet.GetImportedDrawingPart(), source, group);
                        continue;
                    }

                    if (isPlaced && item?.FormControl != null && source.Shape!.ShapeType == HostControlShapeType) {
                        if (TryProjectFormControl(workbook, legacySheet, drawing, sheet, Geometry, source, item, FindText(drawings, index + 2))) legacySheet.ProjectedDrawings.Add(drawing.RecordOffset);
                        continue;
                    }

                    if (isPlaced && IsShapeObject(item) && source.Shape!.ShapeType != HostControlShapeType) {
                        node = ProjectShape(workbook, legacySheet, drawing.RecordOffset, sheet, Geometry, source, group, item!.ObjectFlags, FindText(drawings, index + 2), imageStore);
                        if (node.IsNone) {
                            workbook.MutableUnsupportedFeatures.Add(new XlsUnsupportedFeature(XlsUnsupportedFeatureKind.DrawingObject, "xls-biff-feature-shape-unprojected",
                                "This shape has a type, outline or place that can't be read and is left out.", legacySheet.Name, drawing.RecordOffset, (ushort)Biff.BiffRecordType.Drawing, "Drawing:Shape"));
                        } else if (group.IsNone) {
                            legacySheet.ProjectedDrawings.Add(drawing.RecordOffset);
                        }
                        if (node.Exists && !source.IsGroup && OfficeArtPresetShapes.LosesAdjustments(source.Shape.ShapeType, source.Properties.Select(static property => property.Property).ToArray())) {
                            workbook.MutableUnsupportedFeatures.Add(new XlsUnsupportedFeature(XlsUnsupportedFeatureKind.DrawingObject, "xls-biff-feature-shape-adjustments",
                                "This shape has changed proportions that can't be converted and gets its usual ones.", legacySheet.Name, drawing.RecordOffset, (ushort)Biff.BiffRecordType.Drawing, "Drawing:Shape"));
                        }
                    }
                    if (source.IsGroup) {
                        groups.Push(new OpenGroup(node, source.GroupEnd));
                        if (node.Exists) legacySheet.ProjectedGroups.Add((node, drawing.RecordOffset));
                    }
                }
            }
            RemoveEmptyGroups(legacySheet);
            if (legacySheet.ProjectedGroups.Count != 0 || legacySheet.ProjectedDrawings.Count != 0) sheet.GetImportedDrawingPart().SaveRoot();
        }

        // A group of form controls or unreadable charts has nothing left to show.
        private static void RemoveEmptyGroups(LegacyXlsWorksheet legacySheet) {
            for (int index = legacySheet.ProjectedGroups.Count - 1; index >= 0; index--) {
                (OfficeXmlNode group, int offset) = legacySheet.ProjectedGroups[index];
                if (group.Children().ToList().Any(static child => child.LocalName is "sp" or "cxnSp" or "grpSp" or "pic" or "graphicFrame")) continue;
                legacySheet.ProjectedGroups.RemoveAt(index);
                if (group.Parent.Is(Xdr, "grpSp")) {
                    group.Remove();
                } else {
                    group.Parent.Remove();
                    legacySheet.ProjectedDrawings.Remove(offset);
                }
            }
        }

        /// <summary>Adds the frame of a chart to a group.</summary>
        private static OfficeXmlNode AddChartFrame(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, int recordOffset, ExcelPartRef part, ShapeContainer source, OfficeXmlNode group) {
            OfficeXmlNode frame = group.AppendNew(Xdr, "graphicFrame").Attr("macro", string.Empty);
            uint id = ExcelSheet.NextImportedDrawingId(part);
            OfficeArtProperty[] properties = source.Properties.Select(static property => property.Property).ToArray();
            OfficeXmlNode names = frame.New(Xdr, "cNvPr").Attr("id", id).Attr("name", "Chart " + id.ToString(System.Globalization.CultureInfo.InvariantCulture));
            ApplyNames(workbook, legacySheet, recordOffset, part, names, properties);
            LegacyXlsDrawingChildAnchor bounds = source.ChildAnchor!;
            OfficeXmlNode transform = frame.New(Xdr, "xfrm");
            transform.With(transform.New(A, "off").Attr("x", Math.Min(bounds.Left, bounds.Right)).Attr("y", Math.Min(bounds.Top, bounds.Bottom)),
                transform.New(A, "ext").Attr("cx", Math.Abs((long)bounds.Right - bounds.Left)).Attr("cy", Math.Abs((long)bounds.Bottom - bounds.Top)));
            OfficeXmlNode nonVisual = frame.New(Xdr, "nvGraphicFramePr");
            return frame.With(nonVisual.With(names, nonVisual.New(Xdr, "cNvGraphicFramePr")), transform);
        }

        /// <summary>Gives a drawing its stored name, alternative text and link, and hides it when it is hidden.</summary>
        private static void ApplyNames(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, int recordOffset, ExcelPartRef part, OfficeXmlNode names, OfficeArtProperty[] properties) {
            if (ReadText(properties, 0x0380) is { Length: > 0 } name) names.SetAttribute("name", name);
            if (ReadText(properties, 0x0381) is { Length: > 0 } description) names.SetAttribute("descr", description);
            if (OfficeArtProperty.GetBoolean(properties, 0x03BF, 0x00020000U, 0x00000002U) == true) names.SetBooleanAttribute("hidden", true);
            ApplyLink(workbook, legacySheet, recordOffset, part, names, properties);
        }

        private static void ApplyLink(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, int recordOffset, ExcelPartRef part, OfficeXmlNode names, OfficeArtProperty[] properties) {
            if (properties.LastOrDefault(static property => property.PropertyId == LegacyXlsDrawingLinks.LinkProperty) is not { IsComplex: true } link) return;
            // The object is the one a cell link holds behind its range of cells.
            var record = new byte[8 + (link.AvailableComplexDataLength ?? 0)];
            link.CopyComplexData()?.CopyTo(record, 8);
            if (!BiffHyperlinkReader.TryRead(record, out LegacyXlsHyperlink? target)) {
                workbook.MutableUnsupportedFeatures.Add(new XlsUnsupportedFeature(XlsUnsupportedFeatureKind.DrawingObject, "xls-biff-feature-drawing-link-unprojected",
                    "This drawing has a link that can't be read and is left out.", legacySheet.Name, recordOffset, (ushort)BiffRecordType.Drawing, "Drawing:Link"));
                return;
            }
            string id = part.AddHyperlink(ExcelPartRef.ToUri(target!.RelationshipTarget), target.IsExternal);
            OfficeXmlNode node = names.AddOrdered(names.New(A, "hlinkClick"), ExcelDrawingXml.NonVisualDrawingPropertiesOrder);
            node.SetAttribute(ExcelChartXml.R, "id", id);
            if (ReadText(properties, LegacyXlsDrawingLinks.TooltipProperty) is { Length: > 0 } tooltip) node.SetAttribute("tooltip", tooltip);
        }

        private static string? ReadText(OfficeArtProperty[] properties, ushort property) =>
            properties.LastOrDefault(item => item.PropertyId == property)?.ComplexText is { } value ? OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(value) : null;

        // The text of a shape follows its object record, after a drawing record that only announces it.
        private static LegacyXlsDrawingTextObject? FindText(LegacyXlsDrawingRecord[] drawings, int index) {
            for (; index < drawings.Length; index++) {
                if (drawings[index].TextObject is { } text) return text;
                if (drawings[index].Kind != LegacyXlsDrawingRecordKind.Drawing || drawings[index].ShapeEntries.Count != 0) return null;
            }
            return null;
        }

        /// <summary>Reads the shapes of a drawing record that starts at a place in the drawing of its worksheet.</summary>
        private static List<ShapeContainer> ReadShapeContainers(LegacyXlsDrawingRecord drawing, long start) {
            var containers = new List<ShapeContainer>();
            int shape = 0, anchor = 0, childAnchor = 0, property = 0;
            long position = start, groupEnd = 0L;
            foreach (LegacyXlsDrawingOfficeArtRecord record in drawing.OfficeArtRecords) {
                long content = position + 8L;
                position = record.IsContainer ? content : content + record.PayloadLength;
                ShapeContainer? current = containers.Count == 0 ? null : containers[containers.Count - 1];
                switch (record.RecordType) {
                    case 0xF003:
                        groupEnd = content + record.PayloadLength;
                        break;
                    case 0xF004:
                        containers.Add(new ShapeContainer { Start = content - 8L, GroupEnd = groupEnd });
                        break;
                    case 0xF009 when current != null:
                        current.GroupBounds = record.GroupBounds;
                        break;
                    case 0xF00A when current != null && record.PayloadLength >= 8U && shape < drawing.ShapeEntries.Count:
                        current.Shape = drawing.ShapeEntries[shape++];
                        break;
                    case 0xF122 when current != null:
                        current.Properties.AddRange(record.MoreProperties);
                        break;
                    case 0xF00B when current != null:
                        for (int count = record.RecordInstance; count > 0 && property < drawing.ShapeProperties.Count; count--) current.Properties.Add(drawing.ShapeProperties[property++]);
                        break;
                    case 0xF00F when current != null && record.PayloadLength >= 16U && childAnchor < drawing.ChildAnchorEntries.Count:
                        current.ChildAnchor = drawing.ChildAnchorEntries[childAnchor++];
                        break;
                    case 0xF010 when current != null && record.PayloadLength >= 18U && anchor < drawing.AnchorEntries.Count:
                        current.Anchor = drawing.AnchorEntries[anchor++];
                        break;
                }
            }
            // A deleted group stays, so that its shapes are left out with it.
            containers.RemoveAll(static container => container.Shape == null || (container.Shape.Flags & PatriarchFlag) != 0U || container.IsDeleted && !container.IsGroup);
            return containers;
        }

        private static ExcelDrawingPlacement ToPlacement(ushort anchorFlags) => (anchorFlags & 0x0003) switch {
            0 => ExcelDrawingPlacement.MoveAndSize,
            2 => ExcelDrawingPlacement.MoveOnly,
            _ => ExcelDrawingPlacement.FreeFloating
        };

        /// <summary>The frame of an anchor before the shape is turned, and the cells it lies between.</summary>
        private static bool TryReadAnchor(ExcelWorksheetGeometryIndex geometry, LegacyXlsDrawingAnchor anchor, OfficeXmlNode transform,
            out (int Column, long ColumnOffset, int Row, long RowOffset) from, out (int Column, long ColumnOffset, int Row, long RowOffset) to,
            out (long X, long Y, long Width, long Height) frame) {
            long Column(int column, ushort offset) => Fraction(geometry.GetColumnLength(column + 1), offset, 1024).ToEmus();
            long Row(int row, ushort offset) => Fraction(geometry.GetRowLength(row + 1), offset, 256).ToEmus();
            int endColumn = Math.Min(Math.Max((int)anchor.StartColumn, anchor.EndColumn), ExcelA1.MaxColumns - 2);
            int endRow = Math.Max((int)anchor.StartRow, anchor.EndRow);
            from = (anchor.StartColumn, 0L, anchor.StartRow, 0L);
            to = default;
            frame = default;
            if (anchor.StartColumn >= ExcelA1.MaxColumns - 1) return false;
            from = (anchor.StartColumn, Column(anchor.StartColumn, anchor.StartDx), anchor.StartRow, Row(anchor.StartRow, anchor.StartDy));
            to = (endColumn, Column(endColumn, anchor.EndDx), endRow, Row(endRow, anchor.EndDy));
            long x = ExcelDrawingAnchorGeometry.ColumnStartEmu(geometry, from.Column) + from.ColumnOffset, y = ExcelDrawingAnchorGeometry.RowStartEmu(geometry, from.Row) + from.RowOffset;
            long right = ExcelDrawingAnchorGeometry.ColumnStartEmu(geometry, to.Column) + to.ColumnOffset, bottom = ExcelDrawingAnchorGeometry.RowStartEmu(geometry, to.Row) + to.RowOffset;
            frame = ExcelDrawingAnchorGeometry.SwapForQuarterTurn((x, y, Math.Max(0L, right - x), Math.Max(0L, bottom - y)), transform);
            return true;
        }

        /// <summary>Whether an object is drawn as a shape; charts and form controls have content of their own, and comments leave no object record here.</summary>
        private static bool IsShapeObject(LegacyXlsDrawingRecord? item) => item?.ObjectTypeKind is LegacyXlsDrawingObjectType.Group or LegacyXlsDrawingObjectType.Line
            or LegacyXlsDrawingObjectType.Rectangle or LegacyXlsDrawingObjectType.Oval or LegacyXlsDrawingObjectType.Arc or LegacyXlsDrawingObjectType.Text
            or LegacyXlsDrawingObjectType.Polygon or LegacyXlsDrawingObjectType.OfficeArtObject;

        /// <summary>Adds a shape or group to the worksheet, or to the group it is in, and returns it, or none when it can't be shown.</summary>
        private static OfficeXmlNode ProjectShape(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, int recordOffset, ExcelSheet sheet, Func<ExcelWorksheetGeometryIndex> geometry, ShapeContainer source, OfficeXmlNode group,
            ushort? objectFlags, LegacyXlsDrawingTextObject? text, IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore) {
            LegacyXlsDrawingShape shape = source.Shape!;
            OfficeArtProperty[] properties = source.Properties.Select(static property => property.Property).ToArray();
            bool isGroup = source.IsGroup, isConnector = !isGroup && (OfficeArtPresetShapes.IsConnector(shape.ShapeType) || (shape.Flags & ConnectorFlag) != 0U);
            if (group.IsNone ? source.Anchor == null : source.ChildAnchor == null) return default;

            ExcelPartRef part = sheet.GetImportedDrawingPart();
            string element = isGroup ? "grpSp" : isConnector ? "cxnSp" : "sp";
            OfficeXmlNode node = (group.Exists ? group : part.Root).New(Xdr, element);
            OfficeXmlNode shapeProperties = node.New(Xdr, isGroup ? "grpSpPr" : "spPr"), transform = shapeProperties.New(A, "xfrm");
            OfficeArtShapeTransform turn = OfficeArtShapeTransform.Decode(shape.Flags, properties, group.Exists);
            if (turn.RotationDegrees is double degrees && ExcelDrawingAnchorGeometry.RotationUnits(OfficeArtShapeTransform.ConvertRotation(degrees, turn.FlipHorizontal, turn.FlipVertical) % 360D) is not 0 and int rotation) transform.SetInt32Attribute("rot", rotation);
            if (turn.FlipHorizontal) transform.SetAttribute("flipH", "1");
            if (turn.FlipVertical) transform.SetAttribute("flipV", "1");

            (int, long, int, long) from = default, to = default;
            (long X, long Y, long Width, long Height) frame;
            if (group.IsNone) {
                if (!TryReadAnchor(geometry(), source.Anchor!, transform, out from, out to, out frame)) return default;
            } else {
                LegacyXlsDrawingChildAnchor bounds = source.ChildAnchor!;
                long left = Math.Min(bounds.Left, bounds.Right), top = Math.Min(bounds.Top, bounds.Bottom);
                frame = ExcelDrawingAnchorGeometry.SwapForQuarterTurn((left, top, Math.Max(bounds.Left, bounds.Right) - left, Math.Max(bounds.Top, bounds.Bottom) - top), transform);
            }
            transform.With(transform.New(A, "off").Attr("x", frame.X).Attr("y", frame.Y), transform.New(A, "ext").Attr("cx", frame.Width).Attr("cy", frame.Height));
            if (isGroup) {
                LegacyXlsDrawingChildAnchor inner = source.GroupBounds!;
                transform.With(transform.New(A, "chOff").Attr("x", inner.Left).Attr("y", inner.Top),
                    transform.New(A, "chExt").Attr("cx", Math.Max(0L, (long)inner.Right - inner.Left)).Attr("cy", Math.Max(0L, (long)inner.Bottom - inner.Top)));
            }
            shapeProperties.With(transform);
            if (!isGroup && !TryAddGeometry(shapeProperties, shape.ShapeType, properties, frame.Width / EmusPerPoint, frame.Height / EmusPerPoint)) return default;

            uint id = ExcelSheet.NextImportedDrawingId(part);
            OfficeXmlNode nonVisual = node.New(Xdr, isGroup ? "nvGrpSpPr" : isConnector ? "nvCxnSpPr" : "nvSpPr"), names = nonVisual.New(Xdr, "cNvPr");
            names.Attr("id", id).Attr("name", (isGroup ? "Group " : isConnector ? "Connector " : shape.ShapeType == OfficeArtPresetShapes.TextBox ? "TextBox " : "Shape ")
                + id.ToString(System.Globalization.CultureInfo.InvariantCulture));
            ApplyNames(workbook, legacySheet, recordOffset, part, names, properties);
            OfficeXmlNode kind = nonVisual.New(Xdr, isGroup ? "cNvGrpSpPr" : isConnector ? "cNvCxnSpPr" : "cNvSpPr");
            if (shape.ShapeType == OfficeArtPresetShapes.TextBox) kind.SetAttribute("txBox", "1");
            if (OfficeArtProperty.GetBoolean(properties, 0x007F, 0x00800000U, 0x00000080U) == true) {
                kind.Append(kind.New(A, isGroup ? "grpSpLocks" : isConnector ? "cxnSpLocks" : "spLocks").Attr("noChangeAspect", "1"));
            }
            nonVisual.With(names, kind);
            if (!isGroup) node.SetAttribute("macro", string.Empty);
            if (!isGroup && !isConnector) node.SetAttribute("textlink", string.Empty);

            node.With(nonVisual, shapeProperties);
            if (!isGroup) {
                OfficeArtShapeStyle style = OfficeArtShapeStyle.Decode(properties);
                bool isLine = isConnector || shape.ShapeType == OfficeArtPresetShapes.Line;
                sheet.SetDrawingFill(shapeProperties, part, isLine ? null : ReadFill(workbook, style, imageStore, out _));
                if (style.FillType == 7U && shapeProperties.Child(A, "gradFill").Child(A, "lin") is { Exists: true } direction) direction.SetAttribute("scaled", "1");
                AddOutline(workbook, shapeProperties, style);
                AddShadow(workbook, shapeProperties, style);
                if (!isConnector && text != null) AddShapeText(workbook, node, properties, text);
            }

            if (group.Exists) return group.Append(node);
            node = sheet.AppendImportedDrawing(part, node, from, to, ToPlacement(source.Anchor!.Flags));
            ApplyObjectFlags(node, objectFlags);
            return node;
        }

        private static void ApplyObjectFlags(OfficeXmlNode drawing, ushort? objectFlags) {
            if (objectFlags is not ushort flags) return;
            OfficeXmlNode clientData = ExcelDrawingAnchorGeometry.FindAnchor(drawing).Child(Xdr, "clientData");
            if ((flags & 0x0001) == 0) clientData.SetBooleanAttribute("fLocksWithSheet", false);
            if ((flags & 0x0010) == 0) clientData.SetBooleanAttribute("fPrintsWithSheet", false);
        }

        private static bool TryAddGeometry(OfficeXmlNode shapeProperties, ushort shapeType, IReadOnlyList<OfficeArtProperty> properties, double width, double height) {
            if (shapeType == OfficeArtPresetShapes.Freeform) {
                // A straight horizontal or vertical path has no extent on one axis.
                if (OfficeArtFreeform.TryRead(properties, Math.Max(1D / EmusPerPoint, width), Math.Max(1D / EmusPerPoint, height)) is not { } freeform) return false;
                OfficeDrawingGeometryWriter.SetCustomGeometry(shapeProperties, freeform.Width, freeform.Height, freeform.Paths, freeform.TextArea);
                return true;
            }
            IReadOnlyList<int?> values = OfficeArtShapeGeometry.Decode(properties).AdjustmentValues;
            if (OfficeArtPresetShapes.IsDrawnDifferently(shapeType)) {
                (width, height) = (Math.Max(1D / EmusPerPoint, width), Math.Max(1D / EmusPerPoint, height));
                OfficeDrawingGeometryWriter.SetCustomGeometry(shapeProperties, width, height, OfficeArtPresetShapes.GetOutline(shapeType, values[0], width, height));
                return true;
            }
            OfficePresetShapeType preset = OfficePresetShapeType.Rectangle;
            if (shapeType != OfficeArtPresetShapes.TextBox && !OfficeArtPresetShapes.TryGetPreset(shapeType, out preset)) return false;
            OfficeXmlNode geometry = shapeProperties.New(A, "prstGeom").Attr("prst", preset.ToOpenXmlToken()), list = geometry.New(A, "avLst");
            var own = new Dictionary<string, long>();
            foreach (OfficeArtPresetAdjustment adjustment in OfficeArtPresetShapes.GetAdjustments(shapeType)) {
                if (adjustment.ToDrawing(values[adjustment.Slot], width, height) is long value) own[adjustment.Name] = value;
            }
            if (own.Count != 0) {
                foreach (KeyValuePair<string, long> guide in OfficeShapePresets.GetDefaultAdjustments(preset.ToOpenXmlToken())) {
                    long value = own.TryGetValue(guide.Key, out long changed) ? changed : guide.Value;
                    list.With(list.New(A, "gd").Attr("name", guide.Key).Attr("fmla", "val " + value.ToString(System.Globalization.CultureInfo.InvariantCulture)));
                }
            }
            shapeProperties.With(geometry.With(list));
            return true;
        }

        private static OfficeColor? ResolveShapeColor(LegacyXlsWorkbook workbook, OfficeArtColorReference? reference, OfficeColor missing, double? opacity) {
            OfficeColor color = missing;
            if (reference is { } value && !value.TryResolve(index => index switch {
                    // The window text and background, and the colors of tooltips.
                    64 or 81 => OfficeColor.Black,
                    65 => OfficeColor.White,
                    80 => OfficeColor.FromRgb(255, 255, 225),
                    _ => workbook.TryResolveColor(index, out string? argb) && OfficeColor.TryParse(argb!.Substring(2), out OfficeColor palette) ? palette : null
                }, out color)) color = missing;
            return OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(Math.Max(0D, Math.Min(1D, opacity ?? 1D)) * 255D));
        }

        private static OfficeShapeFill? ReadFill(LegacyXlsWorkbook workbook, OfficeArtShapeStyle style, IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore, out bool isPicture) {
            isPicture = false;
            if (style.FillEnabled == false) return null;
            OfficeColor front = ResolveShapeColor(workbook, style.FillColor, OfficeColor.White, style.FillOpacity)!.Value;
            OfficeColor back = ResolveShapeColor(workbook, style.FillBackColor, OfficeColor.White, style.FillBackOpacity)!.Value;
            switch (style.FillType.GetValueOrDefault()) {
                case 1U:
                case 2U:
                case 3U:
                    int index = style.FillBlipStoreIndex.GetValueOrDefault();
                    if (index < 1 || index > imageStore.Count || !imageStore[index - 1].HasImportableImagePayload) return OfficeShapeFill.Solid(front);
                    LegacyXlsDrawingBlipStoreEntry image = imageStore[index - 1];
                    if (style.FillType == 1U) return FindPattern(image.EmbeddedBlipPayloadBytes, (front, back)) ?? OfficeShapeFill.Solid(front);
                    if (style.FillType == 2U && style.FillOpacity is null or >= 1D && FindPattern(image.EmbeddedBlipPayloadBytes, null) is { } pattern) return pattern;
                    isPicture = true;
                    return OfficeShapeFill.Picture(image.EmbeddedBlipPayloadBytes, image.EmbeddedBlipContentType, style.FillType == 2U, style.FillOpacity is < 1D and >= 0D and double opacity ? opacity : null);
                case >= 4U and <= 8U:
                    double first = style.FillOpacity ?? 1D, last = style.FillBackOpacity ?? first;
                    List<OfficeGradientStop> stops = style.FillGradientStops.Count >= 2
                        ? style.FillGradientStops.Select(stop => new OfficeGradientStop(Math.Max(0D, Math.Min(1D, stop.Position)),
                            ResolveShapeColor(workbook, stop.Color, OfficeColor.White, first + (last - first) * stop.Position)!.Value)).ToList()
                        : new List<OfficeGradientStop> { new(0D, front), new(1D, back) };
                    int focus = Math.Max(-100, Math.Min(100, style.FillFocusPercent.GetValueOrDefault()));
                    // The focus adds end stops and repeats the colors on its other side.
                    int limit = focus == 0 ? ExcelDrawingFillXml.MaximumGradientStops : ExcelDrawingFillXml.MaximumGradientStops / 2 - 2;
                    if (stops.Count > limit) stops = Enumerable.Range(0, limit).Select(index => stops[index * (stops.Count - 1) / (limit - 1)]).ToList();
                    stops = OfficeArtLinearGradientProjector.ApplyFocus(stops, focus);
                    bool rotates = style.FillRotatesWithShape == true;
                    return style.FillType is 4U or 7U
                        ? OfficeShapeFill.LinearGradient(OfficeArtPaintWriter.ToDrawingAngle(style.FillAngleDegrees.GetValueOrDefault()), stops, rotates)
                        : OfficeShapeFill.PathGradient(style.FillType == 5U ? OfficeGradientPathShape.Circle : OfficeGradientPathShape.Shape, stops, rotates);
                case 9U:
                    return null;
                default:
                    return OfficeShapeFill.Solid(front);
            }
        }

        // The preset pattern a picture tile of eight by eight dots shows. A black and white tile takes the colors of the shape, white for the
        // first one, and Excel smooths diagonals with gray; a tile that has its own two colors is a pattern as well.
        private static OfficeShapeFill? FindPattern(byte[] bytes, (OfficeColor Front, OfficeColor Back)? colors) {
            // A metafile is decoded in another size than the one it states.
            if (OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo size) && size.Format is not (OfficeImageFormat.Emf or OfficeImageFormat.Wmf)
                && (size.Width != 8 || size.Height != 8)) return null;
            if (!OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? tile) || tile!.Width != 8 || tile.Height != 8) return null;
            OfficeColor[] own = Enumerable.Range(0, 64).Select(place => tile.GetPixel(place & 7, place >> 3)).Distinct().Take(3).ToArray();
            if (colors == null && own.Length != 2) return null;
            foreach (OfficePresetPatternType pattern in global::OfficeIMO.Internal.EnumCompat.GetValues<OfficePresetPatternType>()) {
                if (colors is { } named) {
                    if (Shows(pattern, static color => color.R > 128)) return OfficeShapeFill.Patterned(pattern, named.Front, named.Back);
                } else if (Shows(pattern, color => color == own[0])) {
                    return OfficeShapeFill.Patterned(pattern, own[0], own[1]);
                } else if (Shows(pattern, color => color == own[1])) {
                    return OfficeShapeFill.Patterned(pattern, own[1], own[0]);
                }
            }
            return null;

            bool Shows(OfficePresetPatternType pattern, Func<OfficeColor, bool> isFront) => Enumerable.Range(0, 64)
                .All(place => OfficePresetPatterns.IsForeground(pattern, place & 7, place >> 3) == isFront(tile.GetPixel(place & 7, place >> 3)));
        }

        private static void AddOutline(LegacyXlsWorkbook workbook, OfficeXmlNode shapeProperties, OfficeArtShapeStyle style) {
            OfficeXmlNode line = shapeProperties.New(A, "ln");
            if (style.LineEnabled == false) {
                shapeProperties.With(line.With(line.New(A, "noFill")));
                return;
            }
            line.SetInt64Attribute("w", Math.Max(0, Math.Min(20116800, style.LineWidthEmus ?? 9525)));
            if (style.LineEndCapStyle is 0U or 1U) line.SetAttribute("cap", style.LineEndCapStyle == 0U ? "rnd" : "sq");
            if (style.LineStyle > 0U && OfficeArtPaintWriter.CompoundName(style.LineStyle) is { } compound) line.SetAttribute("cmpd", compound);
            line.With(ExcelDrawingShapeWriter.NewSolidFill(line, ResolveShapeColor(workbook, style.LineColor, OfficeColor.Black, style.LineOpacity)!.Value, OfficeTheme.Default));
            if (style.LineDashing > 0U && OfficeArtPaintWriter.DashName(style.LineDashing) is { } dash) line.With(line.NewVal(A, "prstDash", dash));
            if (style.LineJoinStyle switch { 0U => "bevel", 1U => "miter", 2U => "round", _ => null } is { } join) {
                OfficeXmlNode corner = line.New(A, join);
                if (join == "miter") corner.SetAttribute("lim", "800000");
                line.With(corner);
            }
            AddLineEnd("headEnd", style.LineStartArrowhead, style.LineStartArrowWidth, style.LineStartArrowLength);
            AddLineEnd("tailEnd", style.LineEndArrowhead, style.LineEndArrowWidth, style.LineEndArrowLength);
            shapeProperties.With(line);

            void AddLineEnd(string name, uint? type, uint? width, uint? length) {
                if (type is null or 0U || OfficeArtPaintWriter.LineEndName(type) is not { } head) return;
                OfficeXmlNode end = line.New(A, name).Attr("type", head);
                if (OfficeArtPaintWriter.LineEndSizeName(width) is { } wide) end.SetAttribute("w", wide);
                if (OfficeArtPaintWriter.LineEndSizeName(length) is { } deep) end.SetAttribute("len", deep);
                line.With(end);
            }
        }

        private static void AddShadow(LegacyXlsWorkbook workbook, OfficeXmlNode shapeProperties, OfficeArtShapeStyle style) {
            if (!style.HasProjectableShadow) return;
            double x = style.ShadowOffsetXEmus ?? 25400, y = style.ShadowOffsetYEmus ?? 25400, angle = Math.Atan2(y, x) * 180D / Math.PI;
            OfficeXmlNode effects = shapeProperties.New(A, "effectLst"), shadow = effects.New(A, "outerShdw");
            shadow.Attr("blurRad", (long)Math.Max(0, style.ShadowSoftnessEmus ?? 0)).Attr("dist", (long)Math.Round(Math.Sqrt(x * x + y * y)))
                .Attr("dir", (long)Math.Round((angle < 0D ? angle + 360D : angle) * 60000D)).Attr("algn", "ctr").Attr("rotWithShape", "0");
            OfficeColor color = ResolveShapeColor(workbook, style.ShadowColor, OfficeColor.FromRgb(128, 128, 128), style.ShadowOpacity)!.Value;
            shapeProperties.With(effects.With(shadow.With(ExcelDrawingFillXml.NewColor(shadow, color, OfficeTheme.Default))));
        }

        private static IReadOnlyList<ExcelRichTextRun> CreateShapeRuns(LegacyXlsWorkbook workbook, LegacyXlsDrawingTextObject source) {
            string original = source.Text ?? string.Empty, text = OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(original.Replace("\r\n", "\n").Replace('\r', '\n'));
            // Two characters that end a line become one, which moves the formatting after them.
            int[] joined = Enumerable.Range(0, Math.Max(0, original.Length - 1)).Where(index => original[index] == '\r' && original[index + 1] == '\n').ToArray();
            List<LegacyXlsTextFormattingRun> formatting = source.FormattingRuns
                .Select(run => new LegacyXlsTextFormattingRun((ushort)(run.StartCharacter - CountBefore(run.StartCharacter)), run.FontIndex)).ToList();
            int CountBefore(int character) => Array.BinarySearch(joined, character) is var place && place < 0 ? ~place : place;
            if (formatting.All(static run => run.StartCharacter != 0)) formatting.Insert(0, new LegacyXlsTextFormattingRun(0, 0));
            if (!TryCreateRichTextRuns(workbook, text, formatting, out IReadOnlyList<ExcelRichTextRun> runs)) runs = new[] { new ExcelRichTextRun(text) };
            return runs;
        }

        private static void AddShapeText(LegacyXlsWorkbook workbook, OfficeXmlNode shape, IReadOnlyList<OfficeArtProperty> properties, LegacyXlsDrawingTextObject source) {
            // The format aligns turned text by the sides of the shape, and DrawingML along its lines, where 1 is the start and 3 the end.
            static int Reverse(int side) => side is 1 or 3 ? 4 - side : side;
            (int alignment, int anchor) = source.Rotation switch {
                2 => (Reverse(source.VerticalAlignment), source.HorizontalAlignment),
                3 => (source.VerticalAlignment, Reverse(source.HorizontalAlignment)),
                _ => ((int)source.HorizontalAlignment, (int)source.VerticalAlignment)
            };
            ExcelDrawingShapeWriter.SetText(shape, CreateShapeRuns(workbook, source), alignment switch {
                2 => OfficeAlignment.Center,
                3 => OfficeAlignment.Right,
                4 => OfficeAlignment.Justify,
                7 => OfficeAlignment.Distribute,
                _ => OfficeAlignment.Left
            }, OfficeTheme.Default);

            OfficeXmlNode body = shape.Child(Xdr, "txBody").Child(A, "bodyPr");
            uint? Value(ushort property) => OfficeArtProperty.GetScalarProperty(properties, property)?.Value;
            if (Value(0x0085) == 2U) body.SetAttribute("wrap", "none");
            // Automatic margins are narrower than the margins of a shape without any.
            bool isAutomatic = OfficeArtProperty.GetBoolean(properties, 0x00BF, 0x00080000U, 0x00000008U) == true;
            foreach ((ushort property, string name, uint automatic) in new[] { ((ushort)0x0081, "lIns", 27432U), ((ushort)0x0082, "tIns", 22860U), ((ushort)0x0083, "rIns", 27432U), ((ushort)0x0084, "bIns", 22860U) }) {
                if ((isAutomatic ? automatic : Value(property)) is <= int.MaxValue and uint inset) body.SetInt64Attribute(name, inset);
            }
            // The format doesn't turn text with its shape, unless Excel keeps the shape as DrawingML beside its records.
            OfficeXmlNode transform = shape.Child(Xdr, "spPr").Child(A, "xfrm");
            long turn = ((transform.Int64Attribute("rot") ?? 0L) + (transform.BooleanAttribute("flipV") == true ? 10800000L : 0L)) % 21600000L;
            if (turn < 0L) turn += 21600000L;
            bool isUpright = turn != 0L && properties.All(static property => property.PropertyId != 0x03A9);
            // A quarter turn of the text that is the same as the one of the shape is text that turns with it.
            bool turnsAlong = isUpright && ((source.Rotation == 3 && turn == 5400000L) || (source.Rotation == 2 && turn == 16200000L));
            if (isUpright && !turnsAlong) body.SetAttribute("upright", "1");
            if (!turnsAlong && source.Rotation is >= 1 and <= 3) body.SetAttribute("vert", source.Rotation == 1 ? "wordArtVert" : source.Rotation == 2 ? "vert270" : "vert");
            body.SetAttribute("anchor", anchor switch { 2 => "ctr", 3 => "b", 4 => "just", 7 => "dist", _ => "t" });
            if (OfficeArtProperty.GetBoolean(properties, 0x00BF, 0x00020000U, 0x00000002U) == true) body.Append(body.New(A, "spAutoFit"));
        }
    }
}
