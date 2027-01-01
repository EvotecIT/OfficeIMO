using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal static class ExcelWorksheetDrawingObjectResolver {
        private const double EmusPerPixel = 9525D;
        private const long DefaultLeftRightTextInsetEmu = 91440L;
        private const long DefaultTopBottomTextInsetEmu = 45720L;
        private const int A = OfficeXmlNamespaces.DrawingML;
        private const int Xdr = OfficeXmlNamespaces.SpreadsheetDrawing;

        /// <summary>Lists the shapes, connectors, grouped drawings and unsupported frames of a sheet in drawing order.</summary>
        /// <param name="sheet">The worksheet.</param>
        /// <param name="leavesOutHidden">Whether the output leaves out hidden rows and columns.</param>
        /// <param name="drawsSmartArt">Whether SmartArt with a current stored drawing is listed as a drawable diagram.</param>
        /// <param name="image">The image the drawings are for, which measures cells with its own fonts and default sizes.</param>
        /// <param name="automaticRowHeight">The heights that the output gives rows without a stored height, as <see cref="ExcelWorksheetGeometryIndex.AutomaticRowHeight"/>.</param>
        /// <param name="drawsCharts">Whether the caller draws the charts of the sheet, which replaces the boxes that stand for newer ones.</param>
        internal static IReadOnlyList<ExcelWorksheetDrawingObjectInfo> FindDrawingObjects(ExcelSheet sheet, bool leavesOutHidden = false, bool drawsSmartArt = false,
            ExcelImageExportOptions? image = null, Func<int, double>? automaticRowHeight = null, bool drawsCharts = true) {
            ArgumentNullException.ThrowIfNull(sheet);
            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(sheet);

            ExcelPartRef drawingPart = worksheetPart.FirstPartOfKind(ExcelPartKind.Drawings);
            OfficeXmlNode worksheetDrawing = drawingPart.Root;
            if (worksheetDrawing.IsNone) {
                return Array.Empty<ExcelWorksheetDrawingObjectInfo>();
            }

            ExcelPartRef workbookPart = worksheetPart.ParentParts().FirstOrDefault(parent => parent.Kind == ExcelPartKind.Workbook);
            ExcelWorksheetGeometryIndex geometry = image != null ? sheet.ReadImagingGeometry(image, automaticRowHeight) : CreateGeometry(sheet);
            if (image == null) geometry.AutomaticRowHeight = automaticRowHeight;
            var objects = new List<ExcelWorksheetDrawingObjectInfo>();
            bool defaultRowsHidden = leavesOutHidden && sheet.DefaultRowsHidden;
            // Groups are laid out over the rows that the output shows.
            geometry.HidesUndefinedRows = defaultRowsHidden;
            int order = 0;
            // Excel keeps newer drawings and equations in mc:AlternateContent, with a version every reader draws.
            foreach (OfficeXmlNode anchor in ExcelDrawingMarkup.Children(worksheetDrawing)) {
                foreach (OfficeXmlNode element in ExcelDrawingMarkup.Children(anchor)) {
                    // The charts of the worksheet are drawn from their own list.
                    if (IsHiddenDrawing(element) || drawsCharts && (IsDrawnChart(element, drawingPart) || StandsForDrawnChart(element, drawingPart))) continue;
                    AnchorPosition position = GetAnchorPosition(anchor, ExcelDrawingAnchorGeometry.TransformOf(element), drawingPart, geometry,
                        leavesOutHidden, defaultRowsHidden, out ExcelVisibleDrawingAnchor? cells);
                    int firstOfAnchor = objects.Count;
                    if (element.Is(Xdr, "sp") || element.Is(Xdr, "cxnSp")) {
                        // Office anchors a drawing turned a quarter around its turned outline; draw its own frame.
                        OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(element);
                        AnchorPosition framePosition = position;
                        if (ExcelDrawingAnchorGeometry.IsQuarterTurned(transform)) {
                            var box = GetOutline(anchor, transform, drawingPart, geometry, cells);
                            framePosition = AbsolutePosition(ExcelDrawingAnchorGeometry.SwapForQuarterTurn(box, transform),
                                geometry, position.Absolute.HasValue);
                        }
                        ExcelWorksheetDrawingObjectInfo info = CreateShapeInfo(element, framePosition, order, workbookPart, drawingPart);
                        if (ExcelDrawingAnchorGeometry.IsQuarterTurned(transform)
                            && !position.Absolute.HasValue) {
                            // Image export measures rows with its own defaults, so it places the frame from the cell outline.
                            info.CellOutline = (position.Row, position.Column, position.OffsetXPixels, position.OffsetYPixels,
                                position.WidthPixels, position.HeightPixels, position.ToColumn, position.ToRow,
                                position.ToOffsetXPixels, position.ToOffsetYPixels);
                        }
                        objects.Add(info);
                    } else if (element.Is(Xdr, "grpSp")) {
                        OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(element);
                        var box = GetOutline(anchor, transform, drawingPart, geometry, cells);
                        int member = 0;
                        AddGroupMembers(objects, element, ExcelDrawingAnchorGeometry.SwapForQuarterTurn(box, transform), position, order, workbookPart, drawingPart, geometry, OfficeTransform.Identity, ref member);
                        if (anchor.Is(Xdr, "oneCellAnchor")) {
                            for (int index = firstOfAnchor; index < objects.Count; index++) {
                                if (objects[index].GroupFrame is { } frame) {
                                    objects[index].GroupAnchor = (position.Row, position.Column, position.OffsetXPixels, position.OffsetYPixels,
                                        frame.X - box.X / EmusPerPixel, frame.Y - box.Y / EmusPerPixel);
                                }
                            }
                        }
                    } else if (IsUnsupportedDrawingElement(element)) {
                        objects.Add(drawsSmartArt ? CreateSmartArtInfo(element, position, order, workbookPart, drawingPart, geometry)
                            : CreateUnsupportedInfo(element, position, order, null));
                    }
                    for (int index = firstOfAnchor; index < objects.Count; index++) objects[index].HasTwoCellAnchor = anchor.Is(Xdr, "twoCellAnchor");
                    // A shape needs a starting cell; one whose anchor names none can't be placed either.
                    if (ExcelDrawingAnchorGeometry.IsBroken(anchor, ExcelDrawingAnchorGeometry.TransformOf(element), drawingPart)
                        || !element.Is(Xdr, "grpSp") && !position.Absolute.HasValue && (position.Row <= 0 || position.Column <= 0)) {
                        for (int index = firstOfAnchor; index < objects.Count; index++) objects[index].UnsupportedReason = ExcelDrawingAnchorGeometry.BrokenAnchorReason;
                    }
                    if (cells is { IsHidden: true } hidden) {
                        for (int index = firstOfAnchor; index < objects.Count; index++) objects[index].HiddenAt = (hidden.Row, hidden.Column);
                    }
                }
                order++;
            }

            return objects;
        }

        // The anchor box of a drawing on the sheet, over the visible cells when the anchor starts or ends in hidden ones.
        private static (long X, long Y, long Width, long Height) GetOutline(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingPart,
            ExcelWorksheetGeometryIndex geometry, ExcelVisibleDrawingAnchor? cells) =>
            cells is { IsAdjusted: true, IsHidden: false } visible
                ? (ExcelDrawingAnchorGeometry.ColumnStartEmu(geometry, visible.Column - 1) + visible.OffsetX.ToEmus(),
                    ExcelDrawingAnchorGeometry.RowStartEmu(geometry, visible.Row - 1) + visible.OffsetY.ToEmus(), visible.Width.ToEmus(), visible.Height.ToEmus())
                : ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(anchor, transform, drawingPart, geometry);

        /// <summary>
        /// Lists the drawings of a group at the places the group shows them: each child frame is mapped from the group's
        /// child space (<c>a:chOff</c>, <c>a:chExt</c>) onto the group's box on the sheet.
        /// </summary>
        private static void AddGroupMembers(List<ExcelWorksheetDrawingObjectInfo> objects, OfficeXmlNode group,
            (long X, long Y, long Width, long Height) box, AnchorPosition position, int order,
            ExcelPartRef workbookPart, ExcelPartRef drawingPart, ExcelWorksheetGeometryIndex geometry,
            OfficeTransform parent, ref int member, bool parentH = false, bool parentV = false, bool smartArt = false) {
            OfficeXmlNode frame = ExcelDrawingAnchorGeometry.TransformOf(group);
            bool localH = ReadBooleanAttribute(frame, "flipH"), localV = ReadBooleanAttribute(frame, "flipV");
            bool flipH = parentH ^ localH, flipV = parentV ^ localV;
            OfficeTransform map = MapGroup(frame, box, parent);
            if (!IsInCoordinateRange(map)) {
                objects.Add(CreateUnsupportedInfo(group, position, order, "group scaling exceeds the coordinate range"));
                // The drawings after this group keep the numbers that GetGroupMember gives them.
                member += CountMembers(group);
                return;
            }
            foreach (OfficeXmlNode child in GroupMembers(group)) {
                OfficeXmlNode transform = child.Is(Xdr, "graphicFrame") ? child.Child(Xdr, "xfrm") : ExcelDrawingAnchorGeometry.TransformOf(child);
                if (child.Is(Xdr, "grpSp")) {
                    AddGroupMembers(objects, child, FrameBox(transform), position, order, workbookPart, drawingPart,
                        geometry, map, ref member, flipH, flipV, smartArt);
                    continue;
                }
                member++;
                if (StandsForDrawnChart(child, drawingPart)) continue;
                if (!TryPlaceMember(transform, map, geometry, position.Absolute.HasValue, out AnchorPosition childPosition,
                    out OfficeTransform axes, out (double X, double Y, double Width, double Height) place)) {
                    objects.Add(CreateUnsupportedInfo(child, position, order, "drawing exceeds the coordinate range"));
                    continue;
                }
                if (child.Is(Xdr, "graphicFrame")) {
                    // The charts of the worksheet include those in groups.
                    if (!IsDrawnChart(child, drawingPart)) objects.Add(CreateUnsupportedInfo(child, childPosition, order, "graphic frames inside groups are not rendered yet"));
                    continue;
                }
                double sx = Math.Sqrt(axes.M11 * axes.M11 + axes.M12 * axes.M12);
                double sy = Math.Sqrt(axes.M21 * axes.M21 + axes.M22 * axes.M22);
                double dot = axes.M11 * axes.M21 + axes.M12 * axes.M22;
                if (Math.Abs(dot) > 1e-9 * sx * sy) {
                    objects.Add(CreateUnsupportedInfo(child, childPosition, order,
                        "unequal group scaling shears this rotated drawing"));
                    continue;
                }
                // Reflections are carried separately by the renderer. Undo the
                // horizontal one before measuring the angle of the first axis.
                double angle = Math.Atan2(flipH ? -axes.M12 : axes.M12, flipH ? -axes.M11 : axes.M11) * 180D / Math.PI;
                ExcelWorksheetDrawingObjectInfo info = CreateShapeInfo(child, childPosition, order, workbookPart, drawingPart, angle, flipH, flipV, smartArt);
                info.GroupFrame = (place.X / EmusPerPixel, place.Y / EmusPerPixel, place.Width / EmusPerPixel, place.Height / EmusPerPixel);
                info.GroupMember = member;
                objects.Add(info);
            }
        }

        /// <summary>The drawings and groups directly in a group that are shown, in drawing order.</summary>
        private static IEnumerable<OfficeXmlNode> GroupMembers(OfficeXmlNode group) =>
            ExcelDrawingMarkup.Children(group).Where(static child => child.NamespaceId == Xdr && !IsHiddenDrawing(child) &&
                child.LocalName is "sp" or "cxnSp" or "pic" or "grpSp" or "graphicFrame");

        private static int CountMembers(OfficeXmlNode group) =>
            GroupMembers(group).Sum(static child => child.Is(Xdr, "grpSp") ? CountMembers(child) : 1);

        private static (long X, long Y, long Width, long Height) FrameBox(OfficeXmlNode transform) {
            OfficeXmlNode offset = transform.Child(A, "off"), extents = transform.Child(A, "ext");
            return (offset.Int64Attribute("x") ?? 0L, offset.Int64Attribute("y") ?? 0L,
                extents.Int64Attribute("cx") ?? 0L, extents.Int64Attribute("cy") ?? 0L);
        }

        /// <summary>The map from a group's child space (<c>a:chOff</c>, <c>a:chExt</c>) through its box and its parents' maps onto the sheet.</summary>
        private static OfficeTransform MapGroup(OfficeXmlNode frame, (long X, long Y, long Width, long Height) box, OfficeTransform parent) {
            TryGetRotationDegrees(frame, out double rotation);
            var orientation = new OfficeImageFrameTransform(rotation, box.X + box.Width / 2D, box.Y + box.Height / 2D,
                ReadBooleanAttribute(frame, "flipH"), ReadBooleanAttribute(frame, "flipV"));
            OfficeXmlNode childOffset = frame.Child(A, "chOff"), childExtents = frame.Child(A, "chExt");
            long childX = childOffset.Int64Attribute("x") ?? 0L, childY = childOffset.Int64Attribute("y") ?? 0L;
            long childWidth = childExtents.Int64Attribute("cx") ?? 0L, childHeight = childExtents.Int64Attribute("cy") ?? 0L;
            double scaleX = childWidth > 0L ? box.Width / (double)childWidth : 1D;
            double scaleY = childHeight > 0L ? box.Height / (double)childHeight : 1D;
            // Keep the affine map until the leaf. An inner rotation can cancel an
            // outer one even when an intermediate group has non-orthogonal axes.
            return OfficeTransform.Translate(-(double)childX, -(double)childY)
                .Then(OfficeTransform.Scale(scaleX, scaleY)).Then(OfficeTransform.Translate(box.X, box.Y))
                .Then(orientation.CreateDestinationTransform()).Then(parent);
        }

        // Bound intermediate maps too. Repeated extreme chExt ratios must not
        // overflow a later multiplication before the leaf is checked.
        private static bool IsInCoordinateRange(OfficeTransform map) =>
            Math.Abs(map.M11) < long.MaxValue && Math.Abs(map.M12) < long.MaxValue &&
            Math.Abs(map.M21) < long.MaxValue && Math.Abs(map.M22) < long.MaxValue;

        /// <summary>Places a member of a group on the sheet by its frame before it is turned, in EMUs.</summary>
        private static bool TryPlaceMember(OfficeXmlNode transform, OfficeTransform map, ExcelWorksheetGeometryIndex geometry, bool absolute,
            out AnchorPosition position, out OfficeTransform axes, out (double X, double Y, double Width, double Height) place) {
            var box = FrameBox(transform);
            OfficePoint center = map.TransformPoint(new OfficePoint(box.X + box.Width / 2D, box.Y + box.Height / 2D));
            TryGetRotationDegrees(transform, out double rotation);
            axes = OfficeTransform.RotateDegrees(rotation).Then(map);
            double width = box.Width * Math.Sqrt(axes.M11 * axes.M11 + axes.M12 * axes.M12);
            double height = box.Height * Math.Sqrt(axes.M21 * axes.M21 + axes.M22 * axes.M22);
            place = (center.X - width / 2D, center.Y - height / 2D, width, height);
            position = default;
            if (!(Math.Abs(center.X) < long.MaxValue) || !(Math.Abs(center.Y) < long.MaxValue) || !(width < long.MaxValue) || !(height < long.MaxValue) ||
                !(Math.Abs(place.X) < long.MaxValue) || !(Math.Abs(place.Y) < long.MaxValue)) return false;
            long w = (long)Math.Round(width), h = (long)Math.Round(height);
            position = AbsolutePosition(((long)Math.Round(center.X - w / 2D), (long)Math.Round(center.Y - h / 2D), w, h), geometry, absolute);
            return true;
        }

        private static bool IsDrawnChart(OfficeXmlNode frame, ExcelPartRef drawingPart) =>
            frame.Child(A, "graphic").Child(A, "graphicData").Child(OfficeXmlNamespaces.Chart, "chart").Exists ||
            ExcelSheet.TryGetModernChartPart(frame, drawingPart) is { IsNone: false } modern && OfficeOpenXmlChartExReader.IsDrawnType(modern.Root);

        /// <summary>
        /// Whether a drawing is the box that Excel stores beside an Office 2016 chart for older versions, which say that they
        /// cannot show the chart. It is left out when the chart itself is drawn.
        /// </summary>
        private static bool StandsForDrawnChart(OfficeXmlNode element, ExcelPartRef drawingPart) {
            OfficeXmlNode fallback = element.Parent;
            // The two versions hold either the drawing or its whole anchor.
            if (ExcelDrawingAnchorGeometry.IsAnchor(fallback)) fallback = fallback.Parent;
            if (!fallback.Is(OfficeXmlNamespaces.MarkupCompatibility, "Fallback")) return false;
            foreach (OfficeXmlNode choice in fallback.Parent.Children(OfficeXmlNamespaces.MarkupCompatibility, "Choice")) {
                foreach (OfficeXmlNode frame in choice.Descendants(Xdr, "graphicFrame")) {
                    if (IsDrawnChart(frame, drawingPart)) return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Finds where a group shows the frame of a chart, with the group's own scaling and any groups around it. Returns false
        /// when the place is outside the coordinate range. A chart is always drawn upright, as Excel does.
        /// </summary>
        internal static bool TryPlaceGroupedFrame(OfficeXmlNode frame, ExcelPartRef drawingPart, ExcelWorksheetGeometryIndex geometry,
            bool leavesOutHidden, bool defaultRowsHidden, out ExcelGroupedFramePlace place) {
            place = default;
            var groups = new Stack<OfficeXmlNode>();
            OfficeXmlNode anchor = frame.Parent;
            for (; anchor.Exists && !(anchor.NamespaceId == Xdr && anchor.LocalName is "oneCellAnchor" or "twoCellAnchor" or "absoluteAnchor"); anchor = anchor.Parent) {
                if (anchor.Is(Xdr, "grpSp")) groups.Push(anchor);
            }
            if (anchor.IsNone || groups.Count == 0) return false;
            bool shownRows = geometry.HidesUndefinedRows;
            geometry.HidesUndefinedRows = defaultRowsHidden;
            try {
                OfficeXmlNode outer = ExcelDrawingAnchorGeometry.TransformOf(groups.Peek());
                AnchorPosition position = GetAnchorPosition(anchor, outer, drawingPart, geometry, leavesOutHidden, defaultRowsHidden, out ExcelVisibleDrawingAnchor? cells);
                var outline = GetOutline(anchor, outer, drawingPart, geometry, cells);
                var box = ExcelDrawingAnchorGeometry.SwapForQuarterTurn(outline, outer);
                OfficeTransform map = OfficeTransform.Identity;
                foreach (OfficeXmlNode group in groups) {
                    OfficeXmlNode transform = ExcelDrawingAnchorGeometry.TransformOf(group);
                    map = MapGroup(transform, group == groups.Peek() ? box : FrameBox(transform), map);
                    if (!IsInCoordinateRange(map)) return false;
                }
                if (!TryPlaceMember(frame.Child(Xdr, "xfrm"), map, geometry, position.Absolute.HasValue, out AnchorPosition at, out _, out var member)) return false;
                place = new ExcelGroupedFramePlace(at.Row, at.Column, at.OffsetXPixels, at.OffsetYPixels, at.WidthPixels, at.HeightPixels,
                    at.Absolute, cells is { IsHidden: true }, anchor.Is(Xdr, "oneCellAnchor")
                        ? (position.Row, position.Column, position.OffsetXPixels, position.OffsetYPixels, (member.X - outline.X) / EmusPerPixel, (member.Y - outline.Y) / EmusPerPixel)
                        : null);
                return true;
            } finally {
                geometry.HidesUndefinedRows = shownRows;
            }
        }

        /// <summary>The place of a drawing among the shown members of its outermost group, counted from one, or zero outside a group.</summary>
        internal static int GetGroupMember(OfficeXmlNode frame) {
            OfficeXmlNode outermost = default;
            for (OfficeXmlNode parent = frame.Parent; parent.Exists; parent = parent.Parent) {
                if (parent.Is(Xdr, "grpSp")) outermost = parent;
            }
            int member = 0;
            if (outermost.Exists) Count(outermost);
            return member;

            bool Count(OfficeXmlNode group) {
                foreach (OfficeXmlNode child in GroupMembers(group)) {
                    if (child.Is(Xdr, "grpSp")) {
                        if (Count(child)) return true;
                        continue;
                    }
                    member++;
                    if (child == frame) return true;
                }
                return false;
            }
        }

        /// <summary>Whether a drawing is in a group and is hidden itself or through one of its groups.</summary>
        internal static bool IsHiddenInGroup(OfficeXmlNode frame) {
            bool hidden = IsHiddenDrawing(frame), grouped = false;
            for (OfficeXmlNode parent = frame.Parent; parent.Exists; parent = parent.Parent) {
                if (!parent.Is(Xdr, "grpSp")) continue;
                grouped = true;
                hidden |= IsHiddenDrawing(parent);
            }
            return grouped && hidden;
        }

        private static (int Row, int Column, int OffsetX, int OffsetY) ResolveAbsoluteOrigin(
            ExcelWorksheetGeometryIndex geometry, int x, int y) {
            ResolveAbsoluteColumn(geometry, x, out int column, out int columnOffset);
            ResolveAbsoluteRow(geometry, y, out int row, out int rowOffset);
            return (row, column, x < 0 ? x : columnOffset, y < 0 ? y : rowOffset);
        }

        private static ExcelWorksheetGeometryIndex CreateGeometry(ExcelSheet sheet) =>
            ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();

        private static AnchorPosition AbsolutePosition((long X, long Y, long Width, long Height) box,
            ExcelWorksheetGeometryIndex geometry, bool absolute) {
            int x = ExcelImageExportLimits.OffsetPixels(OfficeLength.Emus(box.X));
            int y = ExcelImageExportLimits.OffsetPixels(OfficeLength.Emus(box.Y));
            var origin = ResolveAbsoluteOrigin(geometry, x, y);
            return new AnchorPosition(origin.Row, origin.Column, origin.OffsetX, origin.OffsetY,
                ExcelImageExportLimits.ClampExtentPixels(ParseEmuPixels(box.Width)),
                ExcelImageExportLimits.ClampExtentPixels(ParseEmuPixels(box.Height)),
                toColumn: null, toRow: null, toOffsetXPixels: 0, toOffsetYPixels: 0,
                absolute: absolute ? (x, y) : null);
        }

        private static ExcelWorksheetDrawingObjectInfo CreateShapeInfo(OfficeXmlNode shape, AnchorPosition position, int order, ExcelPartRef workbookPart, ExcelPartRef drawingPart,
            double? composedRotation = null, bool parentH = false, bool parentV = false, bool smartArt = false) {
            string name = GetDrawingName(shape, "shape");
            OfficeXmlNode shapeProperties = shape.Child(Xdr, "spPr");
            OfficeXmlNode textBody = shape.Child(Xdr, "txBody");
            OfficeXmlNode transform = shapeProperties.Child(A, "xfrm");
            TryGetRotationDegrees(transform, out double rotationDegrees);

            bool picture = shape.Is(Xdr, "pic");
            if (picture && shapeProperties.Child(A, "custGeom").Exists)
                return CreateUnsupportedInfo(shape, position, order, "custom picture geometry cannot be clipped safely");
            if (!smartArt && !picture && shapeProperties.Child(A, "custGeom").Exists) return CreateFreeformInfo();
            string shapePresetName = "rect";
            OfficeShapeKind shapeKind = OfficeShapeKind.Rectangle;
            string? unsupportedReason;
            if (!smartArt && (!picture || shapeProperties.Child(A, "prstGeom").Exists) &&
                !TryGetShapePreset(shapeProperties, out shapePresetName, out shapeKind, out unsupportedReason)) {
                return CreateUnsupportedInfo(shape, position, order, unsupportedReason);
            }

            string? fillColorArgb = null;
            OfficeShapeFill? paint = null;
            OfficeXmlNode pictureFill = shape.Child(Xdr, "blipFill");
            if (!picture && !TryGetFill(shapeProperties, workbookPart, drawingPart, out fillColorArgb, out paint,
                    out pictureFill, out unsupportedReason)) {
                return CreateUnsupportedInfo(shape, position, order, unsupportedReason);
            }

            (ExcelPartRef Image, bool Tile, double? Opacity)? source = null;
            if (picture || pictureFill.Exists) {
                static bool HasInsets(OfficeXmlNode rectangle) => rectangle.Exists &&
                    new[] { "l", "t", "r", "b" }.Any(side => rectangle.Attribute(side) is not (null or "0" or "0%"));
                if (HasInsets(pictureFill.Child(A, "srcRect")) || HasInsets(pictureFill.Child(A, "stretch").Child(A, "fillRect")))
                    return CreateUnsupportedInfo(shape, position, order, "cropped pictures cannot be drawn without exposing hidden content");
                // Rendering the original bytes without a visibility effect can expose deliberately hidden pixels.
                var blip = pictureFill.Child(A, "blip");
                bool hasOpacity = false;
                foreach (var effect in blip.Children()) {
                    if (effect.Is(A, "extLst")) continue;
                    if (!effect.Is(A, "alphaModFix") || hasOpacity ||
                        effect.Attribute("amt") != null && OfficeDrawingColorTransforms.ParsePercentage(effect.Attribute("amt")) == null)
                        return CreateUnsupportedInfo(shape, position, order, "picture effects cannot be reproduced safely");
                    hasOpacity = true;
                }
                OfficeXmlNode tile = pictureFill.Child(A, "tile");
                if (tile.Exists && (tile.Attribute("sx") is not (null or "100000" or "100%") ||
                    tile.Attribute("sy") is not (null or "100000" or "100%") ||
                    tile.Attribute("tx") is not (null or "0") || tile.Attribute("ty") is not (null or "0") ||
                    tile.Attribute("flip") is not (null or "none") || tile.Attribute("algn") is not (null or "tl")))
                    return CreateUnsupportedInfo(shape, position, order, "transformed picture tiles are unsupported");
                source = ExcelDrawingFillXml.PictureSource(pictureFill, drawingPart);
                if (source.Value.Image.Kind != ExcelPartKind.Image)
                    return CreateUnsupportedInfo(shape, position, order, "missing picture data");
            }

            if (!TryGetStroke(
                shapeProperties,
                workbookPart,
                out string? strokeColorArgb,
                out double strokeWidth,
                out OfficeStrokeDashStyle strokeDashStyle,
                out OfficeStrokeLineCap? strokeLineCap,
                out OfficeStrokeLineJoin? strokeLineJoin,
                out unsupportedReason)) {
                return CreateUnsupportedInfo(shape, position, order, unsupportedReason);
            }

            var lines = new List<string>();
            foreach (OfficeXmlNode paragraph in textBody.Children(A, "p")) {
                string line = ExcelDrawingShapeReader.GetParagraphText(paragraph, Environment.NewLine);
                if (!string.IsNullOrEmpty(line)) lines.Add(line);
            }
            string text = string.Join(Environment.NewLine, lines);
            OfficeAlignment textAlignment = ResolveTextAlignment(textBody);
            OfficeXmlNode bodyProperties = textBody.Child(A, "bodyPr");
            OfficeTextVerticalAlignment textVerticalAlignment = ResolveTextVerticalAlignment(bodyProperties);
            bool textWrap = ResolveTextWrap(bodyProperties);
            bool textShrinkToFit = ResolveTextShrinkToFit(bodyProperties);
            bool textResizeShapeToFit = ResolveTextResizeShapeToFit(bodyProperties);
            ExcelDrawingTextOrientation textOrientation = ResolveTextOrientation(bodyProperties);
            DrawingTextInsets textInsets = ResolveTextInsets(bodyProperties);
            DrawingTextStyle textStyle = ResolveTextStyle(textBody, workbookPart);
            OfficeXmlNode effects = shapeProperties.Child(A, "effectLst");
            TryCreateGlow(effects.Child(A, "glow"), workbookPart, out OfficeGlow? glow);
            TryCreateShadow(effects.Child(A, "outerShdw"), workbookPart, out OfficeShadow? shadow);
            ExcelDrawingOutline outline = ExcelDrawingShapeReader.ReadOutline(shapeProperties, workbookPart);

            return new ExcelWorksheetDrawingObjectInfo(
                name,
                picture ? "pic" : "shape",
                order,
                position.Row,
                position.Column,
                position.OffsetXPixels,
                position.OffsetYPixels,
                position.WidthPixels,
                position.HeightPixels,
                position.ToColumn,
                position.ToRow,
                position.ToOffsetXPixels,
                position.ToOffsetYPixels,
                shapePresetName,
                shapeKind,
                parentH ^ ReadBooleanAttribute(transform, "flipH"),
                parentV ^ ReadBooleanAttribute(transform, "flipV"),
                composedRotation ?? rotationDegrees,
                fillColorArgb,
                strokeColorArgb,
                strokeWidth,
                strokeDashStyle,
                strokeLineCap,
                strokeLineJoin,
                text,
                textAlignment,
                textVerticalAlignment,
                textStyle.ColorArgb,
                textStyle.FontFamily,
                textStyle.FontSize,
                textStyle.FontStyle,
                textWrap,
                textShrinkToFit,
                textResizeShapeToFit,
                textOrientation,
                textInsets.Left,
                textInsets.Top,
                textInsets.Right,
                textInsets.Bottom,
                glow,
                shadow,
                unsupportedReason: null) {
                Source = shape,
                Absolute = position.Absolute,
                Paint = paint,
                PictureSource = source,
                StartArrow = outline.StartArrow,
                EndArrow = outline.EndArrow
            };

            // A shape with an outline of its own is drawn as a diagram that holds nothing else.
            ExcelWorksheetDrawingObjectInfo CreateFreeformInfo() {
                ExcelWorksheetDrawingObjectInfo Create() =>
                    CreateShapeInfo(shape, position, order, workbookPart, drawingPart, composedRotation, parentH, parentV, smartArt: true);
                ExcelWorksheetDrawingObjectInfo content = Create();
                if (content.UnsupportedReason != null) return content;
                IReadOnlyList<ExcelSmartArtParagraph> paragraphs = ExcelSmartArtParagraph.Read(shape, workbookPart);
                if (ExcelSmartArtDiagram.CreateGeometry(shapeProperties, position.WidthPixels, position.HeightPixels, 96D / 72D) == null)
                    return CreateUnsupportedInfo(shape, position, order, "shape geometry is not supported");
                if (!ExcelSmartArtParagraph.CanDraw(paragraphs))
                    return CreateUnsupportedInfo(shape, position, order, "its text exceeds the limits of drawn text");
                ExcelWorksheetDrawingObjectInfo frame = Create();
                frame.ShowSmartArt(new ExcelSmartArtDiagram(position.WidthPixels, position.HeightPixels,
                    new[] { new ExcelSmartArtDiagram.Shape(content, 0D, 0D, position.WidthPixels, position.HeightPixels, paragraphs) },
                    paragraphs.Any(static paragraph => paragraph.LosesLabel) ? new[] { content.Name + ": automatic numbers and picture bullets are not supported" } : Array.Empty<string>()));
                return frame;
            }
        }

        /// <summary>Gives a shape that cannot be drawn the form, fill and outline that can be read.</summary>
        internal static void ReadAppearance(ExcelWorksheetDrawingObjectInfo shape, ExcelPartRef workbookPart, ExcelPartRef drawingPart) {
            OfficeXmlNode properties = shape.Source.Child(Xdr, "spPr");
            if (TryGetShapePreset(properties, out _, out OfficeShapeKind kind, out _)) shape.ShapeKind = kind;
            if (TryGetFill(properties, workbookPart, drawingPart, out string? fill, out _, out _, out _)) shape.FillColorArgb = fill;
            if (TryGetStroke(properties, workbookPart, out string? stroke, out double width, out _, out _, out _, out _)) {
                shape.StrokeColorArgb = stroke;
                shape.StrokeWidth = width;
            }
        }

        // A diagram is one drawing at its own anchor, so pages and print areas keep its shapes together.
        private static ExcelWorksheetDrawingObjectInfo CreateSmartArtInfo(OfficeXmlNode frame, AnchorPosition position, int order,
            ExcelPartRef workbookPart, ExcelPartRef drawingPart, ExcelWorksheetGeometryIndex geometry) {
            ExcelWorksheetDrawingObjectInfo info = CreateUnsupportedInfo(frame, position, order, null);
            long width = OfficeLength.Pixels(position.WidthPixels).ToEmus(), height = OfficeLength.Pixels(position.HeightPixels).ToEmus();
            // The anchor of a diagram turned a quarter surrounds its turned outline.
            var box = ExcelDrawingAnchorGeometry.SwapForQuarterTurn((0L, 0L, width, height), frame.Child(Xdr, "xfrm"));
            if (!ExcelSmartArtDiagram.TryReadShapes(frame, workbookPart, drawingPart, box.Width, box.Height, out OfficeXmlNode group, out ExcelPartRef storedDrawing)) return info;
            var members = new List<ExcelWorksheetDrawingObjectInfo>();
            int count = 0;
            AddGroupMembers(members, group, box, AbsolutePosition(box, geometry, absolute: true), order, workbookPart, storedDrawing, geometry,
                OfficeTransform.Identity, ref count, smartArt: true);
            var shapes = new List<ExcelSmartArtDiagram.Shape>(members.Count);
            var omissions = new List<string>();
            foreach (ExcelWorksheetDrawingObjectInfo member in members) {
                string? reason = member.UnsupportedReason;
                if (reason == null && member.GroupFrame is { } place) {
                    IReadOnlyList<ExcelSmartArtParagraph> paragraphs = ExcelSmartArtParagraph.Read(member.Source, workbookPart);
                    if (ExcelSmartArtDiagram.CreateGeometry(member.Source.Child(Xdr, "spPr"), place.Width, place.Height, 96D / 72D) == null) {
                        reason = "shape geometry is not supported";
                    } else if (!ExcelSmartArtParagraph.CanDraw(paragraphs)) {
                        reason = "its text exceeds the limits of drawn text";
                    } else {
                        shapes.Add(new ExcelSmartArtDiagram.Shape(member, place.X, place.Y, place.Width, place.Height, paragraphs));
                        if (paragraphs.Any(static paragraph => paragraph.LosesLabel)) omissions.Add(member.Name + ": automatic numbers and picture bullets are not supported");
                        continue;
                    }
                }
                omissions.Add(member.Name + ": " + (reason ?? "it is not supported"));
            }
            if (shapes.Count > 0) info.ShowSmartArt(new ExcelSmartArtDiagram(position.WidthPixels, position.HeightPixels, shapes, omissions));
            return info;
        }

        private static ExcelWorksheetDrawingObjectInfo CreateUnsupportedInfo(OfficeXmlNode element, AnchorPosition position, int order, string? unsupportedReason) {
            string kind = GetDrawingElementDisplayName(element);
            string name = GetDrawingName(element, "unnamed " + kind);
            return new ExcelWorksheetDrawingObjectInfo(
                name,
                kind,
                order,
                position.Row,
                position.Column,
                position.OffsetXPixels,
                position.OffsetYPixels,
                position.WidthPixels,
                position.HeightPixels,
                position.ToColumn,
                position.ToRow,
                position.ToOffsetXPixels,
                position.ToOffsetYPixels,
                shapePresetName: string.Empty,
                shapeKind: null,
                horizontalFlip: false,
                verticalFlip: false,
                rotationDegrees: 0D,
                fillColorArgb: null,
                strokeColorArgb: null,
                strokeWidth: 0D,
                strokeDashStyle: OfficeStrokeDashStyle.Solid,
                strokeLineCap: null,
                strokeLineJoin: null,
                text: string.Empty,
                textAlignment: OfficeAlignment.Center,
                textVerticalAlignment: OfficeTextVerticalAlignment.Center,
                textColorArgb: null,
                textFontFamily: null,
                textFontSize: null,
                textFontStyle: OfficeFontStyle.Regular,
                textWrap: false,
                textShrinkToFit: false,
                textResizeShapeToFit: false,
                textOrientation: ExcelDrawingTextOrientation.Horizontal,
                textInsetLeft: 0D,
                textInsetTop: 0D,
                textInsetRight: 0D,
                textInsetBottom: 0D,
                glow: null,
                shadow: null,
                unsupportedReason: unsupportedReason) { Source = element, Absolute = position.Absolute };
        }

        // The exporter centers text whose alignment it cannot place exactly, as it always has.
        private static OfficeAlignment ResolveTextAlignment(OfficeXmlNode textBody) =>
            ExcelDrawingShapeReader.ReadTextAlignment(textBody) switch {
                OfficeAlignment.Left => OfficeAlignment.Left,
                OfficeAlignment.Right => OfficeAlignment.Right,
                _ => OfficeAlignment.Center
            };

        private static OfficeTextVerticalAlignment ResolveTextVerticalAlignment(OfficeXmlNode bodyProperties) =>
            ExcelDrawingShapeReader.ReadVerticalAlignment(bodyProperties) ?? OfficeTextVerticalAlignment.Center;

        private static bool ResolveTextWrap(OfficeXmlNode bodyProperties) {
            if (bodyProperties.IsNone) {
                return false;
            }

            string? wrap = GetRawAttribute(bodyProperties, "wrap");
            return !string.Equals(wrap, "none", StringComparison.OrdinalIgnoreCase);
        }

        private static bool ResolveTextShrinkToFit(OfficeXmlNode bodyProperties) =>
            bodyProperties.Child(A, "normAutofit").Exists;

        private static bool ResolveTextResizeShapeToFit(OfficeXmlNode bodyProperties) =>
            bodyProperties.Child(A, "spAutoFit").Exists;

        private static ExcelDrawingTextOrientation ResolveTextOrientation(OfficeXmlNode bodyProperties) {
            string? vertical = GetRawAttribute(bodyProperties, "vert");
            if (string.IsNullOrWhiteSpace(vertical) || string.Equals(vertical, "horz", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.Horizontal;
            }

            if (string.Equals(vertical, "vert", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.Vertical;
            }

            if (string.Equals(vertical, "vert270", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.Vertical270;
            }

            if (string.Equals(vertical, "eaVert", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.EastAsianVertical;
            }

            if (string.Equals(vertical, "mongolianVert", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.MongolianVertical;
            }

            if (string.Equals(vertical, "wordArtVert", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.WordArtVertical;
            }

            if (string.Equals(vertical, "wordArtVertRtl", StringComparison.OrdinalIgnoreCase)) {
                return ExcelDrawingTextOrientation.WordArtVerticalRightToLeft;
            }

            return ExcelDrawingTextOrientation.Unknown;
        }

        private static DrawingTextInsets ResolveTextInsets(OfficeXmlNode bodyProperties) {
            if (bodyProperties.IsNone) {
                return DrawingTextInsets.None;
            }

            return new DrawingTextInsets(
                ParseEmuPixels(GetRawAttribute(bodyProperties, "lIns"), DefaultLeftRightTextInsetEmu),
                ParseEmuPixels(GetRawAttribute(bodyProperties, "tIns"), DefaultTopBottomTextInsetEmu),
                ParseEmuPixels(GetRawAttribute(bodyProperties, "rIns"), DefaultLeftRightTextInsetEmu),
                ParseEmuPixels(GetRawAttribute(bodyProperties, "bIns"), DefaultTopBottomTextInsetEmu));
        }

        private static DrawingTextStyle ResolveTextStyle(OfficeXmlNode textBody, ExcelPartRef workbookPart) {
            OfficeXmlNode runProperties = textBody.IsNone ? default : FirstContentDescendant(textBody, A, "rPr");
            OfficeXmlNode reference = textBody.IsNone ? default : textBody.Parent.Child(Xdr, "style").Child(A, "fontRef");
            if (runProperties.IsNone && reference.IsNone) {
                return DrawingTextStyle.Default;
            }

            ExcelRichTextRun run = ExcelDrawingShapeReader.ReadRun(runProperties, string.Empty, workbookPart);
            // The style of the shape gives the color and theme font that the text leaves out.
            run.Color ??= ExcelDrawingShapeReader.ResolveColor(reference.Child(A, "schemeClr"), workbookPart);
            run.FontFamily ??= ExcelDrawingShapeReader.ResolveThemeFontFamily(reference.Attribute("idx") switch { "major" => "+mj-lt", "minor" => "+mn-lt", _ => null }, workbookPart);
            OfficeFontStyle fontStyle = OfficeFontStyle.Regular;
            if (run.Bold) fontStyle |= OfficeFontStyle.Bold;
            if (run.Italic) fontStyle |= OfficeFontStyle.Italic;
            if (run.Underline) fontStyle |= OfficeFontStyle.Underline;
            if (run.Strikethrough) fontStyle |= OfficeFontStyle.Strikethrough;
            return new DrawingTextStyle(run.Color?.ToArgbHex(), run.FontFamily, run.FontSize?.ToPoints(), fontStyle);
        }

        private static AnchorPosition GetAnchorPosition(OfficeXmlNode anchor, OfficeXmlNode transform, ExcelPartRef drawingPart,
            ExcelWorksheetGeometryIndex geometry, bool leavesOutHidden, bool defaultRowsHidden, out ExcelVisibleDrawingAnchor? cells) {
            cells = null;
            if (anchor.Is(Xdr, "absoluteAnchor")) {
                OfficeXmlNode absolutePosition = anchor.Child(Xdr, "pos");
                OfficeXmlNode absoluteExtent = anchor.Child(Xdr, "ext");
                return AbsolutePosition((absolutePosition.Int64Attribute("x") ?? 0L, absolutePosition.Int64Attribute("y") ?? 0L,
                    absoluteExtent.Int64Attribute("cx") ?? 0L, absoluteExtent.Int64Attribute("cy") ?? 0L), geometry, true);
            }

            bool oneCell = anchor.Is(Xdr, "oneCellAnchor");
            bool twoCell = anchor.Is(Xdr, "twoCellAnchor");
            OfficeXmlNode fromMarker = oneCell || twoCell ? anchor.Child(Xdr, "from") : default;
            OfficeXmlNode toMarker = twoCell ? anchor.Child(Xdr, "to") : default;
            OfficeXmlNode extent = oneCell ? anchor.Child(Xdr, "ext") : default;

            int row = ParseOneBasedMarker(fromMarker.ChildText(Xdr, "row"), 1048576);
            int column = ParseOneBasedMarker(fromMarker.ChildText(Xdr, "col"), 16384);
            int offsetX = ParseOffsetPixels(fromMarker.ChildText(Xdr, "colOff"));
            int offsetY = ParseOffsetPixels(fromMarker.ChildText(Xdr, "rowOff"));
            int? toRow = ParseOneBasedMarkerOrNull(toMarker.ChildText(Xdr, "row"), 1048576);
            int? toColumn = ParseOneBasedMarkerOrNull(toMarker.ChildText(Xdr, "col"), 16384);
            int toOffsetX = ParseOffsetPixels(toMarker.ChildText(Xdr, "colOff"));
            int toOffsetY = ParseOffsetPixels(toMarker.ChildText(Xdr, "rowOff"));
            int width = ExcelImageExportLimits.ClampExtentPixels(ParseEmuPixels(extent.Int64Attribute("cx")));
            int height = ExcelImageExportLimits.ClampExtentPixels(ParseEmuPixels(extent.Int64Attribute("cy")));
            if (twoCell && toColumn.HasValue && toRow.HasValue) {
                width = ResolveTwoCellWidthPixels(geometry, column, offsetX, toColumn.Value, toOffsetX);
                height = ResolveTwoCellHeightPixels(geometry, row, offsetY, toRow.Value, toOffsetY);
            }

            if (row > 0 && column > 0 && (leavesOutHidden || twoCell)) {
                ExcelVisibleDrawingAnchor covered = ExcelVisibleDrawingAnchor.Read(anchor, transform, drawingPart, OfficeLength.Pixels(width),
                    OfficeLength.Pixels(height), leavesOutHidden ? geometry : null, defaultRowsHidden);
                cells = covered;
                if (covered.IsAdjusted && !covered.IsHidden || toRow.HasValue && covered.ToRow == null) {
                    return new AnchorPosition(covered.Row, covered.Column, ExcelImageExportLimits.OffsetPixels(covered.OffsetX), ExcelImageExportLimits.OffsetPixels(covered.OffsetY),
                        ExcelImageExportLimits.ExtentPixels(covered.Width), ExcelImageExportLimits.ExtentPixels(covered.Height), covered.ToColumn, covered.ToRow,
                        ExcelImageExportLimits.OffsetPixels(covered.ToOffsetX), ExcelImageExportLimits.OffsetPixels(covered.ToOffsetY));
                }
            }

            return new AnchorPosition(row, column, offsetX, offsetY, width, height, toColumn, toRow, toOffsetX, toOffsetY);
        }

        private static void ResolveAbsoluteColumn(ExcelWorksheetGeometryIndex geometry, int absolutePixels, out int column, out int offsetPixels) {
            absolutePixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(absolutePixels);
            int cursor = 0;
            int maximumColumn = Math.Min(16384, ExcelImageExportLimits.MaximumAnchorSpanCells);
            for (column = 1; ; column++) {
                int width = geometry.GetSimpleColumnWidthPixels(column);
                if (column == maximumColumn || cursor + width > absolutePixels) {
                    offsetPixels = Math.Max(0, absolutePixels - cursor);
                    return;
                }

                cursor += width;
            }
        }

        private static void ResolveAbsoluteRow(ExcelWorksheetGeometryIndex geometry, int absolutePixels, out int row, out int offsetPixels) {
            absolutePixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(absolutePixels);
            int cursor = 0;
            int maximumRow = Math.Min(1048576, ExcelImageExportLimits.MaximumAnchorSpanCells);
            for (row = 1; ; row++) {
                int height = geometry.GetRowHeightPixels(row);
                if (row == maximumRow || cursor + height > absolutePixels) {
                    offsetPixels = Math.Max(0, absolutePixels - cursor);
                    return;
                }

                cursor += height;
            }
        }

        private static int ResolveTwoCellWidthPixels(ExcelWorksheetGeometryIndex geometry, int fromColumn, int fromOffsetPixels, int toColumn, int toOffsetPixels) {
            if (!ExcelImageExportLimits.IsValidMarkerSpan(fromColumn - 1, toColumn - 1, 16384)) {
                return 0;
            }

            long pixels = -(long)fromOffsetPixels + toOffsetPixels;
            for (int column = fromColumn; column < toColumn; column++) {
                pixels += geometry.GetSimpleColumnWidthPixels(column);
            }

            return ExcelImageExportLimits.ClampExtentPixels((int)Math.Max(0L, Math.Min(int.MaxValue, pixels)));
        }

        private static int ResolveTwoCellHeightPixels(ExcelWorksheetGeometryIndex geometry, int fromRow, int fromOffsetPixels, int toRow, int toOffsetPixels) {
            if (!ExcelImageExportLimits.IsValidMarkerSpan(fromRow - 1, toRow - 1, 1048576)) {
                return 0;
            }

            long pixels = -(long)fromOffsetPixels + toOffsetPixels;
            for (int row = fromRow; row < toRow; row++) {
                pixels += geometry.GetRowHeightPixels(row);
            }

            return ExcelImageExportLimits.ClampExtentPixels((int)Math.Max(0L, Math.Min(int.MaxValue, pixels)));
        }

        private static bool TryGetShapePreset(OfficeXmlNode shapeProperties, out string shapePresetName, out OfficeShapeKind shapeKind, out string? unsupportedReason) {
            shapePresetName = shapeProperties.Child(A, "prstGeom").Attribute("prst") ?? string.Empty;
            shapeKind = OfficeShapeKind.Rectangle;
            if (!OfficeShapePresets.TryCreate(shapePresetName, width: 1D, height: 1D, out OfficeShape? sharedShape) || sharedShape == null) {
                unsupportedReason = string.IsNullOrWhiteSpace(shapePresetName)
                    ? "shape geometry is missing"
                    : "shape geometry '" + shapePresetName + "' is not rendered yet";
                return false;
            }

            shapeKind = sharedShape.Kind;
            unsupportedReason = null;
            return true;
        }

        private static bool TryGetFill(OfficeXmlNode properties, ExcelPartRef workbookPart, ExcelPartRef drawingPart,
            out string? fillColorArgb, out OfficeShapeFill? paint, out OfficeXmlNode picture, out string? unsupportedReason) {
            OfficeShapeFill? fill = ExcelDrawingShapeReader.ReadFill(properties, workbookPart, drawingPart, out bool unresolved,
                out picture, deferPictures: true);
            fillColorArgb = null;
            paint = null;
            unsupportedReason = null;
            switch (fill?.Kind) {
                case OfficeShapeFillKind.None:
                    return true;
                case OfficeShapeFillKind.Solid:
                    fillColorArgb = fill.Color.ToArgbHex();
                    return true;
                case OfficeShapeFillKind.LinearGradient:
                case OfficeShapeFillKind.PathGradient:
                    // The first stop stands in where a renderer cannot paint the gradient.
                    fillColorArgb = fill.GradientStops[0].Color.ToArgbHex();
                    paint = fill;
                    return true;
                case OfficeShapeFillKind.Pattern:
                    paint = fill;
                    return true;
            }

            // A shape with no fill choice and no style has an implicit fill this exporter does not guess.
            bool implicitFill = !unresolved
                && !properties.IsNone
                && !HasFillChoice(properties)
                && !properties.Parent.Child(Xdr, "style").Exists;
            if (!unresolved && !implicitFill) {
                return true;
            }

            unsupportedReason = properties.Child(A, "solidFill").Exists || ExcelDrawingShapeReader.GetStyleColor(properties, "fillRef").Exists
                ? "shape fill color could not be resolved by the dependency-free exporter"
                : "shape fill is not a supported solid RGB fill";
            return false;
        }

        private static bool HasFillChoice(OfficeXmlNode properties) {
            foreach (OfficeXmlNode child in properties.Children()) {
                if (child.NamespaceId == A && child.LocalName.EndsWith("Fill", StringComparison.Ordinal)) return true;
            }
            return false;
        }

        private static bool TryGetStroke(
            OfficeXmlNode properties,
            ExcelPartRef workbookPart,
            out string? strokeColorArgb,
            out double strokeWidth,
            out OfficeStrokeDashStyle strokeDashStyle,
            out OfficeStrokeLineCap? strokeLineCap,
            out OfficeStrokeLineJoin? strokeLineJoin,
            out string? unsupportedReason) {
            ExcelDrawingOutline outline = ExcelDrawingShapeReader.ReadOutline(properties, workbookPart);
            strokeColorArgb = outline.Color?.ToArgbHex();
            strokeWidth = 1D;
            strokeDashStyle = OfficeStrokeDashStyle.Solid;
            strokeLineCap = null;
            strokeLineJoin = null;
            unsupportedReason = null;
            if (outline.Kind == ExcelDrawingPaintKind.None) {
                strokeWidth = 0D;
                return true;
            }

            if (outline.Kind == ExcelDrawingPaintKind.Unsupported) {
                unsupportedReason = outline.FromStyle || properties.Child(A, "ln").Child(A, "solidFill").Exists
                    ? "shape outline color could not be resolved by the dependency-free exporter"
                    : "shape outline is not a supported solid RGB line";
                return false;
            }

            if ((outline.WidthEmu ?? ExcelDrawingShapeReader.GetStyleLine(properties, workbookPart).Int64Attribute("w")) is long width) {
                strokeWidth = ExcelImageExportLimits.ClampStrokeWidth(Math.Max(1D, width / EmusPerPixel));
            }

            strokeDashStyle = outline.DashStyle;
            strokeLineCap = outline.LineCap;
            strokeLineJoin = outline.LineJoin;
            return true;
        }

        private static bool TryCreateGlow(OfficeXmlNode glow, ExcelPartRef workbookPart, out OfficeGlow? officeGlow) {
            officeGlow = null;
            if (glow.IsNone) {
                return false;
            }

            double radius = ParseEmuPixels(glow.Int64Attribute("rad"));
            if (radius <= 0D || !TryResolveEffectColor(glow, workbookPart, out OfficeColor color, out double opacity)) {
                return false;
            }

            officeGlow = new OfficeGlow(color, opacity, radius);
            return true;
        }

        private static bool TryCreateShadow(OfficeXmlNode shadow, ExcelPartRef workbookPart, out OfficeShadow? officeShadow) {
            officeShadow = null;
            if (shadow.IsNone) {
                return false;
            }

            double distance = ParseEmuPixels(shadow.Int64Attribute("dist"));
            double blurRadius = ParseEmuPixels(shadow.Int64Attribute("blurRad"));
            if ((distance <= 0D && blurRadius <= 0D) || !TryResolveEffectColor(shadow, workbookPart, out OfficeColor color, out double opacity)) {
                return false;
            }

            double angleDegrees = (shadow.Int32Attribute("dir") ?? 0) / 60000D;
            double radians = angleDegrees * Math.PI / 180D;
            double offsetX = Math.Cos(radians) * distance;
            double offsetY = Math.Sin(radians) * distance;
            officeShadow = new OfficeShadow(color, opacity, offsetX, offsetY, blurRadius);
            return true;
        }

        private static bool TryResolveEffectColor(OfficeXmlNode owner, ExcelPartRef workbookPart, out OfficeColor color, out double opacity) {
            color = default;
            opacity = 0D;
            OfficeXmlNode colorElement = owner.Child(A, "srgbClr");
            if (colorElement.IsNone) colorElement = owner.Child(A, "schemeClr");
            if (colorElement.IsNone) colorElement = owner.Child(A, "sysClr");
            if (colorElement.IsNone) {
                return false;
            }

            string? argb = ExcelDrawingShapeReader.ResolveColor(colorElement, workbookPart)?.ToArgbHex();
            if (!TryParseArgb(argb, out byte alpha, out byte red, out byte green, out byte blue) || alpha == 0) {
                return false;
            }

            color = OfficeColor.FromRgb(red, green, blue);
            opacity = alpha / 255D;
            return true;
        }

        private static bool TryParseArgb(string? argb, out byte alpha, out byte red, out byte green, out byte blue) {
            alpha = red = green = blue = 0;
            if (string.IsNullOrWhiteSpace(argb)) {
                return false;
            }

            string value = argb!.Trim().TrimStart('#');
            if (value.Length != 8) {
                return false;
            }

            return byte.TryParse(value.Substring(0, 2), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out alpha) &&
                byte.TryParse(value.Substring(2, 2), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out red) &&
                byte.TryParse(value.Substring(4, 2), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out green) &&
                byte.TryParse(value.Substring(6, 2), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out blue);
        }

        private static OfficeXmlNode FirstContentDescendant(OfficeXmlNode element, int namespaceId, string localName) {
            List<OfficeXmlNode> found = element.ContentDescendants(namespaceId, localName);
            return found.Count == 0 ? default : found[0];
        }

        private static bool TryGetRotationDegrees(OfficeXmlNode transform, out double rotationDegrees) {
            rotationDegrees = 0D;
            if (transform.IsNone) {
                return false;
            }

            if (!int.TryParse(GetRawAttribute(transform, "rot"), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int rotation)) {
                return false;
            }

            rotationDegrees = rotation / 60000D;
            return true;
        }

        private static bool IsUnsupportedDrawingElement(OfficeXmlNode element) {
            if (element.NamespaceId != Xdr) {
                return false;
            }

            switch (element.LocalName) {
                case "cxnSp":
                case "grpSp":
                    return true;
                case "graphicFrame":
                    return element.ContentDescendants(OfficeXmlNamespaces.Chart, "chart").Count == 0;
                default:
                    return false;
            }
        }

        private static string GetDrawingName(OfficeXmlNode element, string fallback) =>
            FirstContentDescendant(element, Xdr, "cNvPr").Attribute("name") ?? fallback;

        private static string GetDrawingElementDisplayName(OfficeXmlNode element) {
            switch (element.LocalName) {
                case "sp":
                    return "shape";
                case "cxnSp":
                    return "connector";
                case "grpSp":
                    return "group shape";
                case "graphicFrame":
                    return "graphic frame";
                default:
                    return element.LocalName;
            }
        }

        private static string? GetRawAttribute(OfficeXmlNode element, string localName) {
            if (element.IsNone) {
                return null;
            }

            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (string.Equals(attribute.LocalName, localName, StringComparison.Ordinal)) {
                    return attribute.Value;
                }
            }

            return null;
        }

        internal static bool IsHiddenDrawing(OfficeXmlNode element) {
            string? properties = element.LocalName switch {
                "grpSp" => "nvGrpSpPr",
                "pic" => "nvPicPr",
                "sp" => "nvSpPr",
                "cxnSp" => "nvCxnSpPr",
                "graphicFrame" => "nvGraphicFramePr",
                _ => null
            };
            return properties != null && ReadBooleanAttribute(element.Child(Xdr, properties).Child(Xdr, "cNvPr"), "hidden");
        }

        private static bool ReadBooleanAttribute(OfficeXmlNode element, string localName) {
            string? value = GetRawAttribute(element, localName);
            return string.Equals(value, "1", StringComparison.Ordinal) ||
                string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(value, "on", StringComparison.OrdinalIgnoreCase);
        }


        private static int ParseOneBasedMarker(string? value, int maximum) =>
            int.TryParse(value, out int zeroBased) && zeroBased >= 0 && zeroBased < maximum ? zeroBased + 1 : 0;

        private static int? ParseOneBasedMarkerOrNull(string? value, int maximum) {
            int parsed = ParseOneBasedMarker(value, maximum);
            return parsed > 0 ? parsed : null;
        }

        private static int ParseOffsetPixels(string? value) =>
            long.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long emus)
                ? ExcelImageExportLimits.OffsetPixels(OfficeLength.Emus(emus)) : 0;

        private static int ParseEmuPixels(long? value) =>
            value.HasValue ? ConvertEmuToPixels(value.Value) : 0;

        private static int ParseEmuPixels(string? value, long defaultValue) =>
            long.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long emus)
                ? ConvertEmuToPixels(emus)
                : ConvertEmuToPixels(defaultValue);

        private static int ConvertEmuToPixels(long emus) {
            double pixels = Math.Round(emus / EmusPerPixel);
            if (pixels <= 0D) {
                return 0;
            }

            return pixels >= int.MaxValue ? int.MaxValue : (int)pixels;
        }

        private readonly struct AnchorPosition {
            internal AnchorPosition(
                int row,
                int column,
                int offsetXPixels,
                int offsetYPixels,
                int widthPixels,
                int heightPixels,
                int? toColumn,
                int? toRow,
                int toOffsetXPixels,
                int toOffsetYPixels, (int X, int Y)? absolute = null) {
                Absolute = absolute;
                Row = row;
                Column = column;
                OffsetXPixels = offsetXPixels;
                OffsetYPixels = offsetYPixels;
                WidthPixels = widthPixels;
                HeightPixels = heightPixels;
                ToColumn = toColumn;
                ToRow = toRow;
                ToOffsetXPixels = toOffsetXPixels;
                ToOffsetYPixels = toOffsetYPixels;
            }

            internal (int X, int Y)? Absolute { get; }

            internal int Row { get; }

            internal int Column { get; }

            internal int OffsetXPixels { get; }

            internal int OffsetYPixels { get; }

            internal int WidthPixels { get; }

            internal int HeightPixels { get; }

            internal int? ToColumn { get; }

            internal int? ToRow { get; }

            internal int ToOffsetXPixels { get; }

            internal int ToOffsetYPixels { get; }
        }

        private readonly struct DrawingTextStyle {
            internal DrawingTextStyle(string? colorArgb, string? fontFamily, double? fontSize, OfficeFontStyle fontStyle) {
                ColorArgb = colorArgb;
                FontFamily = fontFamily;
                FontSize = fontSize;
                FontStyle = fontStyle;
            }

            internal static DrawingTextStyle Default => new DrawingTextStyle(null, null, null, OfficeFontStyle.Regular);

            internal string? ColorArgb { get; }

            internal string? FontFamily { get; }

            internal double? FontSize { get; }

            internal OfficeFontStyle FontStyle { get; }
        }

        private readonly struct DrawingTextInsets {
            internal static DrawingTextInsets None { get; } = new DrawingTextInsets(0D, 0D, 0D, 0D);

            internal DrawingTextInsets(double left, double top, double right, double bottom) {
                Left = left;
                Top = top;
                Right = right;
                Bottom = bottom;
            }

            internal double Left { get; }

            internal double Top { get; }

            internal double Right { get; }

            internal double Bottom { get; }
        }
    }

    /// <summary>
    /// Where a group shows the frame of a chart: the cell and offset it starts at, and its size, in pixels. Where one cell anchors
    /// the group, also that cell and the distance of the frame from the corner of the group.
    /// </summary>
    internal readonly record struct ExcelGroupedFramePlace(int Row, int Column, int OffsetX, int OffsetY, int Width, int Height,
        (int X, int Y)? Absolute, bool IsHidden, (int Row, int Column, int OffsetX, int OffsetY, double X, double Y)? GroupAnchor);

    internal sealed class ExcelWorksheetDrawingObjectInfo {
        internal ExcelWorksheetDrawingObjectInfo(
            string name,
            string kind,
            int order,
            int row,
            int column,
            int offsetXPixels,
            int offsetYPixels,
            int widthPixels,
            int heightPixels,
            int? toColumn,
            int? toRow,
            int toOffsetXPixels,
            int toOffsetYPixels,
            string shapePresetName,
            OfficeShapeKind? shapeKind,
            bool horizontalFlip,
            bool verticalFlip,
            double rotationDegrees,
            string? fillColorArgb,
            string? strokeColorArgb,
            double strokeWidth,
            OfficeStrokeDashStyle strokeDashStyle,
            OfficeStrokeLineCap? strokeLineCap,
            OfficeStrokeLineJoin? strokeLineJoin,
            string text,
            OfficeAlignment textAlignment,
            OfficeTextVerticalAlignment textVerticalAlignment,
            string? textColorArgb,
            string? textFontFamily,
            double? textFontSize,
            OfficeFontStyle textFontStyle,
            bool textWrap,
            bool textShrinkToFit,
            bool textResizeShapeToFit,
            ExcelDrawingTextOrientation textOrientation,
            double textInsetLeft,
            double textInsetTop,
            double textInsetRight,
            double textInsetBottom,
            OfficeGlow? glow,
            OfficeShadow? shadow,
            string? unsupportedReason) {
            Name = name ?? string.Empty;
            Kind = kind ?? string.Empty;
            Order = order;
            Row = row;
            Column = column;
            OffsetXPixels = offsetXPixels;
            OffsetYPixels = offsetYPixels;
            WidthPixels = widthPixels;
            HeightPixels = heightPixels;
            ToColumn = toColumn;
            ToRow = toRow;
            ToOffsetXPixels = toOffsetXPixels;
            ToOffsetYPixels = toOffsetYPixels;
            ShapePresetName = shapePresetName ?? string.Empty;
            ShapeKind = shapeKind;
            HorizontalFlip = horizontalFlip;
            VerticalFlip = verticalFlip;
            RotationDegrees = rotationDegrees;
            FillColorArgb = fillColorArgb;
            StrokeColorArgb = strokeColorArgb;
            StrokeWidth = strokeWidth;
            StrokeDashStyle = strokeDashStyle;
            StrokeLineCap = strokeLineCap;
            StrokeLineJoin = strokeLineJoin;
            Text = text ?? string.Empty;
            TextAlignment = textAlignment;
            TextVerticalAlignment = textVerticalAlignment;
            TextColorArgb = textColorArgb;
            TextFontFamily = textFontFamily;
            TextFontSize = textFontSize;
            TextFontStyle = textFontStyle;
            TextWrap = textWrap;
            TextShrinkToFit = textShrinkToFit;
            TextResizeShapeToFit = textResizeShapeToFit;
            TextOrientation = textOrientation;
            TextInsetLeft = textInsetLeft;
            TextInsetTop = textInsetTop;
            TextInsetRight = textInsetRight;
            TextInsetBottom = textInsetBottom;
            Glow = glow;
            Shadow = shadow;
            UnsupportedReason = unsupportedReason;
        }

        internal string Name { get; }

        internal string Kind { get; }
        /// <summary>The markup of this drawing.</summary>
        internal OfficeXmlNode Source { get; set; }

        internal bool IncludedIn(ExcelImageExportOptions options) =>
            options.Includes(Kind == "pic" ? ExcelImageExportContent.Images : ExcelImageExportContent.DrawingObjects);

        internal (int X, int Y)? Absolute { get; set; }

        /// <summary>The cell the drawing starts in when it lies in hidden rows or columns alone, which no output shows it in.</summary>
        internal (int Row, int Column)? HiddenAt { get; set; }

        /// <summary>The cell anchor of a drawing turned a quarter, which surrounds its turned outline rather than its frame.</summary>
        internal (int Row, int Column, int OffsetX, int OffsetY, int Width, int Height, int? ToColumn, int? ToRow, int ToOffsetX, int ToOffsetY)? CellOutline { get; set; }

        internal int Order { get; }

        internal int Row { get; set; }

        internal int Column { get; set; }

        internal int OffsetXPixels { get; private set; }

        internal int OffsetYPixels { get; private set; }

        internal int WidthPixels { get; private set; }

        internal int HeightPixels { get; private set; }

        internal int? ToColumn { get; private set; }

        internal int? ToRow { get; private set; }

        internal int ToOffsetXPixels { get; private set; }

        internal int ToOffsetYPixels { get; private set; }

        /// <summary>Takes the place of the same drawing read over other row heights.</summary>
        internal void MoveTo(ExcelWorksheetDrawingObjectInfo place) {
            (Row, Column, OffsetXPixels, OffsetYPixels, WidthPixels, HeightPixels) =
                (place.Row, place.Column, place.OffsetXPixels, place.OffsetYPixels, place.WidthPixels, place.HeightPixels);
            (ToRow, ToColumn, ToOffsetXPixels, ToOffsetYPixels) = (place.ToRow, place.ToColumn, place.ToOffsetXPixels, place.ToOffsetYPixels);
            (CellOutline, GroupFrame, GroupAnchor) = (place.CellOutline, place.GroupFrame, place.GroupAnchor);
        }

        /// <summary>The frame of a grouped drawing on the sheet before it is turned, in pixels and not rounded.</summary>
        internal (double X, double Y, double Width, double Height)? GroupFrame { get; set; }

        /// <summary>
        /// The cell and offsets of a group that has one cell for an anchor, and the place of this member from there, in pixels.
        /// Excel prints such a group in its own size, where all others are printed as large as the cells under them.
        /// </summary>
        internal (int Row, int Column, int OffsetX, int OffsetY, double X, double Y)? GroupAnchor { get; set; }

        /// <summary>Whether the drawing ends in a cell as well, also when it only moves with its cells.</summary>
        internal bool HasTwoCellAnchor { get; set; }

        /// <summary>The place among the members of the outermost group, counted from one, or zero outside a group.</summary>
        internal int GroupMember { get; set; }

        /// <summary>The shapes of a SmartArt diagram, which this drawing is the frame of.</summary>
        internal ExcelSmartArtDiagram? SmartArt { get; private set; }

        /// <summary>Makes an unsupported frame drawable as the shapes of its diagram.</summary>
        internal void ShowSmartArt(ExcelSmartArtDiagram diagram) {
            SmartArt = diagram;
            ShapeKind = OfficeShapeKind.Rectangle;
            Text = diagram.Text;
        }

        /// <summary>The fonts the text of the drawing names.</summary>
        internal IEnumerable<string?> FontFamilies => SmartArt == null ? new[] { TextFontFamily }
            : SmartArt.Shapes.SelectMany(static shape => shape.Paragraphs).SelectMany(static paragraph => paragraph.FontFamilies).Distinct();

        internal string ShapePresetName { get; }

        internal OfficeShapeKind? ShapeKind { get; set; }

        internal bool HorizontalFlip { get; }

        internal bool VerticalFlip { get; }

        internal double RotationDegrees { get; }

        internal string? FillColorArgb { get; set; }

        internal string? StrokeColorArgb { get; set; }

        internal double StrokeWidth { get; set; }

        internal OfficeStrokeDashStyle StrokeDashStyle { get; }

        internal OfficeStrokeLineCap? StrokeLineCap { get; }

        internal OfficeStrokeLineJoin? StrokeLineJoin { get; }

        internal string Text { get; private set; }

        internal OfficeAlignment TextAlignment { get; }

        internal OfficeTextVerticalAlignment TextVerticalAlignment { get; }

        internal string? TextColorArgb { get; }

        internal string? TextFontFamily { get; }

        internal double? TextFontSize { get; }

        internal OfficeFontStyle TextFontStyle { get; }

        internal bool TextWrap { get; }

        internal bool TextShrinkToFit { get; }

        internal bool TextResizeShapeToFit { get; }

        internal ExcelDrawingTextOrientation TextOrientation { get; }

        internal double TextInsetLeft { get; }

        internal double TextInsetTop { get; }

        internal double TextInsetRight { get; }

        internal double TextInsetBottom { get; }

        internal OfficeGlow? Glow { get; }

        internal OfficeShadow? Shadow { get; }

        internal string? UnsupportedReason { get; set; }

        internal OfficeShapeFill? Paint { get; set; }

        internal (ExcelPartRef Image, bool Tile, double? Opacity)? PictureSource { get; set; }

        internal delegate bool PicturePreparation(byte[] bytes, CancellationToken token, out byte[] prepared,
            out OfficeImageInfo? info, out string? reason);

        // Only retained pictures count against the shared budget. Let the destination
        // validate or normalize a picture before we commit its bytes to the scene.
        internal bool TryLoadPicture(ExcelSourceImageBudget budget, CancellationToken token, out string? reason,
            PicturePreparation? prepare = null) {
            reason = null;
            if (SmartArt is { } diagram) {
                // A picture that cannot be read leaves out its own shape and not the whole diagram.
                var shapes = new List<ExcelSmartArtDiagram.Shape>(diagram.Shapes.Count);
                var omissions = new List<string>(diagram.Omissions);
                foreach (ExcelSmartArtDiagram.Shape shape in diagram.Shapes) {
                    if (shape.Info.TryLoadPicture(budget, token, out string? failure, prepare)) {
                        shapes.Add(shape);
                        continue;
                    }
                    reason = failure ?? "its picture could not be read within the remaining source-image budget";
                    omissions.Add(shape.Info.Name + ": " + reason);
                }
                if (shapes.Count == 0) return false;
                if (shapes.Count < diagram.Shapes.Count) ShowSmartArt(new ExcelSmartArtDiagram(diagram.Width, diagram.Height, shapes, omissions));
                reason = null;
                return true;
            }
            if (PictureSource is not { } source || Paint != null) return true;
            token.ThrowIfCancellationRequested();
            using Stream stream = source.Image.OpenRead();
            if (!ExcelImageExportLimits.TryReadSourceImageBytes(stream, budget.RemainingBytes, out byte[] bytes)
                || bytes.Length == 0) return false;
            string type = source.Image.ContentType;
            long originalSize = bytes.LongLength;
            if (source.Tile) {
                // Both renderers repeat decoded tiles into a new PNG.
                var limits = new OfficeRasterDecodeOptions();
                if (!OfficeRasterImageDecoder.TryDecode(bytes, out _, limits, token)) {
                    if (!TryRasterizeSvgTile(bytes, limits.MaxDecodedPixels, token, out var png)) {
                        reason = "the picture tile could not be decoded";
                        return false;
                    }
                    bytes = png;
                    type = "image/png";
                }
            } else if (prepare != null) {
                if (!prepare(bytes, token, out var prepared, out var info, out reason)) return false;
                bytes = prepared;
                type = info?.ContentType ?? type;
            }
            long size = Math.Max(originalSize, bytes.LongLength);
            if (size > budget.RemainingBytes) return false;
            budget.Consume(size);
            Paint = OfficeShapeFill.PictureFromDocument(bytes, type, source.Tile, source.Opacity);
            return true;
        }

        // A direct SVG blip has no raster fallback. Render one tile at its
        // intrinsic size so the period is independent of the destination frame.
        private static bool TryRasterizeSvgTile(byte[] bytes, long maxPixels, CancellationToken token, out byte[] png) {
            png = Array.Empty<byte>();
            try {
                var options = new OfficeSvgDrawingReaderOptions { CancellationToken = token };
                if (!OfficeSvgDrawingReader.TryRead(bytes, options, out var drawing, out int unsupported) ||
                    drawing == null || unsupported != 0 || drawing.Width <= 0 || drawing.Height <= 0) return false;
                png = OfficeDrawingRasterRenderer.ToPng(drawing, new OfficeDrawingRasterRenderOptions {
                    CancellationToken = token, ThrowOnImageDecodeFailure = true, LimitRasterPaintWork = true,
                    MaxRasterPixels = Math.Min(maxPixels, 2048L * 2048)
                });
                return png.Length != 0;
            } catch (Exception ex) when (ex is NotSupportedException or InvalidOperationException or
                InvalidDataException or ArgumentException or OfficeLimitExceededException) {
                return false;
            }
        }

        internal OfficeLineMarkerKind StartArrow { get; set; }

        internal OfficeLineMarkerKind EndArrow { get; set; }

        internal bool IsRenderable => ShapeKind.HasValue && string.IsNullOrEmpty(UnsupportedReason);

        internal string? CellReference => Row > 0 && Column > 0 ? ExcelA1.CellReference(Row, Column) : null;
    }
}
