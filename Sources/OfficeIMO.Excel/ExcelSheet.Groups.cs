using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Enumerates the groups anchored directly in the worksheet drawing layer.</summary>
        /// <remarks>Nested groups are listed by their parent's <see cref="ExcelGroupShape.Children"/>.</remarks>
        public IReadOnlyList<ExcelGroupShape> Groups => TopLevelDrawings<ExcelGroupShape>("grpSp");

        /// <summary>Returns a group by drawing name, ignoring case, or null when there is none.</summary>
        public ExcelGroupShape? GetGroup(string name) {
            if (string.IsNullOrWhiteSpace(name)) return null;
            return Groups.FirstOrDefault(group => string.Equals(group.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Groups shapes, pictures, connectors or groups on this worksheet so they move and resize together. Each keeps
        /// its place on the sheet; the group is anchored over all of them where the first of them was in the drawing
        /// order.
        /// </summary>
        /// <param name="drawings">Two or more drawings anchored directly on this worksheet.</param>
        /// <param name="name">The group's name in Excel's selection pane; defaults to "Group n".</param>
        /// <returns>The new group.</returns>
        public ExcelGroupShape GroupShapes(IEnumerable<ExcelDrawingObject> drawings, string? name = null) {
            if (drawings == null) throw new ArgumentNullException(nameof(drawings));
            List<ExcelDrawingObject> members = drawings.ToList();
            if (members.Count < 2) throw new ArgumentException("A group needs at least two drawings.", nameof(drawings));
            ExcelGroupShape? result = null;
            WriteLock(() => {
                ExcelPartRef drawingPart = ExcelPartRef.WorksheetForMetadata(this).Drawings;
                var nodes = new List<OfficeXmlNode>();
                foreach (ExcelDrawingObject member in members) {
                    if (member == null) throw new ArgumentException("The drawings cannot contain null entries.", nameof(drawings));
                    ExcelDrawingHandle handle = member.DrawingHandle;
                    if (!ReferenceEquals(handle.Sheet, this)) throw new ArgumentException("Every drawing must belong to this worksheet.", nameof(drawings));
                    OfficeXmlNode node = handle.Element;
                    if (node.Parent != ExcelDrawingAnchorGeometry.FindAnchor(node)) {
                        throw new ArgumentException("'" + member.Name + "' is already in a group.", nameof(drawings));
                    }
                    if (nodes.Contains(node)) throw new ArgumentException("'" + member.Name + "' is listed twice.", nameof(drawings));
                    nodes.Add(node);
                }

                // Keep the members' drawing order; the group takes the place of the first of them.
                OfficeXmlNode root = drawingPart.Root;
                var anchors = root.Children().ToList();
                nodes.Sort((left, right) => anchors.IndexOf(left.Parent).CompareTo(anchors.IndexOf(right.Parent)));
                ExcelWorksheetGeometryIndex geometry = drawingPart.ParentWorksheet.CreateWorksheetGeometry();
                var frames = new List<(long X, long Y, long Width, long Height)>();
                long left = long.MaxValue, top = long.MaxValue, right = long.MinValue, bottom = long.MinValue;
                foreach (OfficeXmlNode node in nodes) {
                    // Frames come from the anchors: a top-level drawing's stored frame is not reliable (producers may
                    // leave it at the origin), and anchors are what Excel places a drawing by.
                    OfficeXmlNode transform = RequireTransform(node);
                    var box = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(node.Parent, transform, drawingPart, geometry);
                    frames.Add(ExcelDrawingAnchorGeometry.SwapForQuarterTurn(box, transform));
                    left = Math.Min(left, box.X);
                    top = Math.Min(top, box.Y);
                    right = Math.Max(right, box.X + box.Width);
                    bottom = Math.Max(bottom, box.Y + box.Height);
                }

                uint id = NextDrawingId(drawingPart);
                string groupName = string.IsNullOrWhiteSpace(name) ? "Group " + id.ToString(System.Globalization.CultureInfo.InvariantCulture) : name!.Trim();
                OfficeXmlNode group = root.New(Xdr, "grpSp");
                OfficeXmlNode nonVisual = group.New(Xdr, "nvGrpSpPr");
                OfficeXmlNode properties = group.New(Xdr, "grpSpPr");
                OfficeXmlNode frame = properties.New(A, "xfrm");
                long width = right - left, height = bottom - top;
                group.With(
                    nonVisual.With(nonVisual.New(Xdr, "cNvPr").Attr("id", id).Attr("name", groupName), nonVisual.New(Xdr, "cNvGrpSpPr")),
                    properties.With(frame.With(
                        frame.New(A, "off").Attr("x", left).Attr("y", top),
                        frame.New(A, "ext").Attr("cx", width).Attr("cy", height),
                        frame.New(A, "chOff").Attr("x", left).Attr("y", top),
                        frame.New(A, "chExt").Attr("cx", width).Attr("cy", height))));

                // Cell anchors unite exactly; other anchors are placed over the members' combined frame.
                DrawingAnchorSpec spec = TryUniteCellAnchors(nodes.Select(node => node.Parent), width, height, out DrawingAnchorSpec united)
                    ? united
                    : AnchorOverBounds(geometry, left, top, width, height, ExcelDrawingPlacement.MoveAndSize);
                OfficeXmlNode firstAnchor = nodes[0].Parent;
                for (int index = 0; index < nodes.Count; index++) {
                    OfficeXmlNode node = nodes[index];
                    OfficeXmlNode anchor = node.Parent;
                    (long x, long y, long cx, long cy) = frames[index];
                    ExcelDrawingAnchorGeometry.SetFrame(RequireTransform(node), x, y, cx, cy);
                    node.Remove();
                    group.Append(node);
                    if (anchor != firstAnchor) anchor.Remove();
                }

                group = AppendAnchoredDrawing(drawingPart, spec, group, firstAnchor);
                firstAnchor.Remove();
                drawingPart.SaveRoot();
                result = new ExcelGroupShape(group, drawingPart, this);
            });
            return result!;
        }

        /// <summary>
        /// Anchors each drawing of a top-level group where the group shows it, in the group's place, and removes the
        /// group. The caller holds the write lock.
        /// </summary>
        internal IReadOnlyList<ExcelDrawingObject> UngroupDrawing(OfficeXmlNode group, ExcelPartRef drawingPart) {
            OfficeXmlNode anchor = group.Parent;
            OfficeXmlNode groupFrame = group.Child(Xdr, "grpSpPr").Child(A, "xfrm");
            ExcelWorksheetGeometryIndex geometry = drawingPart.ParentWorksheet.CreateWorksheetGeometry();
            var bounds = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(anchor, groupFrame, drawingPart, geometry);
            OfficeXmlNode childOffset = groupFrame.Child(A, "chOff");
            OfficeXmlNode childExtents = groupFrame.Child(A, "chExt");
            long childX = childOffset.Int64Attribute("x") ?? 0L, childY = childOffset.Int64Attribute("y") ?? 0L;
            long childWidth = childExtents.Int64Attribute("cx") ?? 0L, childHeight = childExtents.Int64Attribute("cy") ?? 0L;
            double scaleX = childWidth > 0 ? bounds.Width / (double)childWidth : 1D;
            double scaleY = childHeight > 0 ? bounds.Height / (double)childHeight : 1D;

            // A rotated or flipped group turns its members as well; releasing them would need that transform composed
            // into each member, so refuse rather than change how they look.
            if ((groupFrame.Int64Attribute("rot") ?? 0L) % 21600000L != 0L || groupFrame.BooleanAttribute("flipH") == true || groupFrame.BooleanAttribute("flipV") == true) {
                throw new InvalidOperationException("The group is rotated or flipped; ungrouping it would change how its drawings look.");
            }

            // Charts (graphicFrame) and content parts can't be re-anchored on their own yet; refuse before moving anything
            // rather than lose them with the group's anchor.
            foreach (OfficeXmlNode child in group.Children()) {
                if (child.Is(Xdr, "nvGrpSpPr") || child.Is(Xdr, "grpSpPr") || IsUngroupableMember(child)) continue;
                throw new InvalidOperationException("The group holds a " + child.LocalName
                    + " that can't be ungrouped; only shapes, pictures, connectors and groups can be.");
            }

            var released = new List<ExcelDrawingObject>();
            foreach (OfficeXmlNode child in group.Children().ToList()) {
                if (!IsUngroupableMember(child)) continue;
                OfficeXmlNode transform = RequireTransform(child);
                OfficeXmlNode offset = transform.Child(A, "off");
                OfficeXmlNode extents = transform.Child(A, "ext");
                long x = bounds.X + (long)Math.Round(((offset.Int64Attribute("x") ?? 0L) - childX) * scaleX);
                long y = bounds.Y + (long)Math.Round(((offset.Int64Attribute("y") ?? 0L) - childY) * scaleY);
                long cx = (long)Math.Round((extents.Int64Attribute("cx") ?? 0L) * scaleX);
                long cy = (long)Math.Round((extents.Int64Attribute("cy") ?? 0L) * scaleY);
                ExcelDrawingAnchorGeometry.SetFrame(transform, x, y, cx, cy);
                var box = ExcelDrawingAnchorGeometry.SwapForQuarterTurn((x, y, cx, cy), transform);
                child.Remove();
                DrawingAnchorSpec spec = AnchorOverBounds(geometry, box.X, box.Y, box.Width, box.Height, ExcelDrawingPlacement.MoveAndSize);
                OfficeXmlNode placed = AppendAnchoredDrawing(drawingPart, spec, child, anchor);
                if (ExcelDrawingObject.Create(placed, drawingPart, this) is ExcelDrawingObject drawing) released.Add(drawing);
            }
            anchor.Remove();
            drawingPart.SaveRoot();
            return released;
        }

        private static bool IsUngroupableMember(OfficeXmlNode child) =>
            child.Is(Xdr, "sp") || child.Is(Xdr, "pic") || child.Is(Xdr, "cxnSp") || child.Is(Xdr, "grpSp");

        // The two-cell anchor that covers every member's two-cell anchor, or false when any member is anchored otherwise.
        private static bool TryUniteCellAnchors(IEnumerable<OfficeXmlNode> anchors, long width, long height, out DrawingAnchorSpec spec) {
            spec = default;
            (int Index, long Offset) fromColumn = (int.MaxValue, 0L), fromRow = (int.MaxValue, 0L);
            (int Index, long Offset) toColumn = (-1, 0L), toRow = (-1, 0L);
            foreach (OfficeXmlNode anchor in anchors) {
                if (!anchor.Is(Xdr, "twoCellAnchor")
                    || !ExcelDrawingAnchorGeometry.TryGetToColumn(anchor, out int endColumn)
                    || !ExcelDrawingAnchorGeometry.TryGetToRow(anchor, out int endRow)) {
                    return false;
                }
                fromColumn = Earlier(fromColumn, (ExcelDrawingAnchorGeometry.FromColumn(anchor), ExcelDrawingAnchorGeometry.FromColumnOffset(anchor)));
                fromRow = Earlier(fromRow, (ExcelDrawingAnchorGeometry.FromRow(anchor), ExcelDrawingAnchorGeometry.FromRowOffset(anchor)));
                toColumn = Later(toColumn, (endColumn, ExcelDrawingAnchorGeometry.ToColumnOffset(anchor)));
                toRow = Later(toRow, (endRow, ExcelDrawingAnchorGeometry.ToRowOffset(anchor)));
            }
            if (toColumn.Index < 0) return false;
            spec = DrawingAnchorSpec.Range(fromRow.Index + 1, fromColumn.Index + 1, toRow.Index, toColumn.Index, fromColumn.Offset, fromRow.Offset,
                toColumn.Offset, toRow.Offset, ExcelDrawingPlacement.MoveAndSize, width, height);
            return true;

            static (int, long) Earlier((int Index, long Offset) a, (int Index, long Offset) b) =>
                b.Index < a.Index || (b.Index == a.Index && b.Offset < a.Offset) ? b : a;
            static (int, long) Later((int Index, long Offset) a, (int Index, long Offset) b) =>
                b.Index > a.Index || (b.Index == a.Index && b.Offset > a.Offset) ? b : a;
        }

        private static OfficeXmlNode RequireTransform(OfficeXmlNode drawing) {
            if (drawing.Is(Xdr, "graphicFrame")) throw new NotSupportedException("Charts and other graphic frames cannot be grouped yet.");
            OfficeXmlNode properties = drawing.Child(Xdr, drawing.Is(Xdr, "grpSp") ? "grpSpPr" : "spPr");
            if (properties.IsNone) throw new InvalidOperationException("The drawing is missing its shape properties.");
            OfficeXmlNode transform = properties.Child(A, "xfrm");
            return transform.Exists ? transform : properties.InsertBefore(properties.CreateElement(A, "xfrm"), properties.FirstChild);
        }
    }
}
