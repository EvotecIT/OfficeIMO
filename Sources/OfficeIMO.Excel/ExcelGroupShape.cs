using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A group (<c>xdr:grpSp</c>) on a worksheet drawing: shapes, pictures, connectors and nested groups that move and
    /// resize together.
    /// </summary>
    /// <remarks>
    /// The group maps its children's coordinates (<c>a:chOff</c> and <c>a:chExt</c>) onto its own frame, so moving or
    /// resizing the group moves and scales everything in it. The handle stays usable after saving while the group
    /// belongs to the workbook.
    /// </remarks>
    public sealed class ExcelGroupShape : ExcelDrawingObject {
        private readonly ExcelDrawingHandle _drawingHandle;

        internal ExcelGroupShape(OfficeXmlNode group, ExcelPartRef drawingsPart, ExcelSheet sheet) {
            _drawingHandle = new ExcelDrawingHandle(group, drawingsPart, sheet);
        }

        internal override ExcelDrawingHandle DrawingHandle => _drawingHandle;
        private ExcelSheet Sheet => _drawingHandle.Sheet;
        private OfficeXmlNode Node => _drawingHandle.Element;
        private ExcelPartRef DrawingsPart => _drawingHandle.Part;
        private OfficeXmlNode AnchorNode => ExcelDrawingAnchorGeometry.FindAnchor(Node);
        private OfficeXmlNode DrawingProperties => Node.Child(Xdr, "nvGrpSpPr").Child(Xdr, "cNvPr");
        private OfficeXmlNode Transform => Node.Child(Xdr, "grpSpPr").Child(A, "xfrm");

        /// <inheritdoc />
        public override string Name {
            get => Read(() => DrawingProperties.Attribute("name") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("name", value ?? string.Empty));
        }

        /// <summary>Gets or sets the alternative text description.</summary>
        public string Description {
            get => Read(() => DrawingProperties.Attribute("descr") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("descr", string.IsNullOrEmpty(value) ? null : value));
        }

        /// <summary>
        /// Gets the drawings directly in the group, in drawing order: <see cref="ExcelShape"/>, <see cref="ExcelImage"/>,
        /// <see cref="ExcelConnector"/> and nested <see cref="ExcelGroupShape"/>. Charts and other content are not listed.
        /// </summary>
        public IReadOnlyList<ExcelDrawingObject> Children => Read(() => {
            var children = new List<ExcelDrawingObject>();
            foreach (OfficeXmlNode child in Node.Children()) {
                if (Create(child, DrawingsPart, Sheet) is ExcelDrawingObject drawing) children.Add(drawing);
            }
            return (IReadOnlyList<ExcelDrawingObject>)children;
        });

        /// <summary>Gets the one-based row of the anchor's starting cell; for an absolute anchor, 1. Nested groups read their outermost group's.</summary>
        public int RowIndex => Read(() => ExcelDrawingAnchorGeometry.FromRow(AnchorNode) + 1);

        /// <summary>Gets the one-based column of the anchor's starting cell; for an absolute anchor, 1. Nested groups read their outermost group's.</summary>
        public int ColumnIndex => Read(() => ExcelDrawingAnchorGeometry.FromColumn(AnchorNode) + 1);

        /// <summary>Gets the horizontal offset from the starting cell.</summary>
        public OfficeLength OffsetX => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromColumnOffset(AnchorNode)));

        /// <summary>Gets the vertical offset from the starting cell.</summary>
        public OfficeLength OffsetY => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromRowOffset(AnchorNode)));

        /// <summary>Gets the group's width; a nested group's comes from its frame.</summary>
        public OfficeLength Width => Read(() => OfficeLength.Emus(IsTopLevel
            ? ExcelDrawingAnchorGeometry.GetExtentCx(AnchorNode, Transform, DrawingsPart)
            : Transform.Child(A, "ext").Int64Attribute("cx") ?? 0L));

        /// <summary>Gets the group's height; a nested group's comes from its frame.</summary>
        public OfficeLength Height => Read(() => OfficeLength.Emus(IsTopLevel
            ? ExcelDrawingAnchorGeometry.GetExtentCy(AnchorNode, Transform, DrawingsPart)
            : Transform.Child(A, "ext").Int64Attribute("cy") ?? 0L));

        private bool IsTopLevel => Node.Parent == AnchorNode;

        /// <summary>Moves the group and everything in it to a new starting cell, keeping its size.</summary>
        /// <param name="row">The one-based target row.</param>
        /// <param name="column">The one-based target column.</param>
        /// <param name="offsetX">Horizontal offset from the cell edge.</param>
        /// <param name="offsetY">Vertical offset from the cell edge.</param>
        /// <returns>The same group.</returns>
        /// <exception cref="NotSupportedException">The group has an absolute anchor.</exception>
        /// <exception cref="InvalidOperationException">The group is nested in another group.</exception>
        public ExcelGroupShape MoveTo(int row, int column, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            Write(() => {
                RequireUngrouped(Node, "move");
                ExcelDrawingAnchorGeometry.MoveTo(AnchorNode, Transform, DrawingsPart, row, column, offsetX, offsetY);
                SyncFrameWithAnchor();
            });
            return this;
        }

        /// <summary>Resizes the group; everything in it scales with it. A two-cell anchor moves its ending marker.</summary>
        /// <param name="width">The new width.</param>
        /// <param name="height">The new height.</param>
        /// <returns>The same group.</returns>
        /// <exception cref="InvalidOperationException">The group is nested in another group.</exception>
        public ExcelGroupShape SetSize(OfficeLength width, OfficeLength height) {
            if (width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width));
            if (height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height));
            Write(() => {
                RequireUngrouped(Node, "resize");
                ExcelDrawingAnchorGeometry.SetSize(AnchorNode, Transform, DrawingsPart, width, height);
                SyncFrameWithAnchor();
            });
            return this;
        }

        /// <summary>
        /// Takes the drawings out of the group and anchors each on the worksheet where the group showed it, in the
        /// group's place in the drawing order. The group handle cannot be used afterwards.
        /// </summary>
        /// <returns>The drawings that were in the group.</returns>
        /// <exception cref="InvalidOperationException">The group is nested in another group.</exception>
        public IReadOnlyList<ExcelDrawingObject> Ungroup() {
            IReadOnlyList<ExcelDrawingObject>? result = null;
            Write(() => {
                RequireUngrouped(Node, "ungroup");
                result = Sheet.UngroupDrawing(Node, DrawingsPart);
            });
            return result!;
        }

        /// <inheritdoc />
        public override void Remove() => Sheet.RemoveDrawingContent(() => (Node, DrawingsPart));

        // The group's frame follows its anchor, so its children stay mapped through the unchanged child space.
        private void SyncFrameWithAnchor() {
            ExcelWorksheetGeometryIndex geometry = DrawingsPart.ParentWorksheet.CreateWorksheetGeometry();
            var bounds = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(AnchorNode, Transform, DrawingsPart, geometry);
            ExcelDrawingAnchorGeometry.SetFrame(Transform, bounds.X, bounds.Y, bounds.Width, bounds.Height);
        }

        private T Read<T>(Func<T> read) => Locking.ExecuteRead(Sheet.Document.EnsureLock(), read);

        private void Write(Action write) {
            Locking.ExecuteWrite(Sheet.Document.EnsureLock(), () => {
                if (ExcelPartRef.IsReadOnlyPackage(Sheet.Document)) {
                    throw new InvalidOperationException("Groups cannot be changed in a read-only workbook.");
                }
                // Ungrouping detaches this group, so keep its part before the change.
                ExcelPartRef drawingsPart = DrawingsPart;
                write();
                drawingsPart.SaveRoot();
                Sheet.MarkRequiresSavePreparation();
                Sheet.Document.MarkPackageDirty();
            });
        }
    }
}
