using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A connector (<c>xdr:cxnSp</c>) on a worksheet drawing: a straight, elbow or curved line, optionally attached to
    /// connection sites of two shapes, with its line paint and arrowheads.
    /// </summary>
    /// <remarks>
    /// Excel keeps a connector's route as authored until a connected shape is moved in Excel. The handle stays usable
    /// after saving while the connector belongs to the workbook.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelConnector : ExcelDrawingObject {
        private readonly ExcelDrawingHandle _drawingHandle;

        internal ExcelConnector(OfficeXmlNode connector, ExcelPartRef drawingsPart, ExcelSheet sheet) {
            _drawingHandle = new ExcelDrawingHandle(connector, drawingsPart, sheet);
        }

        internal override ExcelDrawingHandle DrawingHandle => _drawingHandle;
        private ExcelSheet Sheet => _drawingHandle.Sheet;
        private OfficeXmlNode Node => _drawingHandle.Element;
        private ExcelPartRef DrawingsPart => _drawingHandle.Part;
        private OfficeXmlNode AnchorNode => ExcelDrawingAnchorGeometry.FindAnchor(Node);
        private OfficeXmlNode NonVisual => Node.Child(Xdr, "nvCxnSpPr");
        private OfficeXmlNode DrawingProperties => NonVisual.Child(Xdr, "cNvPr");
        private OfficeXmlNode Connections => NonVisual.Child(Xdr, "cNvCxnSpPr");
        private OfficeXmlNode Properties => Node.Child(Xdr, "spPr");
        private OfficeXmlNode Transform => Properties.Child(A, "xfrm");

        private ExcelPartRef WorkbookPart =>
            DrawingsPart.ParentWorksheet.ParentParts().FirstOrDefault(parent => parent.Kind == ExcelPartKind.Workbook);

        /// <inheritdoc />
        public override string Name {
            get => Read(() => DrawingProperties.Attribute("name") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("name", value ?? string.Empty));
        }

        /// <summary>Gets or sets the alternative text description.</summary>
        public string AltText {
            get => Read(() => DrawingProperties.Attribute("descr") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("descr", string.IsNullOrEmpty(value) ? null : value));
        }

        /// <summary>Gets the route, from the connector's preset geometry; a line or unknown geometry reads as straight.</summary>
        public OfficeConnectorKind Kind => Read(() => ExcelConnectorGeometry.KindOf(Properties.Child(A, "prstGeom").Attribute("prst")));

        /// <summary>Gets the preset geometry token as stored, such as <c>bentConnector3</c>.</summary>
        public string PresetName => Read(() => Properties.Child(A, "prstGeom").Attribute("prst") ?? string.Empty);

        /// <summary>
        /// Gets or sets the line color, resolved against the workbook theme when it comes from the connector style.
        /// Setting null removes the direct color, so the style's color applies.
        /// </summary>
        public OfficeColor? StrokeColor {
            get => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).Color);
            set => Write(() => {
                if (value.HasValue) {
                    ExcelDrawingShapeWriter.SetOutlineColor(RequireProperties(), value, Sheet.DrawingTheme);
                } else {
                    OfficeXmlNode outline = Properties.Child(A, "ln");
                    outline.RemoveChild(A, "solidFill");
                    outline.RemoveChild(A, "noFill");
                }
            });
        }

        /// <summary>Gets or sets the line width. Reads zero when the width is not authored and the style's applies.</summary>
        public OfficeLength StrokeWidth {
            get => Read(() => OfficeLength.Emus(ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).WidthEmu ?? 0L));
            set {
                long width = value.ToEmus();
                if (width <= 0 || width > 20116800) throw new ArgumentOutOfRangeException(nameof(value), "The line width must be above 0 and at most 1584 points.");
                Write(() => ExcelDrawingShapeWriter.SetOutlineWidth(RequireProperties(), width));
            }
        }

        /// <summary>Gets or sets the line dash pattern.</summary>
        public OfficeStrokeDashStyle StrokeDashStyle {
            get => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).DashStyle);
            set => Write(() => ExcelDrawingShapeWriter.SetOutlineDash(RequireProperties(), value));
        }

        /// <summary>Gets or sets the arrowhead at the start.</summary>
        public OfficeLineMarkerKind StartArrow {
            get => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).StartArrow);
            set => Write(() => ExcelDrawingShapeWriter.SetArrows(RequireProperties(), value, ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).EndArrow));
        }

        /// <summary>Gets or sets the arrowhead at the end.</summary>
        public OfficeLineMarkerKind EndArrow {
            get => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).EndArrow);
            set => Write(() => ExcelDrawingShapeWriter.SetArrows(RequireProperties(), ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).StartArrow, value));
        }

        /// <summary>Gets the drawing the start is attached to, or null when the start is free.</summary>
        public ExcelDrawingObject? StartShape => Read(() => FindConnected(Connections.Child(A, "stCxn")));

        /// <summary>Gets the connection site the start is attached to, numbered from zero, or null when the start is free.</summary>
        public int? StartSite => Read(() => Connections.Child(A, "stCxn").Int32Attribute("idx"));

        /// <summary>Gets the drawing the end is attached to, or null when the end is free.</summary>
        public ExcelDrawingObject? EndShape => Read(() => FindConnected(Connections.Child(A, "endCxn")));

        /// <summary>Gets the connection site the end is attached to, numbered from zero, or null when the end is free.</summary>
        public int? EndSite => Read(() => Connections.Child(A, "endCxn").Int32Attribute("idx"));

        /// <summary>Gets the one-based row of the anchor's starting cell; for an absolute anchor, 1.</summary>
        public int RowIndex => Read(() => ExcelDrawingAnchorGeometry.FromRow(AnchorNode) + 1);

        /// <summary>Gets the one-based column of the anchor's starting cell; for an absolute anchor, 1.</summary>
        public int ColumnIndex => Read(() => ExcelDrawingAnchorGeometry.FromColumn(AnchorNode) + 1);

        /// <summary>Gets the horizontal offset from the starting cell.</summary>
        public OfficeLength OffsetX => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromColumnOffset(AnchorNode)));

        /// <summary>Gets the vertical offset from the starting cell.</summary>
        public OfficeLength OffsetY => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromRowOffset(AnchorNode)));

        /// <summary>Gets the width of the box the connector spans; zero for a vertical line.</summary>
        public OfficeLength Width => Read(() => OfficeLength.Emus(ReadBox().Width));

        /// <summary>Gets the height of the box the connector spans; zero for a horizontal line.</summary>
        public OfficeLength Height => Read(() => OfficeLength.Emus(ReadBox().Height));

        /// <summary>
        /// Moves the connector to a new starting cell, keeping its route and size. A moved connector no longer touches the
        /// shapes it was attached to, so both ends are detached, as Excel does when a connector is dragged away.
        /// </summary>
        /// <param name="row">The one-based target row.</param>
        /// <param name="column">The one-based target column.</param>
        /// <param name="offsetX">Horizontal offset from the cell edge.</param>
        /// <param name="offsetY">Vertical offset from the cell edge.</param>
        /// <returns>The same connector.</returns>
        public ExcelConnector MoveTo(int row, int column, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            Write(() => {
                RequireUngrouped(Node, "move");
                OfficeXmlNode anchor = AnchorNode;
                ExcelWorksheetGeometryIndex geometry = DrawingsPart.ParentWorksheet.CreateWorksheetGeometry();
                (long x, long y, _, _) = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(anchor, Transform, DrawingsPart, geometry);
                if (anchor.Is(Xdr, "absoluteAnchor")) {
                    throw new NotSupportedException("Only connectors anchored to worksheet cells can be moved. Absolute anchors do not have a cell marker.");
                }
                ExcelDrawingAnchorGeometry.MoveTo(anchor, Transform, DrawingsPart, row, column, offsetX, offsetY);
                (long newX, long newY, _, _) = ExcelDrawingAnchorGeometry.GetAbsoluteBoundsEmu(anchor, Transform, DrawingsPart, geometry);
                OfficeXmlNode transform = Transform;
                if (transform.Exists) {
                    OfficeXmlNode offset = transform.Child(A, "off");
                    offset.SetInt64Attribute("x", (offset.Int64Attribute("x") ?? x) + newX - x);
                    offset.SetInt64Attribute("y", (offset.Int64Attribute("y") ?? y) + newY - y);
                }
                Connections.RemoveChild(A, "stCxn");
                Connections.RemoveChild(A, "endCxn");
            });
            return this;
        }

        /// <inheritdoc />
        public override void Remove() => Sheet.RemoveDrawingContent(() => (Node, DrawingsPart));

        private (long X, long Y, long Width, long Height) ReadBox() {
            OfficeXmlNode anchor = AnchorNode;
            if (anchor == Node.Parent) {
                return (0, 0, ExcelDrawingAnchorGeometry.GetExtentCx(anchor, Transform, DrawingsPart),
                    ExcelDrawingAnchorGeometry.GetExtentCy(anchor, Transform, DrawingsPart));
            }
            OfficeXmlNode extents = Transform.Child(A, "ext");
            return ExcelDrawingAnchorGeometry.SwapForQuarterTurn((0, 0, extents.Int64Attribute("cx") ?? 0, extents.Int64Attribute("cy") ?? 0), Transform);
        }

        private ExcelDrawingObject? FindConnected(OfficeXmlNode connection) {
            uint? id = connection.UInt32Attribute("id");
            if (id == null) return null;
            OfficeXmlNode root = DrawingsPart.Root;
            for (OfficeXmlNode current = root.FirstChild; current.Exists; current = current.NextInSubtree(root)) {
                if (!current.Is(Xdr, "cNvPr") || current.UInt32Attribute("id") != id) continue;
                OfficeXmlNode drawing = current.Parent.Parent;
                if (drawing == Node) continue;
                return Create(drawing, DrawingsPart, Sheet);
            }
            return null;
        }

        private OfficeXmlNode RequireProperties() {
            OfficeXmlNode properties = Properties;
            if (properties.IsNone) throw new InvalidOperationException("The connector is missing its shape properties.");
            return properties;
        }

        private T Read<T>(Func<T> read) => Locking.ExecuteRead(Sheet.Document.EnsureLock(), read);

        private void Write(Action write) {
            Locking.ExecuteWrite(Sheet.Document.EnsureLock(), () => {
                if (ExcelPartRef.IsReadOnlyPackage(Sheet.Document)) {
                    throw new InvalidOperationException("Connectors cannot be changed in a read-only workbook.");
                }
                write();
                DrawingsPart.SaveRoot();
                Sheet.MarkRequiresSavePreparation();
                Sheet.Document.MarkPackageDirty();
            });
        }
    }
}
