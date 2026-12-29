using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A shape or text box (<c>xdr:sp</c>) on a worksheet drawing: its preset geometry, fill, outline, text and anchor.
    /// </summary>
    /// <remarks>
    /// Colors read back resolved against the workbook theme, including colors a shape takes from its style.
    /// Setting a value writes it directly on the shape. The handle stays usable after saving while the shape belongs
    /// to the workbook; <see cref="Remove"/> or removing the worksheet invalidates it.
    /// </remarks>
    public sealed class ExcelShape : ExcelDrawingObject {
        private readonly ExcelDrawingHandle _drawingHandle;

        internal ExcelShape(OfficeXmlNode shape, ExcelPartRef drawingsPart, ExcelSheet sheet) {
            _drawingHandle = new ExcelDrawingHandle(shape, drawingsPart, sheet);
        }

        internal override ExcelDrawingHandle DrawingHandle => _drawingHandle;
        private ExcelSheet Sheet => _drawingHandle.Sheet;
        private OfficeXmlNode ShapeNode => _drawingHandle.Element;
        private ExcelPartRef DrawingsPart => _drawingHandle.Part;
        private OfficeXmlNode AnchorNode => ExcelDrawingAnchorGeometry.FindAnchor(ShapeNode);
        private OfficeXmlNode DrawingProperties => ShapeNode.Child(Xdr, "nvSpPr").Child(Xdr, "cNvPr");
        private OfficeXmlNode Properties => ShapeNode.Child(Xdr, "spPr");
        private OfficeXmlNode Transform => Properties.Child(A, "xfrm");
        private OfficeXmlNode TextBody => ShapeNode.Child(Xdr, "txBody");

        private ExcelPartRef WorkbookPart =>
            DrawingsPart.ParentWorksheet.ParentParts().FirstOrDefault(parent => parent.Kind == ExcelPartKind.Workbook);

        /// <summary>Gets or sets the drawing name shown in Excel's selection pane.</summary>
        public override string Name {
            get => Read(() => DrawingProperties.Attribute("name") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("name", value ?? string.Empty));
        }

        /// <summary>Gets or sets the alternative text description.</summary>
        public string AltText {
            get => Read(() => DrawingProperties.Attribute("descr") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("descr", string.IsNullOrEmpty(value) ? null : value));
        }

        /// <summary>Gets or sets the alternative text title.</summary>
        public string AltTextTitle {
            get => Read(() => DrawingProperties.Attribute("title") ?? string.Empty);
            set => Write(() => DrawingProperties.SetAttribute("title", string.IsNullOrEmpty(value) ? null : value));
        }

        /// <summary>Gets whether Excel treats the shape as a text box.</summary>
        public bool IsTextBox => Read(() => ShapeNode.Child(Xdr, "nvSpPr").Child(Xdr, "cNvSpPr").BooleanAttribute("txBox") ?? false);

        /// <summary>Gets the preset geometry token as stored, such as <c>roundRect</c>; empty for custom geometry.</summary>
        public string PresetName => Read(() => Properties.Child(A, "prstGeom").Attribute("prst") ?? string.Empty);

        /// <summary>
        /// Gets or sets the preset geometry. Null when the shape uses custom geometry or a preset this version does not
        /// name. Setting a preset replaces custom geometry and resets the preset's adjustments.
        /// </summary>
        public OfficePresetShapeType? ShapeType {
            get {
                string name = PresetName;
                return name.Length > 0 && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(name, out OfficePresetShapeType preset) ? preset : null;
            }
            set {
                if (!value.HasValue) throw new ArgumentNullException(nameof(value), "Choose a preset geometry.");
                string token = value.Value.ToOpenXmlToken();
                Write(() => {
                    OfficeXmlNode properties = RequireProperties();
                    OfficeXmlNode geometry = properties.New(A, "prstGeom").Attr("prst", token);
                    geometry.Append(geometry.New(A, "avLst"));
                    OfficeXmlNode custom = properties.Child(A, "custGeom");
                    if (custom.Exists) custom.Remove();
                    OfficeXmlNode existing = properties.Child(A, "prstGeom");
                    if (existing.Exists) existing.Remove();
                    OfficeXmlNode transform = properties.Child(A, "xfrm");
                    if (transform.Exists) transform.InsertAfterSelf(geometry);
                    else properties.InsertBefore(geometry, properties.FirstChild);
                });
            }
        }

        /// <summary>
        /// Gets or sets the fill: a solid color (a color converts to one), a linear or path gradient, a preset pattern or
        /// a stretched picture. Reads null when the shape is unfilled. A fill taken from the shape style or from the
        /// enclosing group reads as the fill it paints. Setting null removes the fill; a picture no longer used is
        /// released from the drawing.
        /// </summary>
        public OfficeShapeFill? Fill {
            get => Read(() => ExcelDrawingShapeReader.ReadFill(Properties, WorkbookPart, DrawingsPart, out _));
            set => Write(() => Sheet.SetDrawingFill(RequireProperties(), DrawingsPart, value));
        }

        /// <summary>Gets whether the shape draws an outline.</summary>
        public bool HasStroke => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).Kind != ExcelDrawingPaintKind.None);

        /// <summary>Gets or sets the solid outline color. Reads null without an outline or for a gradient line. Setting null removes the outline.</summary>
        public OfficeColor? StrokeColor {
            get => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).Color);
            set => Write(() => ExcelDrawingShapeWriter.SetOutlineColor(RequireProperties(), value, Sheet.DrawingTheme));
        }

        /// <summary>Gets or sets the outline width. Reads zero when the width is not authored and Excel's default applies.</summary>
        public OfficeLength StrokeWidth {
            get => Read(() => OfficeLength.Emus(ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).WidthEmu ?? 0L));
            set {
                long width = value.ToEmus();
                if (width < 0 || width > 20116800) throw new ArgumentOutOfRangeException(nameof(value), "The outline width must be between 0 and 1584 points.");
                Write(() => ExcelDrawingShapeWriter.SetOutlineWidth(RequireProperties(), width));
            }
        }

        /// <summary>Gets or sets the outline dash pattern.</summary>
        public OfficeStrokeDashStyle StrokeDashStyle {
            get => Read(() => ExcelDrawingShapeReader.ReadOutline(Properties, WorkbookPart).DashStyle);
            set => Write(() => ExcelDrawingShapeWriter.SetOutlineDash(RequireProperties(), value));
        }

        /// <summary>
        /// Gets or sets the shape text. Paragraphs and line breaks read as <c>\n</c>; each <c>\n</c> written starts a
        /// new paragraph. Setting plain text keeps the formatting of the first run.
        /// </summary>
        public string Text {
            get => string.Concat(TextRuns.Select(run => run.Text));
            set => Write(() => {
                IReadOnlyList<ExcelRichTextRun> current = ExcelDrawingShapeReader.ReadRuns(TextBody, WorkbookPart);
                ExcelRichTextRun run = current.Count > 0 ? current[0].Clone(value ?? string.Empty) : new ExcelRichTextRun(value ?? string.Empty);
                ExcelDrawingShapeWriter.SetText(ShapeNode, new[] { run }, null, Sheet.DrawingTheme);
            });
        }

        /// <summary>
        /// Gets or sets the formatted text runs: bold, italic, underline, strikethrough, size, color and font. A run's
        /// text ends with <c>\n</c> where its paragraph ends. Setting runs keeps the paragraph alignment.
        /// </summary>
        public IReadOnlyList<ExcelRichTextRun> TextRuns {
            get => Read(() => (IReadOnlyList<ExcelRichTextRun>)ExcelDrawingShapeReader.ReadRuns(TextBody, WorkbookPart));
            set {
                ArgumentNullException.ThrowIfNull(value);
                var runs = value.ToList();
                Write(() => ExcelDrawingShapeWriter.SetText(ShapeNode, runs, null, Sheet.DrawingTheme));
            }
        }

        /// <summary>Gets or sets the horizontal text alignment. Reads the first paragraph that sets one, or left.</summary>
        public OfficeAlignment TextAlignment {
            get => Read(() => ExcelDrawingShapeReader.ReadTextAlignment(TextBody) ?? OfficeAlignment.Left);
            set => Write(() => ExcelDrawingShapeWriter.SetAlignment(ShapeNode, value));
        }

        /// <summary>Gets or sets where the text sits vertically. Reads top when the shape does not say.</summary>
        public OfficeTextVerticalAlignment TextVerticalAlignment {
            get => Read(() => ExcelDrawingShapeReader.ReadVerticalAlignment(TextBody.Child(A, "bodyPr")) ?? OfficeTextVerticalAlignment.Top);
            set => Write(() => ExcelDrawingShapeWriter.SetVerticalAlignment(ShapeNode, value));
        }

        /// <summary>Gets or sets the clockwise rotation in degrees. The shape keeps its size and starting cell.</summary>
        public double Rotation {
            get => Read(() => (Transform.Int32Attribute("rot") ?? 0) / 60000D);
            set {
                if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(nameof(value), "Rotation must be a finite number of degrees.");
                Write(() => {
                    OfficeXmlNode transform = Transform;
                    if (transform.IsNone) transform = RequireProperties().InsertBefore(Properties.New(A, "xfrm"), Properties.FirstChild);
                    ExcelDrawingAnchorGeometry.SetRotation(AnchorNode, transform, DrawingsPart,
                        Math.Abs(value) > double.Epsilon ? ExcelDrawingAnchorGeometry.RotationUnits(value) : null);
                });
            }
        }

        /// <summary>Gets or sets whether the shape is mirrored left to right.</summary>
        public bool HorizontalFlip {
            get => Read(() => Transform.BooleanAttribute("flipH") ?? false);
            set => Write(() => SetFlips(value, VerticalFlip));
        }

        /// <summary>Gets or sets whether the shape is mirrored top to bottom.</summary>
        public bool VerticalFlip {
            get => Read(() => Transform.BooleanAttribute("flipV") ?? false);
            set => Write(() => SetFlips(HorizontalFlip, value));
        }

        /// <summary>Gets or sets the direction of the shape's text; null when the shape does not say, which Excel reads as horizontal.</summary>
        public OfficeDrawingTextDirection? TextDirection {
            get => Read(() => ExcelDrawingShapeReader.ReadTextDirection(TextBody.Child(A, "bodyPr")));
            set => Write(() => ExcelDrawingShapeWriter.SetTextDirection(ShapeNode, value));
        }

        private void SetFlips(bool horizontal, bool vertical) {
            OfficeXmlNode transform = Transform;
            if (transform.IsNone) transform = RequireProperties().InsertBefore(Properties.New(A, "xfrm"), Properties.FirstChild);
            ExcelDrawingAnchorGeometry.SetFlips(AnchorNode, transform, DrawingsPart, horizontal, vertical);
        }

        /// <summary>Gets the one-based row of the anchor's starting cell; for an absolute anchor, 1.</summary>
        public int RowIndex => Read(() => ExcelDrawingAnchorGeometry.FromRow(AnchorNode) + 1);

        /// <summary>Gets the one-based column of the anchor's starting cell; for an absolute anchor, 1.</summary>
        public int ColumnIndex => Read(() => ExcelDrawingAnchorGeometry.FromColumn(AnchorNode) + 1);

        /// <summary>Gets the horizontal offset from the starting cell.</summary>
        public OfficeLength OffsetX => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromColumnOffset(AnchorNode)));

        /// <summary>Gets the vertical offset from the starting cell.</summary>
        public OfficeLength OffsetY => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromRowOffset(AnchorNode)));

        /// <summary>Gets the one-based ending row of a two-cell anchor.</summary>
        public int? ToRowIndex => Read(() => ExcelDrawingAnchorGeometry.TryGetToRow(AnchorNode, out int row) ? row + 1 : (int?)null);

        /// <summary>Gets the one-based ending column of a two-cell anchor.</summary>
        public int? ToColumnIndex => Read(() => ExcelDrawingAnchorGeometry.TryGetToColumn(AnchorNode, out int column) ? column + 1 : (int?)null);

        /// <summary>Gets the width before any rotation; a two-cell anchor's is measured across its cells.</summary>
        public OfficeLength Width => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.GetFrameSizeEmu(AnchorNode, Transform, DrawingsPart).Width));

        /// <summary>Gets the height before any rotation; a two-cell anchor's is measured across its cells.</summary>
        public OfficeLength Height => Read(() => OfficeLength.Emus(ExcelDrawingAnchorGeometry.GetFrameSizeEmu(AnchorNode, Transform, DrawingsPart).Height));

        /// <summary>Gets whether the shape uses a two-cell anchor.</summary>
        public bool HasTwoCellAnchor => Read(() => AnchorNode.Is(Xdr, "twoCellAnchor"));

        /// <summary>Gets whether the shape uses an absolute anchor.</summary>
        public bool HasAbsoluteAnchor => Read(() => AnchorNode.Is(Xdr, "absoluteAnchor"));

        /// <summary>Gets how a two-cell anchor responds to cell moves and resizes; other anchors read <see cref="ExcelDrawingPlacement.FreeFloating"/>.</summary>
        public ExcelDrawingPlacement Placement => Read(() => ExcelDrawingAnchorGeometry.GetPlacement(AnchorNode));

        /// <summary>Tries to read the position and size of an absolutely anchored shape, before any rotation.</summary>
        public bool TryGetAbsoluteAnchorBounds(out OfficeLength x, out OfficeLength y, out OfficeLength width, out OfficeLength height) {
            OfficeLength left = default, top = default, right = default, bottom = default;
            bool result = Read(() => ExcelDrawingAnchorGeometry.TryGetAbsoluteBounds(AnchorNode, Transform, DrawingsPart, out left, out top, out right, out bottom,
                allowOneZeroExtent: true));
            x = left;
            y = top;
            width = right;
            height = bottom;
            return result;
        }

        /// <summary>Moves a cell-anchored shape to a new starting cell, keeping its size.</summary>
        /// <param name="row">The one-based target row.</param>
        /// <param name="column">The one-based target column.</param>
        /// <param name="offsetX">Horizontal offset from the cell edge.</param>
        /// <param name="offsetY">Vertical offset from the cell edge.</param>
        /// <returns>The same shape.</returns>
        /// <exception cref="NotSupportedException">The shape has an absolute anchor.</exception>
        /// <exception cref="InvalidOperationException">The shape is in a group.</exception>
        public ExcelShape MoveTo(int row, int column, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            Write(() => {
                RequireUngrouped(ShapeNode, "move");
                ExcelDrawingAnchorGeometry.MoveTo(AnchorNode, Transform, DrawingsPart, row, column, offsetX, offsetY);
            });
            return this;
        }

        /// <summary>Resizes the shape. A two-cell anchor moves its ending marker to cover the new size.</summary>
        /// <param name="width">The new width; zero only for a line.</param>
        /// <param name="height">The new height; zero only for a line.</param>
        /// <returns>The same shape.</returns>
        public ExcelShape Size(OfficeLength width, OfficeLength height) {
            if (width < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width));
            if (height < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height));
            if (width == OfficeLength.Zero && height == OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width), "A shape needs a size.");
            Write(() => {
                RequireUngrouped(ShapeNode, "resize");
                ExcelDrawingAnchorGeometry.SetSize(AnchorNode, Transform, DrawingsPart, width, height);
            });
            return this;
        }

        /// <summary>Removes the shape and its anchor from the worksheet. This handle cannot be used afterwards.</summary>
        public override void Remove() => Sheet.RemoveDrawingContent(() => (ShapeNode, DrawingsPart));

        private OfficeXmlNode RequireProperties() {
            OfficeXmlNode properties = Properties;
            if (properties.IsNone) throw new InvalidOperationException("The shape is missing its shape properties.");
            return properties;
        }

        private T Read<T>(Func<T> read) => Locking.ExecuteRead(Sheet.Document.EnsureLock(), read);

        private void Write(Action write) {
            Locking.ExecuteWrite(Sheet.Document.EnsureLock(), () => {
                if (ExcelPartRef.IsReadOnlyPackage(Sheet.Document)) {
                    throw new InvalidOperationException("Shapes cannot be changed in a read-only workbook.");
                }
                write();
                DrawingsPart.SaveRoot();
                Sheet.MarkRequiresSavePreparation();
                Sheet.Document.MarkPackageDirty();
            });
        }
    }
}
