using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

#pragma warning disable RS0026 // The required anchor parameters select the overload; options stay optional as on AddImage.

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Enumerates the shapes and text boxes anchored directly in the worksheet drawing layer.</summary>
        /// <remarks>Shapes inside a group are listed by the group's <see cref="ExcelGroupShape.Children"/>; connectors, pictures and charts have their own lists.</remarks>
        public IReadOnlyList<ExcelShape> Shapes {
            get {
                ExcelPartRef drawingPart = ExcelPartRef.WorksheetForMetadata(this).Drawings;
                OfficeXmlNode worksheetDrawing = drawingPart.IsNone ? default : drawingPart.Root;
                if (worksheetDrawing.IsNone) return Array.Empty<ExcelShape>();

                var shapes = new List<ExcelShape>();
                foreach (OfficeXmlNode anchor in worksheetDrawing.Children()) {
                    if (!ExcelDrawingAnchorGeometry.IsAnchor(anchor)) continue;
                    foreach (OfficeXmlNode shape in anchor.Children(Xdr, "sp")) {
                        shapes.Add(new ExcelShape(shape, drawingPart, this));
                    }
                }
                return shapes.AsReadOnly();
            }
        }

        /// <summary>Returns a shape by drawing name, ignoring case, or null when there is none.</summary>
        public ExcelShape? GetShape(string name) {
            if (string.IsNullOrWhiteSpace(name)) return null;
            return Shapes.FirstOrDefault(shape => string.Equals(shape.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>Draws a shape or text box with a one-cell anchor at a one-based cell.</summary>
        /// <param name="row">The one-based row of the top-left cell.</param>
        /// <param name="column">The one-based column of the top-left cell.</param>
        /// <param name="options">Geometry, paint, text and size; defaults draw an unfilled 2 by 1 inch rectangle.</param>
        /// <returns>The attached shape.</returns>
        public ExcelShape AddShape(int row, int column, ExcelShapeOptions? options = null) {
            if (row <= 0 || row > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
            if (column <= 0 || column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(column));
            ExcelShapeOptions settings = (options ?? new ExcelShapeOptions()).Snapshot();
            (long cx, long cy) = ResolveShapeSize(settings);
            (long outlineCx, long outlineCy) = IsQuarterTurned(settings) ? (cy, cx) : (cx, cy);
            return AddShapeCore(DrawingAnchorSpec.OneCell(row, column, settings.OffsetX.ToEmus(), settings.OffsetY.ToEmus(), outlineCx, outlineCy),
                settings, cx, cy, 0, 0);
        }

        /// <summary>Draws a shape or text box at an A1 cell (one-cell anchor) or over a range such as B2:E8 (two-cell anchor).</summary>
        /// <param name="cellOrRange">An A1 cell or range. A range sets the size, so options must not set Width or Height.</param>
        /// <param name="options">Geometry, paint, text and anchor behavior.</param>
        /// <returns>The attached shape.</returns>
        public ExcelShape AddShape(string cellOrRange, ExcelShapeOptions? options = null) {
            ExcelShapeOptions settings = (options ?? new ExcelShapeOptions()).Snapshot();
            if (cellOrRange != null && cellOrRange.IndexOf(':') >= 0) {
                if (settings.Width.HasValue || settings.Height.HasValue)
                    throw new ArgumentException("A range determines the shape size; do not combine it with Width or Height.", nameof(options));
                var (startRow, startColumn, endRow, endColumn) = ParseImageRange(cellOrRange);
                var (width, height) = CalculateRangeAnchorSize(startRow, startColumn, endRow, endColumn,
                    settings.OffsetX, settings.OffsetY, settings.EndOffsetX, settings.EndOffsetY);
                long cx = width.ToEmus(), cy = height.ToEmus();
                // The range holds the shape as it is seen, so one turned a quarter has its sides exchanged.
                (long frameCx, long frameCy) = IsQuarterTurned(settings) ? (cy, cx) : (cx, cy);
                return AddShapeCore(DrawingAnchorSpec.Range(startRow, startColumn, endRow, endColumn,
                        settings.OffsetX.ToEmus(), settings.OffsetY.ToEmus(), settings.EndOffsetX.ToEmus(), settings.EndOffsetY.ToEmus(),
                        settings.Placement, cx, cy),
                    settings, frameCx, frameCy, 0, 0);
            }
            if (!ExcelA1.TryParseCellReferenceCoordinates(cellOrRange, out int row, out int column))
                throw new ArgumentException("Use an A1 cell or range such as B2 or A1:C15.", nameof(cellOrRange));
            return AddShape(row, column, settings);
        }

        /// <summary>Draws a shape or text box at a non-negative absolute position on the worksheet, independent of cell sizes.</summary>
        /// <param name="x">Distance from the worksheet's left edge.</param>
        /// <param name="y">Distance from the worksheet's top edge.</param>
        /// <param name="options">Geometry, paint, text and size.</param>
        /// <returns>The attached shape.</returns>
        public ExcelShape AddShape(OfficeLength x, OfficeLength y, ExcelShapeOptions? options = null) {
            long left = x.ToEmus(), top = y.ToEmus();
            ExcelShapeOptions settings = (options ?? new ExcelShapeOptions()).Snapshot();
            (long cx, long cy) = ResolveShapeSize(settings);
            // A shape turned a quarter can lie inside the worksheet while its frame starts before the edge.
            var outline = ExcelDrawingAnchorGeometry.OutlineOf((left, top, cx, cy), IsQuarterTurned(settings));
            if (outline.X < 0 || outline.Y < 0) throw new ArgumentOutOfRangeException(outline.X < 0 ? nameof(x) : nameof(y), "The shape must start inside the worksheet.");
            return AddShapeCore(DrawingAnchorSpec.Absolute(outline.X, outline.Y, outline.Width, outline.Height), settings, cx, cy, left, top);
        }

        private static bool IsQuarterTurned(ExcelShapeOptions options) =>
            ExcelDrawingAnchorGeometry.IsQuarterTurn(ExcelDrawingAnchorGeometry.RotationUnits(options.Rotation), options.HorizontalFlip != options.VerticalFlip);

        private static (long Width, long Height) ResolveShapeSize(ExcelShapeOptions options) {
            long cx = (options.Width ?? OfficeLength.Points(144)).ToEmus();
            long cy = (options.Height ?? OfficeLength.Points(72)).ToEmus();
            bool line = options.ShapeType is OfficePresetShapeType.Line or OfficePresetShapeType.LineInverse;
            if (cx < 0 || cy < 0 || (!line && (cx == 0 || cy == 0)) || (cx == 0 && cy == 0)) {
                throw new ArgumentOutOfRangeException(cx <= 0 ? nameof(options.Width) : nameof(options.Height),
                    "Shape extents must be positive; a line may have one zero extent.");
            }
            return (cx, cy);
        }

        private ExcelShape AddShapeCore(DrawingAnchorSpec spec, ExcelShapeOptions options, long cx, long cy, long x, long y) {
            const long maximumOutlineWidth = 20116800;
            long outlineWidth = options.StrokeWidth.ToEmus();
            if (outlineWidth < 0 || outlineWidth > maximumOutlineWidth) {
                throw new ArgumentOutOfRangeException(nameof(options.StrokeWidth), "The outline width must be between 0 and 1584 points.");
            }
            if (double.IsNaN(options.Rotation) || double.IsInfinity(options.Rotation)) {
                throw new ArgumentOutOfRangeException(nameof(options.Rotation), "Rotation must be a finite number of degrees.");
            }
            string preset = options.ShapeType.ToOpenXmlToken();
            IReadOnlyList<ExcelRichTextRun> runs = options.ResolveRuns();

            ExcelShape? result = null;
            WriteLock(() => {
                ExcelPartRef drawingPart = GetOrCreateDrawingsPart();
                OfficeXmlNode shape = drawingPart.Root.New(Xdr, "sp");
                uint id = NextDrawingId(drawingPart);
                string name = string.IsNullOrWhiteSpace(options.Name)
                    ? (options.TextBox ? "TextBox " : options.ShapeType is OfficePresetShapeType.Line or OfficePresetShapeType.LineInverse ? "Line " : "Shape ")
                        + id.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    : options.Name!.Trim();

                OfficeXmlNode nonVisual = shape.New(Xdr, "nvSpPr");
                OfficeXmlNode drawingProperties = nonVisual.New(Xdr, "cNvPr").Attr("id", id).Attr("name", name);
                if (!string.IsNullOrEmpty(options.AltText)) drawingProperties.SetAttribute("descr", options.AltText);
                if (!string.IsNullOrEmpty(options.AltTextTitle)) drawingProperties.SetAttribute("title", options.AltTextTitle);
                OfficeXmlNode shapeDrawingProperties = nonVisual.New(Xdr, "cNvSpPr");
                if (options.TextBox) shapeDrawingProperties.SetAttribute("txBox", "1");

                OfficeXmlNode properties = shape.New(Xdr, "spPr");
                OfficeXmlNode transform = properties.New(A, "xfrm");
                if (Math.Abs(options.Rotation) > double.Epsilon) {
                    transform.SetInt32Attribute("rot", ExcelDrawingAnchorGeometry.RotationUnits(options.Rotation));
                }
                if (options.HorizontalFlip) transform.SetAttribute("flipH", "1");
                if (options.VerticalFlip) transform.SetAttribute("flipV", "1");
                OfficeXmlNode geometry = properties.New(A, "prstGeom").Attr("prst", preset);
                shape.With(
                    nonVisual.With(drawingProperties, shapeDrawingProperties),
                    properties.With(
                        transform.With(transform.New(A, "off").Attr("x", x).Attr("y", y),
                            transform.New(A, "ext").Attr("cx", cx).Attr("cy", cy)),
                        geometry.With(geometry.New(A, "avLst"))));
                SetDrawingFill(properties, drawingPart, options.Fill);
                ExcelDrawingShapeWriter.SetOutlineColor(properties, options.StrokeColor, DrawingTheme);
                if (options.StrokeColor.HasValue) {
                    ExcelDrawingShapeWriter.SetOutlineWidth(properties, outlineWidth);
                    if (options.StrokeDashStyle != OfficeStrokeDashStyle.Solid) {
                        ExcelDrawingShapeWriter.SetOutlineDash(properties, options.StrokeDashStyle);
                    }
                }
                if (runs.Count > 0 || options.TextBox) {
                    ExcelDrawingShapeWriter.SetText(shape, runs, options.TextAlignment, DrawingTheme);
                    ExcelDrawingShapeWriter.SetVerticalAlignment(shape, options.TextVerticalAlignment);
                    if (options.TextDirection.HasValue) ExcelDrawingShapeWriter.SetTextDirection(shape, options.TextDirection);
                }

                shape = AppendAnchoredDrawing(drawingPart, spec, shape);
                result = new ExcelShape(shape, drawingPart, this);
            });
            return result!;
        }
    }
}
#pragma warning restore RS0026
