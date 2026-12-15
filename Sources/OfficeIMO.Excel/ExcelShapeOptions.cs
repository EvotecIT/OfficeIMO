using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>Controls the geometry, paint, text and anchor of a worksheet shape or text box.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelShapeOptions {
        /// <summary>Gets or sets the preset geometry. Defaults to a rectangle.</summary>
        public OfficePresetShapeType ShapeType { get; set; } = OfficePresetShapeType.Rectangle;
        /// <summary>Gets or sets whether Excel treats the shape as a text box. Defaults to false.</summary>
        public bool TextBox { get; set; }
        /// <summary>Gets or sets the width. Defaults to 2 inches; a range anchor sets its own size. A line may have zero width.</summary>
        public OfficeLength? Width { get; set; }
        /// <summary>Gets or sets the height. Defaults to 1 inch; a range anchor sets its own size. A line may have zero height.</summary>
        public OfficeLength? Height { get; set; }
        /// <summary>Gets or sets the horizontal offset of the starting cell marker.</summary>
        public OfficeLength OffsetX { get; set; }
        /// <summary>Gets or sets the vertical offset of the starting cell marker.</summary>
        public OfficeLength OffsetY { get; set; }
        /// <summary>Gets or sets the horizontal offset of a two-cell ending marker.</summary>
        public OfficeLength EndOffsetX { get; set; }
        /// <summary>Gets or sets the vertical offset of a two-cell ending marker.</summary>
        public OfficeLength EndOffsetY { get; set; }
        /// <summary>Gets or sets how a two-cell anchor responds to cell moves and resizes.</summary>
        public ExcelDrawingPlacement Placement { get; set; } = ExcelDrawingPlacement.MoveAndSize;
        /// <summary>Gets or sets the drawing name used by Excel's selection pane.</summary>
        public string? Name { get; set; }
        /// <summary>Gets or sets the alternative text description.</summary>
        public string? AltText { get; set; }
        /// <summary>Gets or sets the alternative text title.</summary>
        public string? AltTextTitle { get; set; }
        /// <summary>
        /// Gets or sets the fill: a color (converted to a solid fill), a gradient, a pattern or a picture; null leaves
        /// the shape unfilled.
        /// </summary>
        public OfficeShapeFill? Fill { get; set; }
        /// <summary>Gets or sets the outline color; null draws no outline.</summary>
        public OfficeColor? StrokeColor { get; set; }
        /// <summary>Gets or sets the outline width. Defaults to 0.75 points.</summary>
        public OfficeLength StrokeWidth { get; set; } = OfficeLength.Points(0.75);
        /// <summary>Gets or sets the outline dash pattern.</summary>
        public OfficeStrokeDashStyle StrokeDashStyle { get; set; } = OfficeStrokeDashStyle.Solid;
        /// <summary>Gets or sets plain text. Each <c>\n</c> starts a new paragraph. Ignored when <see cref="TextRuns"/> has runs.</summary>
        public string? Text { get; set; }
        /// <summary>Gets or sets formatted text runs. Each <c>\n</c> in a run's text starts a new paragraph.</summary>
        public IReadOnlyList<ExcelRichTextRun>? TextRuns { get; set; }
        /// <summary>Gets or sets the horizontal alignment of every paragraph.</summary>
        public OfficeAlignment TextAlignment { get; set; } = OfficeAlignment.Left;
        /// <summary>Gets or sets where the text sits vertically in the shape.</summary>
        public OfficeTextVerticalAlignment TextVerticalAlignment { get; set; } = OfficeTextVerticalAlignment.Top;
        /// <summary>Gets or sets the clockwise rotation in degrees.</summary>
        public double Rotation { get; set; }
        /// <summary>Mirrors the shape left to right.</summary>
        public bool HorizontalFlip { get; set; }
        /// <summary>Mirrors the shape top to bottom.</summary>
        public bool VerticalFlip { get; set; }
        /// <summary>Direction of the shape's text; null leaves it horizontal.</summary>
        public OfficeDrawingTextDirection? TextDirection { get; set; }

        internal ExcelShapeOptions Snapshot() {
            var copy = (ExcelShapeOptions)MemberwiseClone();
            copy.TextRuns = TextRuns == null ? null : new List<ExcelRichTextRun>(TextRuns);
            return copy;
        }

        internal IReadOnlyList<ExcelRichTextRun> ResolveRuns() {
            if (TextRuns != null && TextRuns.Count > 0) return (IReadOnlyList<ExcelRichTextRun>)TextRuns;
            return string.IsNullOrEmpty(Text) ? Array.Empty<ExcelRichTextRun>() : new[] { new ExcelRichTextRun(Text!) };
        }
    }
}
