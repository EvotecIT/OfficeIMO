using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>Controls the geometry, paint, text and anchor of a worksheet shape or text box.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelShapeOptions {
        /// <summary>Gets or sets the preset geometry. Defaults to a rectangle.</summary>
        public OfficePresetShapeType Preset { get; set; } = OfficePresetShapeType.Rectangle;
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
        public ExcelImagePlacement Placement { get; set; } = ExcelImagePlacement.MoveAndSize;
        /// <summary>Gets or sets the drawing name used by Excel's selection pane.</summary>
        public string? Name { get; set; }
        /// <summary>Gets or sets the alternative text description.</summary>
        public string? Description { get; set; }
        /// <summary>Gets or sets the alternative text title.</summary>
        public string? Title { get; set; }
        /// <summary>
        /// Gets or sets the fill: a color (converted to a solid fill), a gradient, a pattern or a picture; null leaves
        /// the shape unfilled.
        /// </summary>
        public OfficeShapeFill? Fill { get; set; }
        /// <summary>Gets or sets the outline color; null draws no outline.</summary>
        public OfficeColor? OutlineColor { get; set; }
        /// <summary>Gets or sets the outline width. Defaults to 0.75 points.</summary>
        public OfficeLength OutlineWidth { get; set; } = OfficeLength.Points(0.75);
        /// <summary>Gets or sets the outline dash pattern.</summary>
        public OfficeStrokeDashStyle OutlineDashStyle { get; set; } = OfficeStrokeDashStyle.Solid;
        /// <summary>Gets or sets plain text. Each <c>\n</c> starts a new paragraph. Ignored when <see cref="TextRuns"/> has runs.</summary>
        public string? Text { get; set; }
        /// <summary>Gets or sets formatted text runs. Each <c>\n</c> in a run's text starts a new paragraph.</summary>
        public IList<ExcelRichTextRun>? TextRuns { get; set; }
        /// <summary>Gets or sets the horizontal alignment of every paragraph.</summary>
        public OfficeTextAlignment TextAlignment { get; set; } = OfficeTextAlignment.Left;
        /// <summary>Gets or sets where the text sits vertically in the shape.</summary>
        public OfficeTextVerticalAlignment TextVerticalAlignment { get; set; } = OfficeTextVerticalAlignment.Top;
        /// <summary>Gets or sets the clockwise rotation in degrees.</summary>
        public double RotationDegrees { get; set; }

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
