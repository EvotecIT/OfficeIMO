namespace OfficeIMO.Word {
    /// <summary>Optional settings for a shape added with <c>AddShape</c>.</summary>
    public sealed class WordShapeOptions {
        /// <summary>Gets or sets the fill colour. Word's default fill is used when not set.</summary>
        public OfficeColor? FillColor { get; set; }

        /// <summary>Gets or sets the outline colour. Word's default outline is used when not set.</summary>
        public OfficeColor? StrokeColor { get; set; }

        /// <summary>Gets or sets the outline width. Word's default outline width is used when not set.</summary>
        public OfficeLength? StrokeWidth { get; set; }

        /// <summary>Gets or sets the corner roundness of a VML rounded rectangle as a fraction of the shorter side.</summary>
        public double? ArcSize { get; set; }

        /// <summary>Gets or sets the horizontal page offset. When <see cref="Left"/> or <see cref="Top"/> is set, the shape floats at that position instead of sitting in the text line.</summary>
        public OfficeLength? Left { get; set; }

        /// <summary>Gets or sets the vertical page offset. When <see cref="Left"/> or <see cref="Top"/> is set, the shape floats at that position instead of sitting in the text line.</summary>
        public OfficeLength? Top { get; set; }

        /// <summary>
        /// Gets or sets a value indicating whether the shape is written as legacy VML instead of DrawingML.
        /// VML supports only <see cref="OfficePresetShapeType.Rectangle"/>, <see cref="OfficePresetShapeType.RoundRectangle"/>,
        /// <see cref="OfficePresetShapeType.Ellipse"/> and <see cref="OfficePresetShapeType.Line"/>, and no position.
        /// </summary>
        public bool Vml { get; set; }
    }

    /// <summary>Optional settings for a text box added with <c>AddTextBox</c>.</summary>
    public sealed class WordTextBoxOptions {
        /// <summary>Gets or sets how text wraps around the text box. Defaults to <see cref="WordTextWrapping.Square"/>.</summary>
        public WordTextWrapping Wrapping { get; set; } = WordTextWrapping.Square;

        /// <summary>
        /// Gets or sets a value indicating whether the text box is written as legacy VML instead of DrawingML.
        /// A VML text box sits in the text line and ignores <see cref="Wrapping"/>.
        /// </summary>
        public bool Vml { get; set; }
    }
}
