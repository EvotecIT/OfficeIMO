namespace OfficeIMO.Word {
    /// <summary>
    /// Describes a watermark added with <c>AddWatermark</c>. Set exactly one source: <see cref="Text"/>, <see cref="ImagePath"/> or <see cref="ImageBytes"/>.
    /// </summary>
    public sealed class WordWatermarkOptions {
        /// <summary>Gets or sets the watermark text.</summary>
        public string? Text { get; set; }

        /// <summary>Gets or sets the path of the watermark image.</summary>
        public string? ImagePath { get; set; }

        /// <summary>Gets or sets the watermark image bytes; the format is read from the content.</summary>
        public byte[]? ImageBytes { get; set; }

        /// <summary>Gets or sets the watermark width. The building block's width is kept when not set.</summary>
        public OfficeLength? Width { get; set; }

        /// <summary>Gets or sets the watermark height. The building block's height is kept when not set.</summary>
        public OfficeLength? Height { get; set; }

        /// <summary>Gets or sets a factor applied to the width and height, after <see cref="Width"/> and <see cref="Height"/>. Defaults to 1.</summary>
        public double Scale { get; set; } = 1.0;

        /// <summary>Gets or sets the signed horizontal offset from the centred position.</summary>
        public OfficeLength? HorizontalOffset { get; set; }

        /// <summary>Gets or sets the signed vertical offset from the centred position.</summary>
        public OfficeLength? VerticalOffset { get; set; }

        /// <summary>Gets or sets the clockwise rotation in degrees.</summary>
        public double? Rotation { get; set; }

        /// <summary>Gets or sets the opacity from 0 to 1. Without it a text watermark is half transparent and a picture is washed out.</summary>
        public double? Opacity { get; set; }

        /// <summary>Gets or sets the text fill colour.</summary>
        public OfficeColor? Color { get; set; }

        /// <summary>Gets or sets the text font family.</summary>
        public string? FontFamily { get; set; }

        /// <summary>Gets or sets the text font size.</summary>
        public OfficeLength? FontSize { get; set; }
    }
}
