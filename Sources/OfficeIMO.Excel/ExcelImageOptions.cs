using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>Controls worksheet image geometry, source ownership and native drawing metadata.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelImageOptions {
        /// <summary>Gets or sets the exact width. Omitted byte-image widths are 96 pixels; loaded sources use detected dimensions.</summary>
        public OfficeLength? Width { get; set; }
        /// <summary>Gets or sets the exact height. Omitted byte-image heights are 32 pixels; loaded sources use detected dimensions.</summary>
        public OfficeLength? Height { get; set; }
        /// <summary>Gets or sets a positive percentage of detected source dimensions. Cannot be combined with explicit dimensions or a range anchor.</summary>
        public double? ScalePercent { get; set; }
        /// <summary>Gets or sets the exact horizontal offset of the starting cell marker, including signed native offsets.</summary>
        public OfficeLength OffsetX { get; set; }
        /// <summary>Gets or sets the exact vertical offset of the starting cell marker, including signed native offsets.</summary>
        public OfficeLength OffsetY { get; set; }
        /// <summary>Gets or sets the exact horizontal offset of a two-cell ending marker.</summary>
        public OfficeLength EndOffsetX { get; set; }
        /// <summary>Gets or sets the exact vertical offset of a two-cell ending marker.</summary>
        public OfficeLength EndOffsetY { get; set; }
        /// <summary>Gets or sets how a two-cell anchor responds to cell moves and resizes.</summary>
        public ExcelDrawingPlacement Placement { get; set; } = ExcelDrawingPlacement.MoveAndSize;
        /// <summary>Gets or sets the drawing name used by Excel's selection pane.</summary>
        public string? Name { get; set; }
        /// <summary>Gets or sets the alternative text.</summary>
        public string? AltText { get; set; }
        /// <summary>Gets or sets the accessible title shown with the alternative text.</summary>
        public string? AltTextTitle { get; set; }
        /// <summary>Marks a picture as decorative. Cannot be combined with alternative text or a title.</summary>
        public bool Decorative { get; set; }
        /// <summary>Gets or sets whether the picture's aspect ratio is locked in Excel. Does not infer an omitted dimension.</summary>
        public bool LockAspectRatio { get; set; } = true;
        /// <summary>Gets or sets the clockwise rotation in degrees.</summary>
        public double Rotation { get; set; }
        /// <summary>Declared MIME type for importer payloads the image reader cannot detect; null detects the format from the bytes.</summary>
        internal string? ContentType { get; set; }
        /// <summary>Gets or sets whether identical bytes of the same native type reuse an existing image part in this worksheet drawing. Defaults to separate parts.</summary>
        public bool Deduplicate { get; set; }

        /// <summary>Image parts of the drawing by the byte array they were made from, for an import that adds one stored image many times.</summary>
        internal Dictionary<byte[], OpenXml.ExcelPartRef>? StoredImageParts { get; set; }
        /// <summary>Gets or sets the existing network policy for HTTP or HTTPS image loading.</summary>
        public OfficeRemoteLoadOptions? RemoteImageOptions { get; set; }

        internal ExcelImageOptions Snapshot() {
            var copy = (ExcelImageOptions)MemberwiseClone();
            if (copy.Decorative && (!string.IsNullOrEmpty(copy.AltText) || !string.IsNullOrEmpty(copy.AltTextTitle)))
                throw new ArgumentException("A decorative image cannot have alternative text or a title.", nameof(Decorative));
            return copy;
        }
    }
}
