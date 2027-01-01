namespace OfficeIMO.PowerPoint.LegacyPpt.Model {
    /// <summary>Represents a legacy PowerPoint shape rectangle in master units.</summary>
    internal readonly struct LegacyPptBounds {
        /// <summary>Creates a shape rectangle.</summary>
        public LegacyPptBounds(int left, int top, int width, int height) {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        /// <summary>Gets the left coordinate.</summary>
        public int Left { get; }

        /// <summary>Gets the top coordinate.</summary>
        public int Top { get; }

        /// <summary>Gets the width.</summary>
        public int Width { get; }

        /// <summary>Gets the height.</summary>
        public int Height { get; }

        /// <summary>
        /// Converts between the frame of a shape and its stored anchor, which has the width and height exchanged when the shape
        /// is turned by about a quarter turn. The conversion is its own inverse.
        /// </summary>
        internal LegacyPptBounds ExchangeSides(bool isQuarterTurned) => isQuarterTurned
            ? new LegacyPptBounds(Left + (Width - Height) / 2, Top + (Height - Width) / 2, Height, Width) : this;
    }
}
