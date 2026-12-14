namespace OfficeIMO.Access {
    /// <summary>Position and size of a control relative to its section.</summary>
    public readonly record struct AccessBounds {
        /// <summary>Creates bounds from four lengths.</summary>
        public AccessBounds(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height) {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        /// <summary>Distance from the left edge of the section.</summary>
        public OfficeLength Left { get; init; }
        /// <summary>Distance from the top of the section.</summary>
        public OfficeLength Top { get; init; }
        /// <summary>Control width.</summary>
        public OfficeLength Width { get; init; }
        /// <summary>Control height.</summary>
        public OfficeLength Height { get; init; }

        /// <summary>Creates bounds in inches.</summary>
        public static AccessBounds Inches(double left, double top, double width, double height) =>
            new(OfficeLength.Inches(left), OfficeLength.Inches(top), OfficeLength.Inches(width), OfficeLength.Inches(height));

        /// <summary>Creates bounds in centimeters.</summary>
        public static AccessBounds Centimeters(double left, double top, double width, double height) =>
            new(OfficeLength.Centimeters(left), OfficeLength.Centimeters(top), OfficeLength.Centimeters(width), OfficeLength.Centimeters(height));

        /// <summary>Creates bounds in points.</summary>
        public static AccessBounds Points(double left, double top, double width, double height) =>
            new(OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(width), OfficeLength.Points(height));

        internal (int Left, int Top, int Width, int Height) ToTwips(string parameter) =>
            (AccessTwips.From(Left, parameter), AccessTwips.From(Top, parameter), AccessTwips.From(Width, parameter), AccessTwips.From(Height, parameter));
    }
}
