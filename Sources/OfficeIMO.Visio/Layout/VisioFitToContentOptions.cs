namespace OfficeIMO.Visio {
    /// <summary>Advanced resize-to-content behavior for imported pages.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioFitToContentOptions {
        /// <summary>Horizontal page margin.</summary>
        public OfficeLength HorizontalMargin { get => OfficeLength.Inches(HorizontalMarginInches); set => HorizontalMarginInches = value.ToInches(); }

        internal double HorizontalMarginInches { get; set; } = 0.5D;
        /// <summary>Vertical page margin.</summary>
        public OfficeLength VerticalMargin { get => OfficeLength.Inches(VerticalMarginInches); set => VerticalMarginInches = value.ToInches(); }

        internal double VerticalMarginInches { get; set; } = 0.5D;
        /// <summary>Whether grouped child geometry contributes to bounds.</summary>
        public bool IncludeGroupChildren { get; set; } = true;
        /// <summary>Whether connector routes and label boxes contribute to bounds.</summary>
        public bool IncludeConnectors { get; set; } = true;
        /// <summary>Whether content is translated to the requested margins.</summary>
        public bool MoveContent { get; set; } = true;
        /// <summary>Whether page dimensions are resized around content.</summary>
        public bool ResizePage { get; set; } = true;
    }
}
