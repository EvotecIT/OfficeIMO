namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     The header and footer settings of a slide, of the notes pages or of the handouts, as PowerPoint's Header and Footer
    ///     dialog shows them.
    /// </summary>
    public sealed class PowerPointHeaderFooter {
        /// <summary>Whether the footer shows.</summary>
        public bool ShowFooter { get; set; }

        /// <summary>The footer text. Null keeps the text the footer already has.</summary>
        public string? FooterText { get; set; }

        /// <summary>Whether the date and time show.</summary>
        public bool ShowDate { get; set; }

        /// <summary>A fixed date text. Null shows the current date, which PowerPoint updates whenever the file opens.</summary>
        public string? DateText { get; set; }

        /// <summary>Whether the slide or page number shows.</summary>
        public bool ShowSlideNumber { get; set; }

        /// <summary>Whether the header shows. Notes pages and handouts have a header; slides don't.</summary>
        public bool ShowHeader { get; set; }

        /// <summary>The header text. Null keeps the text the header already has.</summary>
        public string? HeaderText { get; set; }
    }
}
