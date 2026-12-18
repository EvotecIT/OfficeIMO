namespace OfficeIMO.Word.Markdown {
    /// <summary>
    /// Controls how markdown image dimensions are normalized before insertion into Word.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordMarkdownImageLayoutOptions {
        /// <summary>Creates an independent copy.</summary>
        public WordMarkdownImageLayoutOptions Clone() => (WordMarkdownImageLayoutOptions)MemberwiseClone();

        internal void Validate() {
            if (!Enum.IsDefined(typeof(WordMarkdownImageFitMode), FitMode)) throw new ArgumentOutOfRangeException(nameof(FitMode));
            if (!Enum.IsDefined(typeof(WordMarkdownImageHintPrecedence), HintPrecedence)) throw new ArgumentOutOfRangeException(nameof(HintPrecedence));
        }

        /// <summary>
        /// Selects how container width should constrain markdown images.
        /// Default: <see cref="WordMarkdownImageFitMode.ContextContentWidth"/>, so large images never run off the page.
        /// </summary>
        public WordMarkdownImageFitMode FitMode { get; set; } = WordMarkdownImageFitMode.ContextContentWidth;

        /// <summary>
        /// Defines whether markdown width/height hints are applied before or after layout constraints.
        /// </summary>
        public WordMarkdownImageHintPrecedence HintPrecedence { get; set; } = WordMarkdownImageHintPrecedence.MarkdownThenLayout;

        /// <summary>
        /// Optional physical hard cap for image width.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MaxWidth { get; set; }

        /// <summary>
        /// Optional physical hard cap for image height.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MaxHeight { get; set; }

        /// <summary>
        /// Optional hard cap expressed as percent of available content width (for example 100, 85, 50).
        /// When set, this is evaluated against context width (or page content width when context is unavailable).
        /// </summary>
        public double? MaxWidthPercentOfContent { get; set; }

        /// <summary>
        /// When <c>false</c>, explicit markdown hints larger than natural dimensions are clamped down.
        /// </summary>
        public bool AllowUpscale { get; set; }
    }

    /// <summary>
    /// Selects image fitting behavior for markdown conversion.
    /// </summary>
    public enum WordMarkdownImageFitMode {
        /// <summary>
        /// Do not apply container-based width fitting.
        /// </summary>
        None = 0,
        /// <summary>
        /// Fit to section content width (page width minus margins).
        /// </summary>
        PageContentWidth = 1,
        /// <summary>
        /// Fit to section content width minus structural indentation (quotes/lists).
        /// </summary>
        ContextContentWidth = 2
    }

    /// <summary>
    /// Controls ordering between markdown size hints and layout constraints.
    /// </summary>
    public enum WordMarkdownImageHintPrecedence {
        /// <summary>
        /// Apply markdown width/height hints first, then clamp using layout constraints.
        /// </summary>
        MarkdownThenLayout = 0,
        /// <summary>
        /// Start from natural dimensions, then apply markdown hints and final layout clamping.
        /// </summary>
        LayoutThenMarkdown = 1
    }

    /// <summary>
    /// Provides per-image layout diagnostics emitted during markdown conversion.
    /// </summary>
    public sealed class WordMarkdownImageLayoutDiagnostic {
        /// <summary>
        /// Image source path or URL.
        /// </summary>
        public string Source { get; init; } = string.Empty;

        /// <summary>
        /// Logical conversion context (for example block-local, block-remote).
        /// </summary>
        public string Context { get; init; } = string.Empty;

        /// <summary>
        /// Requested width hint from markdown or caller.
        /// </summary>
        public global::OfficeIMO.OfficeLength? RequestedWidth { get; init; }

        /// <summary>
        /// Requested height hint from markdown or caller.
        /// </summary>
        public global::OfficeIMO.OfficeLength? RequestedHeight { get; init; }

        /// <summary>
        /// Natural image width interpreted at 96 DPI when available.
        /// </summary>
        public global::OfficeIMO.OfficeLength? NaturalWidth { get; init; }

        /// <summary>
        /// Natural image height interpreted at 96 DPI when available.
        /// </summary>
        public global::OfficeIMO.OfficeLength? NaturalHeight { get; init; }

        /// <summary>
        /// Effective width limit applied by converter logic.
        /// </summary>
        public global::OfficeIMO.OfficeLength? EffectiveMaxWidth { get; init; }

        /// <summary>
        /// Effective height limit applied by converter logic.
        /// </summary>
        public global::OfficeIMO.OfficeLength? EffectiveMaxHeight { get; init; }

        /// <summary>
        /// Final width selected for insertion.
        /// </summary>
        public global::OfficeIMO.OfficeLength? FinalWidth { get; init; }

        /// <summary>
        /// Final height selected for insertion.
        /// </summary>
        public global::OfficeIMO.OfficeLength? FinalHeight { get; init; }

        /// <summary>
        /// Indicates that at least one layout constraint changed the dimensions.
        /// </summary>
        public bool ScaledByLayout { get; init; }
    }
}
