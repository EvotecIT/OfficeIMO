using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    /// <summary>
    /// Options controlling Word to HTML conversion.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordHtmlExportOptions {
        /// <summary>Rejects a converted target when completed stages report fidelity loss.</summary>
        public bool FailOnLoss { get; set; }

        private WordHtmlExportProfile _exportProfile = WordHtmlExportProfile.SemanticDocument;
        private OfficeHtmlDocumentOptions _documentOutput = new() {
            Title = null,
            Language = null,
            Theme = OfficeVisualThemeKind.WordLike,
            IncludeDefaultStyles = true,
            BodyClass = "officeimo-html officeimo-word-html"
        };

        /// <summary>
        /// Creates a readable semantic-document export with shared OfficeIMO document styling.
        /// </summary>
        public static WordHtmlExportOptions CreateSemanticDocumentProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.WordLike) =>
            new WordHtmlExportOptions {
                ExportProfile = WordHtmlExportProfile.SemanticDocument,
                Theme = theme,
                IncludeDefaultCss = true,
                UseSharedDocumentShell = true,
                IncludeFontStyles = true,
                IncludeListStyles = true,
                IncludeParagraphSpacingStyles = true,
                IncludeParagraphIndentationStyles = true,
                IncludeTableColumnGroups = true,
                IncludeDrawingReviewMetadata = true,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup,
                FieldPolicy = WordFieldExportPolicy.VisibleResult
            };

        /// <summary>
        /// Creates a trusted editable round-trip export with document structure and private review metadata enabled.
        /// </summary>
        public static WordHtmlExportOptions CreateDocumentRoundTripProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.Report) =>
            new WordHtmlExportOptions {
                ExportProfile = WordHtmlExportProfile.DocumentRoundTrip,
                Theme = theme,
                IncludeDefaultCss = true,
                UseSharedDocumentShell = true,
                IncludeFontStyles = true,
                IncludeListStyles = true,
                IncludeListDefinitions = true,
                IncludeParagraphClasses = true,
                IncludeRunClasses = true,
                IncludeParagraphSpacingStyles = true,
                IncludeParagraphIndentationStyles = true,
                ExportComments = true,
                ExportHeadersAndFooters = true,
                IncludeCustomProperties = true,
                IncludeSectionMetadata = true,
                IncludeTableColumnGroups = true,
                IncludeDrawingReviewMetadata = true,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup,
                FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
            };

        /// <summary>
        /// Creates a print-oriented review export with section, header, footer, and generated print styling.
        /// </summary>
        public static WordHtmlExportOptions CreatePrintReviewProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.WordLike) =>
            new WordHtmlExportOptions {
                ExportProfile = WordHtmlExportProfile.PrintReview,
                Theme = theme,
                IncludeDefaultCss = true,
                UseSharedDocumentShell = true,
                IncludeFontStyles = true,
                IncludeListStyles = true,
                IncludeParagraphSpacingStyles = true,
                IncludeParagraphIndentationStyles = true,
                ExportComments = true,
                ExportHeadersAndFooters = true,
                IncludeCustomProperties = true,
                IncludeSectionMetadata = true,
                IncludeTableColumnGroups = true,
                IncludeDrawingReviewMetadata = true,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup,
                FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
            };

        /// <summary>Named Word-to-HTML fidelity contract represented by this export.</summary>
        public WordHtmlExportProfile ExportProfile {
            get => _exportProfile;
            set {
                if (!Enum.IsDefined(typeof(WordHtmlExportProfile), value)) {
                    throw new ArgumentOutOfRangeException(nameof(value), value, "Word HTML export profile is not supported.");
                }
                _exportProfile = value;
            }
        }

        /// <summary>
        /// Compatibility bridge to the former cross-format profile enum. New code should use
        /// <see cref="ExportProfile"/> so only Word profiles are representable.
        /// </summary>
        public OfficeHtmlConversionProfile Profile {
            get => ExportProfile switch {
                WordHtmlExportProfile.DocumentRoundTrip => OfficeHtmlConversionProfile.WordDocumentRoundTrip,
                WordHtmlExportProfile.PrintReview => OfficeHtmlConversionProfile.WordPrintReview,
                _ => OfficeHtmlConversionProfile.WordSemanticDocument
            };
            set => ExportProfile = value switch {
                OfficeHtmlConversionProfile.WordSemanticDocument => WordHtmlExportProfile.SemanticDocument,
                OfficeHtmlConversionProfile.WordDocumentRoundTrip => WordHtmlExportProfile.DocumentRoundTrip,
                OfficeHtmlConversionProfile.WordPrintReview => WordHtmlExportProfile.PrintReview,
                _ => throw new ArgumentOutOfRangeException(nameof(value), value, "The selected HTML conversion profile is not a Word profile.")
            };
        }

        /// <summary>Shared engine profile used by the selected Word export lane.</summary>
        public HtmlConversionProfile SharedProfile => ExportProfile switch {
            WordHtmlExportProfile.DocumentRoundTrip => HtmlConversionProfile.Document,
            WordHtmlExportProfile.PrintReview => HtmlConversionProfile.HighFidelityPrint,
            _ => HtmlConversionProfile.Semantic
        };

        /// <summary>Composed document-versus-fragment, theme, title, language, style, and newline settings.</summary>
        public OfficeHtmlDocumentOptions DocumentOutput {
            get => _documentOutput;
            set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Compatibility alias for <see cref="OfficeHtmlDocumentOptions.Theme"/>.</summary>
        public OfficeVisualThemeKind Theme { get => DocumentOutput.Theme; set => DocumentOutput.Theme = value; }

        /// <summary>Optional title override. Null preserves the Word built-in title.</summary>
        public string? Title { get => DocumentOutput.Title; set => DocumentOutput.Title = value; }

        /// <summary>Optional language override. Null preserves the Word document language.</summary>
        public string? Language { get => DocumentOutput.Language; set => DocumentOutput.Language = value; }

        /// <summary>Whether to emit a complete HTML document instead of a fragment.</summary>
        public bool EmitDocumentShell { get => DocumentOutput.EmitDocumentShell; set => DocumentOutput.EmitDocumentShell = value; }

        /// <summary>Newline sequence used between generated document-shell constructs.</summary>
        public string NewLine { get => DocumentOutput.NewLine; set => DocumentOutput.NewLine = value; }

        /// <summary>Tracked-change view projected into static HTML. Defaults to markup, matching the PDF export, so insertions and deletions stay visible.</summary>
        public WordTrackedChangeExportPolicy TrackedChangePolicy { get; set; } = WordTrackedChangeExportPolicy.Markup;

        /// <summary>Field representation used by the static HTML export.</summary>
        public WordFieldExportPolicy FieldPolicy { get; set; } = WordFieldExportPolicy.VisibleResult;

        /// <summary>
        /// Inline content control representation. Defaults to disabled form controls, which HTML import turns back into
        /// content controls. <see cref="WordContentControlExportPolicy.VisibleContent"/> exports the formatted text Word
        /// shows instead, for previews and read-only copies.
        /// </summary>
        public WordContentControlExportPolicy ContentControlPolicy { get; set; } = WordContentControlExportPolicy.FormControls;

        /// <summary>
        /// Emits inert wrap, anchor, crop, transform, and supported picture-effect metadata for
        /// review without claiming browser reconstruction of Word's floating-layout algorithm.
        /// Named export profiles enable this; the compatibility default remains false.
        /// </summary>
        public bool IncludeDrawingReviewMetadata { get; set; }

        /// <summary>Maximum Open XML elements inspected during export. Defaults to 1,000,000.</summary>
        public long MaxDocumentElements { get; set; } = 1_000_000;

        /// <summary>Maximum bytes embedded for one image. Defaults to 64 MiB.</summary>
        public long MaxEmbeddedImageBytes { get; set; } = 64L * 1024 * 1024;

        /// <summary>Maximum aggregate image bytes embedded into one HTML result. Defaults to 256 MiB.</summary>
        public long MaxTotalEmbeddedImageBytes { get; set; } = 256L * 1024 * 1024;

        /// <summary>Maximum generated HTML characters. Defaults to 64 million.</summary>
        public long MaxOutputCharacters { get; set; } = 64_000_000;

        /// <summary>
        /// Maximum nested table depth exported from a Word document. The default is 128.
        /// </summary>
        public int MaxTableNestingDepth { get; set; } = 128;

        /// <summary>
        /// Maximum list nesting depth exported from a Word document. The default is 128.
        /// </summary>
        public int MaxListNestingDepth { get; set; } = 128;

        /// <summary>Maximum OMML equation nesting depth projected to text or MathML. Defaults to and cannot exceed 256.</summary>
        public int MaxEquationNestingDepth { get; set; } = 256;

        /// <summary>
        /// Optional font family applied to created runs during conversion.
        /// </summary>
        public string? FontFamily { get; set; }

        /// <summary>
        /// When true, includes run font information as inline styles.
        /// </summary>
        public bool IncludeFontStyles { get; set; }

        /// <summary>
        /// When set, includes list style information in generated HTML.
        /// </summary>
        public bool IncludeListStyles { get; set; }

        /// <summary>
        /// When true, emits reusable CSS classes and a head stylesheet for Word list definitions.
        /// Default is false to preserve the legacy inline/list-attribute output shape.
        /// </summary>
        public bool IncludeListDefinitions { get; set; }

        /// <summary>
        /// When true, paragraph styles are emitted as CSS classes.
        /// </summary>
        public bool IncludeParagraphClasses { get; set; }

        /// <summary>
        /// When true, run character styles are emitted as CSS classes.
        /// </summary>
        public bool IncludeRunClasses { get; set; }

        /// <summary>
        /// When true, includes run color information as inline styles. Defaults to true for conversion fidelity.
        /// </summary>
        public bool IncludeRunColorStyles { get; set; } = true;

        /// <summary>
        /// When true, includes run highlight information as inline styles. Defaults to true for conversion fidelity.
        /// </summary>
        public bool IncludeRunHighlightStyles { get; set; } = true;

        /// <summary>
        /// When true, includes paragraph spacing information as inline styles.
        /// </summary>
        public bool IncludeParagraphSpacingStyles { get; set; }

        /// <summary>
        /// When true, includes paragraph indentation information as inline styles.
        /// </summary>
        public bool IncludeParagraphIndentationStyles { get; set; }

        /// <summary>
        /// When true, footnotes are exported to HTML. Set to false to omit footnotes.
        /// </summary>
        public bool ExportFootnotes { get; set; } = true;

        /// <summary>
        /// When true, endnotes are exported to HTML. Set to false to omit endnotes.
        /// </summary>
        public bool ExportEndnotes { get; set; } = true;

        /// <summary>
        /// When true, Word comments are exported as linked HTML references and a comments section.
        /// Default is false so review metadata is not exposed unless requested.
        /// </summary>
        public bool ExportComments { get; set; }

        /// <summary>
        /// When true, Word section headers and footers are exported as semantic HTML
        /// <c>header</c> and <c>footer</c> regions with section/type metadata.
        /// Default is false to preserve the legacy body-only output.
        /// </summary>
        public bool ExportHeadersAndFooters { get; set; }

        /// <summary>
        /// When true, custom document properties are exported as typed HTML meta tags.
        /// Default is false so callers explicitly choose whether custom metadata is browser-visible.
        /// </summary>
        public bool IncludeCustomProperties { get; set; }

        /// <summary>
        /// When true, wraps exported document content in per-section <c>section</c>
        /// elements that preserve Word page size, orientation, and margin metadata.
        /// Default is false to preserve the legacy flat body output.
        /// </summary>
        public bool IncludeSectionMetadata { get; set; }

        /// <summary>
        /// When true, emits table column width metadata as HTML <c>colgroup</c>
        /// and <c>col</c> elements when the Word table exposes usable column widths.
        /// Default is false to preserve the legacy row-first table output.
        /// </summary>
        public bool IncludeTableColumnGroups { get; set; }

        /// <summary>
        /// When true (default), embeds images as base64 data URIs. When false, an image takes the
        /// URL <see cref="ImageSourceResolver"/> returns for it, or is written without a source.
        /// The author's local file path is never written.
        /// </summary>
        public bool EmbedImagesAsBase64 { get; set; } = true;

        /// <summary>
        /// Optional callback that stores or maps a document image and returns its HTML source URL,
        /// for example after writing the image's bytes beside the HTML file. It is called for every
        /// image stored in the document; a null result falls back to <see cref="EmbedImagesAsBase64"/>.
        /// Returned URLs must be web, relative or data URLs; others are rejected and reported.
        /// </summary>
        public Func<WordImage, string?>? ImageSourceResolver { get; set; }

        /// <summary>
        /// Additional meta tags to include in the HTML head. Each tuple represents
        /// the <c>name</c> and <c>content</c> attributes of a meta element.
        /// </summary>
        public IList<(string Name, string Content)> AdditionalMetaTags { get; } = new List<(string Name, string Content)>();

        /// <summary>
        /// Additional link tags to include in the HTML head. Each tuple represents
        /// the <c>rel</c> and <c>href</c> attributes of a link element.
        /// </summary>
        public IList<(string Rel, string Href)> AdditionalLinkTags { get; } = new List<(string Rel, string Href)>();

        /// <summary>
        /// Includes the default OfficeIMO theme CSS for readable standalone output. Enabled by default.
        /// Set to false when the host page supplies its own styles.
        /// </summary>
        public bool IncludeDefaultCss { get => DocumentOutput.IncludeDefaultStyles; set => DocumentOutput.IncludeDefaultStyles = value; }

        /// <summary>
        /// Uses the shared responsive, print-aware OfficeIMO document shell when default CSS is included.
        /// Named export profiles enable this automatically. The default is false for legacy output compatibility.
        /// </summary>
        public bool UseSharedDocumentShell { get; set; }

        internal OfficeIMO.Html.HtmlDiagnosticReport ConversionReport { get; } = new OfficeIMO.Html.HtmlDiagnosticReport();

        internal WordHtmlExportOptions CloneForConversion() {
            var clone = new WordHtmlExportOptions {
                FailOnLoss = FailOnLoss,
                ExportProfile = ExportProfile,
                DocumentOutput = DocumentOutput.Clone(),
                TrackedChangePolicy = TrackedChangePolicy,
                FieldPolicy = FieldPolicy,
                ContentControlPolicy = ContentControlPolicy,
                IncludeDrawingReviewMetadata = IncludeDrawingReviewMetadata,
                MaxDocumentElements = MaxDocumentElements,
                MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
                MaxTotalEmbeddedImageBytes = MaxTotalEmbeddedImageBytes,
                MaxOutputCharacters = MaxOutputCharacters,
                MaxTableNestingDepth = MaxTableNestingDepth,
                MaxListNestingDepth = MaxListNestingDepth,
                MaxEquationNestingDepth = MaxEquationNestingDepth,
                FontFamily = FontFamily,
                IncludeFontStyles = IncludeFontStyles,
                IncludeListStyles = IncludeListStyles,
                IncludeListDefinitions = IncludeListDefinitions,
                IncludeParagraphClasses = IncludeParagraphClasses,
                IncludeRunClasses = IncludeRunClasses,
                IncludeRunColorStyles = IncludeRunColorStyles,
                IncludeRunHighlightStyles = IncludeRunHighlightStyles,
                IncludeParagraphSpacingStyles = IncludeParagraphSpacingStyles,
                IncludeParagraphIndentationStyles = IncludeParagraphIndentationStyles,
                ExportFootnotes = ExportFootnotes,
                ExportEndnotes = ExportEndnotes,
                ExportComments = ExportComments,
                ExportHeadersAndFooters = ExportHeadersAndFooters,
                IncludeCustomProperties = IncludeCustomProperties,
                IncludeSectionMetadata = IncludeSectionMetadata,
                IncludeTableColumnGroups = IncludeTableColumnGroups,
                EmbedImagesAsBase64 = EmbedImagesAsBase64,
                ImageSourceResolver = ImageSourceResolver,
                UseSharedDocumentShell = UseSharedDocumentShell
            };
            foreach (var tag in AdditionalMetaTags) clone.AdditionalMetaTags.Add(tag);
            foreach (var tag in AdditionalLinkTags) clone.AdditionalLinkTags.Add(tag);
            return clone;
        }
    }
}
