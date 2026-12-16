using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    /// <summary>
    /// Options controlling Word to HTML conversion.
    /// </summary>
    /// <remarks>
    /// Word to HTML reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null, and formats no culture-dependent values,
    /// so <see cref="OfficeOutputOptions.Culture"/> must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordHtmlExportOptions : OfficeOutputOptions {
        private OfficeHtmlDocumentOptions _documentOutput = new();

        /// <summary>
        /// Creates a trusted editable round-trip export with document structure and private review metadata enabled.
        /// </summary>
        public static WordHtmlExportOptions CreateDocumentRoundTripProfile(OfficeHtmlStyle style = OfficeHtmlStyle.Report) =>
            new WordHtmlExportOptions {
                ExportProfile = WordHtmlExportProfile.DocumentRoundTrip,
                Style = style,
                IncludeListDefinitions = true,
                IncludeParagraphClasses = true,
                IncludeRunClasses = true,
                IncludeComments = true,
                IncludeHeadersAndFooters = true,
                IncludeCustomProperties = true,
                IncludeSectionMetadata = true,
                FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
            };

        /// <summary>
        /// Creates a print-oriented review export with section, header, footer, and generated print styling.
        /// </summary>
        public static WordHtmlExportOptions CreatePrintReviewProfile(OfficeHtmlStyle style = OfficeHtmlStyle.WordLike) =>
            new WordHtmlExportOptions {
                ExportProfile = WordHtmlExportProfile.PrintReview,
                Style = style,
                IncludeComments = true,
                IncludeHeadersAndFooters = true,
                IncludeCustomProperties = true,
                IncludeSectionMetadata = true,
                FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
            };

        /// <summary>The kind of output the document is written as; written to the HTML so importers recognize it.</summary>
        public WordHtmlExportProfile ExportProfile { get; set; }

        /// <summary>
        /// The HTML document around the content: shell, title, language, stylesheet delivery, body class and line ending. Without a
        /// title the document's own title is used, then its first heading; without a language, the document's language.
        /// </summary>
        public OfficeHtmlDocumentOptions DocumentOutput {
            get => _documentOutput;
            set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>
        /// Built-in stylesheet written when <see cref="OfficeHtmlDocumentOptions.DefaultStyles"/> is on. For a semantic document
        /// without a <see cref="Theme"/>, WordLike leaves tables as the Word document formats them; the other styles format them too.
        /// </summary>
        public OfficeHtmlStyle Style { get; set; } = OfficeHtmlStyle.WordLike;

        /// <summary>Colors and fonts that replace the ones of <see cref="Style"/>. Null keeps the stylesheet's own.</summary>
        public OfficeTheme? Theme { get; set; }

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
        /// review without claiming browser reconstruction of Word's floating-layout algorithm. Defaults to true.
        /// </summary>
        public bool IncludeDrawingReviewMetadata { get; set; } = true;

        /// <summary>Maximum Open XML elements inspected during export. Defaults to 1,000,000.</summary>
        public long MaxDocumentElements { get; set; } = 1_000_000;

        /// <summary>Maximum bytes embedded for one image. Defaults to 64 MiB.</summary>
        public long MaxEmbeddedImageBytes { get; set; } = 64L * 1024 * 1024;

        /// <summary>Maximum aggregate image bytes embedded into one HTML result. Defaults to 256 MiB.</summary>
        public long MaxTotalEmbeddedImageBytes { get; set; } = 256L * 1024 * 1024;

        /// <summary>Maximum aggregate bytes read from embedded documents, including nested chunks. Defaults to 64 MiB.</summary>
        public long MaxTotalEmbeddedDocumentBytes { get; set; } = 64L * 1024 * 1024;

        /// <summary>Maximum generated HTML characters. Defaults to 64 million.</summary>
        public long MaxOutputCharacters { get; set; } = 64_000_000;

        /// <summary>
        /// Maximum nested table depth exported from a Word document. Text boxes count as a level too, together with the
        /// tables around and inside them. The default is 128.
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
        /// Writes run font information as inline styles. Defaults to true.
        /// </summary>
        public bool IncludeFontStyles { get; set; } = true;

        /// <summary>
        /// Writes list style information. Defaults to true.
        /// </summary>
        public bool IncludeListStyles { get; set; } = true;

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
        /// Writes paragraph spacing as inline styles. Defaults to true.
        /// </summary>
        public bool IncludeParagraphSpacingStyles { get; set; } = true;

        /// <summary>
        /// Writes paragraph indentation as inline styles. Defaults to true.
        /// </summary>
        public bool IncludeParagraphIndentationStyles { get; set; } = true;

        /// <summary>
        /// When true, footnotes are exported to HTML. Set to false to omit footnotes.
        /// </summary>
        public bool IncludeFootnotes { get; set; } = true;

        /// <summary>
        /// When true, endnotes are exported to HTML. Set to false to omit endnotes.
        /// </summary>
        public bool IncludeEndnotes { get; set; } = true;

        /// <summary>
        /// When true, Word comments are exported as linked HTML references and a comments section.
        /// Default is false so review metadata is not exposed unless requested.
        /// </summary>
        public bool IncludeComments { get; set; }

        /// <summary>
        /// When true, Word section headers and footers are exported as semantic HTML
        /// <c>header</c> and <c>footer</c> regions with section/type metadata.
        /// Default is false to preserve the legacy body-only output.
        /// </summary>
        public bool IncludeHeadersAndFooters { get; set; }

        /// <summary>
        /// When true, custom document properties are exported as typed HTML meta tags.
        /// Default is false so callers explicitly choose whether custom metadata is browser-visible.
        /// </summary>
        public bool IncludeCustomProperties { get; set; }

        /// <summary>
        /// When true, wraps exported document content in per-section <c>section</c>
        /// elements that draw each Word page: its size, orientation, margins and page borders,
        /// with print rules for the page size in the default styles of a whole document.
        /// Default is false, for flat body output.
        /// </summary>
        public bool IncludeSectionMetadata { get; set; }

        /// <summary>
        /// When true, emits table column width metadata as HTML <c>colgroup</c>
        /// and <c>col</c> elements when the Word table exposes usable column widths. Defaults to true.
        /// </summary>
        public bool IncludeTableColumnGroups { get; set; } = true;

        /// <summary>
        /// How images are written. <see cref="OfficeImageExportMode.Auto"/>, the default, and
        /// <see cref="OfficeImageExportMode.Embedded"/> write them into the HTML; <see cref="OfficeImageExportMode.Files"/> writes image
        /// files and links them. Other values are rejected. Images linked from outside the document keep their own address.
        /// </summary>
        public OfficeImageExportMode ImageExportMode { get; set; }

        /// <summary>
        /// Optional callback that stores or maps a document image and returns its HTML source URL,
        /// for example after writing the image's bytes to your own storage. It is called for every
        /// image stored directly in the document. Images in embedded documents and null results
        /// use <see cref="ImageExportMode"/>.
        /// Returned URLs must be web, relative or data URLs; others are rejected and reported.
        /// </summary>
        public Func<WordImage, string?>? ImageSourceResolver { get; set; }

        /// <summary>
        /// Folder for image files. When null, a path save uses an <c>.assets</c> folder beside the HTML file. Text and stream output
        /// need a folder to write image files, and link them by file name.
        /// </summary>
        public string? ImageDirectory { get; set; }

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

        internal OfficeIMO.Html.HtmlDiagnosticReport ConversionReport { get; } = new OfficeIMO.Html.HtmlDiagnosticReport();

        /// <summary>Path from the saved HTML file to the image files, set by path saves.</summary>
        internal string? ImagePathPrefix { get; set; }

        /// <summary>Start of every image file name. A folder the caller shares between documents gets the HTML file's name in it.</summary>
        internal string ImageFileNamePrefix { get; set; } = "image";

        /// <summary>How many embedded Word documents (<c>w:altChunk</c>) enclose the one being converted. Not copied by <see cref="Clone"/>.</summary>
        internal int AltChunkDepth { get; set; }

        internal sealed class EmbeddedDocumentBudget {
            internal long Bytes;
            internal long Elements;
            internal WordLoadOptions? LoadOptions;
        }

        internal EmbeddedDocumentBudget ChunkBudget { get; set; } = new();

        /// <summary>
        /// Image bytes already embedded in the page when an embedded Word document is converted into it, and the total once
        /// it is. Not copied by <see cref="Clone"/>.
        /// </summary>
        internal long EmbeddedImageBytes { get; set; }

        /// <summary>Creates an independent copy.</summary>
        public WordHtmlExportOptions Clone() => (WordHtmlExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = new WordHtmlExportOptions {
                ExportProfile = ExportProfile,
                DocumentOutput = DocumentOutput.Clone(),
                Style = Style,
                Theme = Theme,
                TrackedChangePolicy = TrackedChangePolicy,
                FieldPolicy = FieldPolicy,
                ContentControlPolicy = ContentControlPolicy,
                IncludeDrawingReviewMetadata = IncludeDrawingReviewMetadata,
                MaxDocumentElements = MaxDocumentElements,
                MaxTotalEmbeddedDocumentBytes = MaxTotalEmbeddedDocumentBytes,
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
                IncludeFootnotes = IncludeFootnotes,
                IncludeEndnotes = IncludeEndnotes,
                IncludeComments = IncludeComments,
                IncludeHeadersAndFooters = IncludeHeadersAndFooters,
                IncludeCustomProperties = IncludeCustomProperties,
                IncludeSectionMetadata = IncludeSectionMetadata,
                IncludeTableColumnGroups = IncludeTableColumnGroups,
                ImageExportMode = ImageExportMode,
                ImageSourceResolver = ImageSourceResolver,
                ImageDirectory = ImageDirectory,
                ImagePathPrefix = ImagePathPrefix,
                ImageFileNamePrefix = ImageFileNamePrefix
            };
            foreach (var tag in AdditionalMetaTags) copy.AdditionalMetaTags.Add(tag);
            foreach (var tag in AdditionalLinkTags) copy.AdditionalLinkTags.Add(tag);
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Word to HTML");
            if (Progress != null) throw new ArgumentException("Word to HTML reports no progress, so Progress must stay null.", nameof(Progress));
            if (!Enum.IsDefined(typeof(WordHtmlExportProfile), ExportProfile)) throw new ArgumentOutOfRangeException(nameof(ExportProfile));
            if (!Enum.IsDefined(typeof(OfficeHtmlStyle), Style)) throw new ArgumentOutOfRangeException(nameof(Style));
            if (ImageExportMode is not (OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded or OfficeImageExportMode.Files))
                throw new ArgumentOutOfRangeException(nameof(ImageExportMode), ImageExportMode, "Word to HTML writes images as Auto, Embedded or Files.");
            if (MaxTotalEmbeddedDocumentBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxTotalEmbeddedDocumentBytes));
            if (MaxDocumentElements < 1) throw new ArgumentOutOfRangeException(nameof(MaxDocumentElements));
            if (MaxEmbeddedImageBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxEmbeddedImageBytes));
            if (MaxTotalEmbeddedImageBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxTotalEmbeddedImageBytes));
            if (MaxOutputCharacters < 1) throw new ArgumentOutOfRangeException(nameof(MaxOutputCharacters));
            if (MaxEquationNestingDepth < 1 || MaxEquationNestingDepth > WordMath.DefaultMaximumProjectionDepth) {
                throw new ArgumentOutOfRangeException(nameof(MaxEquationNestingDepth), MaxEquationNestingDepth,
                    "The equation nesting limit must be between 1 and " + WordMath.DefaultMaximumProjectionDepth + ".");
            }
            if (!Enum.IsDefined(typeof(WordTrackedChangeExportPolicy), TrackedChangePolicy)) throw new ArgumentOutOfRangeException(nameof(TrackedChangePolicy));
            if (!Enum.IsDefined(typeof(WordFieldExportPolicy), FieldPolicy)) throw new ArgumentOutOfRangeException(nameof(FieldPolicy));
            if (!Enum.IsDefined(typeof(WordContentControlExportPolicy), ContentControlPolicy)) throw new ArgumentOutOfRangeException(nameof(ContentControlPolicy));
            DocumentOutput.Validate();
        }

        /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
        internal static WordHtmlExportOptions CreateEffective(WordHtmlExportOptions? options, string? path = null) {
            WordHtmlExportOptions effective = options?.Clone() ?? new WordHtmlExportOptions();
            effective.Validate();
            OfficeHtmlStylesheetFile.Bind(effective.DocumentOutput, path, effective.FileConflict);
            if (effective.ImageExportMode != OfficeImageExportMode.Files) return effective;
            if (path != null) {
                string folder = Path.GetDirectoryName(Path.GetFullPath(path))!;
                string name = Path.GetFileNameWithoutExtension(path);
                if (string.IsNullOrWhiteSpace(effective.ImageDirectory)) effective.ImageDirectory = Path.Combine(folder, name + ".assets");
                else effective.ImageFileNamePrefix = name + "-image";
                effective.ImagePathPrefix = GetRelativeAddress(folder, Path.GetFullPath(effective.ImageDirectory!));
            } else if (string.IsNullOrWhiteSpace(effective.ImageDirectory)) {
                throw new ArgumentException("Text and stream output need an ImageDirectory to write image files.", nameof(options));
            }
            return effective;
        }

        private static string GetRelativeAddress(string folder, string directory) {
            var from = new Uri(folder.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar);
            var to = new Uri(directory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar);
            return from.MakeRelativeUri(to).ToString();
        }
    }
}
