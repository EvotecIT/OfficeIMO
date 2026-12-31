using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    /// <summary>Chooses editable reconstruction or rendered page appearances in Word.</summary>
    public enum WordPdfImportMode {
        /// <summary>Reconstructs supported text, tables, links, and images as editable Word content.</summary>
        EditableContent = 0,
        /// <summary>Embeds one rendered image per page; text and interactive objects are not editable.</summary>
        VisualPages = 1
    }

    /// <summary>How PDF images reach the editable Word document.</summary>
    public enum PdfWordImageImport {
        /// <summary>Embeds images as native Word pictures. An image that cannot be embedded is listed in the conversion report.</summary>
        Embedded = 0,
        /// <summary>Embeds images as native Word pictures and writes an editable placeholder paragraph for each image that cannot be embedded.</summary>
        EmbeddedWithPlaceholders = 1,
        /// <summary>Writes an editable placeholder paragraph for every image instead of its pixels.</summary>
        Placeholders = 2,
        /// <summary>Leaves images out. Each omitted image is listed in the conversion report.</summary>
        None = 3
    }

    /// <summary>Where embedded PDF images sit in the editable Word document.</summary>
    public enum PdfWordImagePlacement {
        /// <summary>
        /// Inline in reading order at the size the image has on the PDF page, so reflowed text never runs under it. Images painted
        /// behind source text, such as backgrounds and panels, keep their page position behind the text.
        /// </summary>
        Inline = 0,
        /// <summary>Inline in reading order at the image's own pixel size.</summary>
        InlineIntrinsicSize = 1,
        /// <summary>
        /// Floating at the position and size the image has on the PDF page. Images on rotated pages or with unsupported transforms
        /// stay inline.
        /// </summary>
        Positioned = 2,
        /// <summary>Floating at the position the image has on the PDF page, at the image's own pixel size.</summary>
        PositionedIntrinsicSize = 3
    }

    /// <summary>The order in which reconstructed page content is written.</summary>
    public enum PdfWordReadingOrder {
        /// <summary>The shared logical reading order, which accounts for crop boxes, page rotation and columns.</summary>
        Logical = 0,
        /// <summary>The earlier top-to-bottom page sort, kept for callers that depend on its order.</summary>
        TopToBottom = 1
    }

    /// <summary>
    /// Options for importing PDF content as editable Word objects or rendered page images.
    /// </summary>
    /// <remarks>
    /// The default editable mode reconstructs content through the first-party logical PDF reader. It preserves
    /// supported metadata, page breaks, headings, paragraphs, list items, logical tables, and source
    /// placeholders. VisualPages instead embeds managed-rendered page appearances at their physical page sizes;
    /// image quality depends on <see cref="PageImages"/> and the PDF renderer's supported content.
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits both the rendered page images and the saved Word file.
    /// The conversion reports no progress and formats no culture-dependent values, so
    /// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class PdfWordExportOptions : OfficeOutputOptions {
        /// <summary>Default for <see cref="MaxPages"/>: 100 pages.</summary>
        public static int DefaultMaxPages => 100;

        /// <summary>Default for <see cref="MaxImageTextOverlapComparisons"/>: one million comparisons.</summary>
        public static long DefaultMaxImageTextOverlapComparisons => 1_000_000L;

        /// <summary>Default <see cref="OfficeImageExportOptions.Scale"/> of <see cref="PageImages"/>: 1.5, which renders at 144 DPI.</summary>
        public const double DefaultPageImageScale = 1.5D;

        private PdfCore.PdfLoadOptions _readOptions = new();
        private PdfCore.PdfImageExportOptions _pageImages = CreateDefaultPageImages();

        /// <summary>Import strategy. Editable reconstruction remains the default.</summary>
        public WordPdfImportMode Mode { get; set; } = WordPdfImportMode.EditableContent;

        /// <summary>
        /// Raster settings for rendered pages. VisualPages renders every page with them; EditableContent uses only their
        /// <see cref="OfficeImageExportOptions.Scale"/> for vector drawings such as charts, kept between 0.75 and 3 (72 to 288 DPI).
        /// Defaults to <see cref="DefaultPageImageScale"/> with the other values of <see cref="PdfCore.PdfImageExportOptions"/>.
        /// </summary>
        /// <remarks>
        /// The shared settings of these options (<see cref="OfficeOutputOptions.LossPolicy"/>, <see cref="OfficeOutputOptions.MaxOutputBytes"/>
        /// and the rest) come from this object for the whole call. Pages are selected with <see cref="PdfCore.PdfLoadOptions.PageSelector"/>
        /// on <see cref="ReadOptions"/> and limited by <see cref="MaxPages"/>, so <see cref="OfficeImageExportOptions.PageSelector"/> must stay null
        /// and <see cref="OfficeImageExportOptions.MaxOutputs"/> at its default. The format must be PNG or JPEG, and
        /// <see cref="PdfCore.PdfImageExportOptions.ContinueOnError"/> must stay false because a page that cannot be rendered stops the import.
        /// </remarks>
        public PdfCore.PdfImageExportOptions PageImages {
            get => _pageImages;
            set => _pageImages = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>
        /// Maximum source pages one import reads, in either mode. A selection with more pages throws. Defaults to
        /// <see cref="DefaultMaxPages"/>.
        /// </summary>
        public int MaxPages { get; set; } = DefaultMaxPages;

        /// <summary>
        /// Maximum image versus text-span comparisons during editable import. Defaults to <see cref="DefaultMaxImageTextOverlapComparisons"/>.
        /// </summary>
        public long MaxImageTextOverlapComparisons { get; set; } = DefaultMaxImageTextOverlapComparisons;

        /// <summary>Creates an appearance-preserving profile using rendered page images.</summary>
        public static PdfWordExportOptions CreateVisualPages() => new PdfWordExportOptions { Mode = WordPdfImportMode.VisualPages };

        /// <summary>Cancellation observed at page and import-item boundaries. Set on the call's copy.</summary>
        internal CancellationToken CancellationToken { get; set; }

        /// <summary>
        /// Semantic-read settings (page selection, pipeline and profile) used when importing an opened <see cref="PdfCore.PdfDocument"/>.
        /// Pages are parsed with the settings the document was opened with. This setting is ignored when the source is already a
        /// <see cref="PdfCore.PdfDocumentReadResult"/>.
        /// </summary>
        public PdfCore.PdfLoadOptions ReadOptions {
            get => _readOptions;
            set => _readOptions = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Whether PDF Info dictionary metadata should be copied into Word built-in properties.</summary>
        public bool IncludeMetadata { get; set; } = true;

        /// <summary>Whether source PDF page transitions should be represented by Word page breaks.</summary>
        public bool PreservePageBreaks { get; set; } = true;

        /// <summary>
        /// Whether editable output should create page sections with the physical width and height of each source PDF page.
        /// This avoids silently converting A4, landscape, or mixed-size PDFs to Word's default Letter page size.
        /// </summary>
        public bool PreserveSourcePageSize { get; set; } = true;

        /// <summary>
        /// Uniform page margin used by source-sized editable sections. Must not be negative. The narrow default of half an
        /// inch leaves enough flow space for dense business documents while retaining a printable margin.
        /// </summary>
        public OfficeLength EditablePageMargin { get; set; } = OfficeLength.Points(36D);

        /// <summary>
        /// Whether imported PDF paragraphs and headings should suppress Word's style-level before/after spacing.
        /// When false (the default), reflowed paragraphs keep the document style's spacing so they read as separate
        /// paragraphs, but no more space below them than the page shows where that is less than 6 points. Table cells, list items and image paragraphs are always compact.
        /// </summary>
        public bool PreserveCompactSourceSpacing { get; set; }

        /// <summary>Whether empty PDF pages should produce an empty Word paragraph when page breaks are preserved.</summary>
        public bool IncludeEmptyPages { get; set; }

        /// <summary>Whether logical heading lines should be imported as Word heading paragraphs.</summary>
        public bool ImportHeadings { get; set; } = true;

        /// <summary>Whether grouped logical paragraphs should be imported as Word paragraphs.</summary>
        public bool ImportParagraphs { get; set; } = true;

        /// <summary>
        /// Whether running headers and footers become Word headers and footers, with page numbers as fields. This covers text
        /// repeated at the page edges and header or footer text a tagged PDF marks as an artifact. When false, repeated
        /// text stays in the page body and artifact text is left out and reported, unless the read options include it. Needs <see cref="ImportParagraphs"/>.
        /// </summary>
        public bool ImportHeadersAndFooters { get; set; } = true;

        /// <summary>The order in which page content is written. Defaults to <see cref="PdfWordReadingOrder.Logical"/>.</summary>
        public PdfWordReadingOrder ReadingOrder { get; set; }

        /// <summary>Whether logical list items should be imported as editable Word list items.</summary>
        public bool ImportLists { get; set; } = true;

        /// <summary>Whether logical PDF tables should be imported as editable Word tables.</summary>
        public bool ImportTables { get; set; } = true;

        /// <summary>Whether safe URI link annotations should be imported as editable Word hyperlinks.</summary>
        public bool ImportUriLinks { get; set; } = true;

        /// <summary>Whether supported PDF internal destination links should be imported as Word bookmark hyperlinks.</summary>
        public bool ImportInternalLinks { get; set; } = true;

        /// <summary>Prefix used for generated Word bookmarks that represent imported PDF pages and named destinations.</summary>
        public string BookmarkPrefix { get; set; } = "OfficeIMO_Pdf";

        /// <summary>Absolute URI schemes allowed when creating active Word hyperlinks from PDF URI annotations.</summary>
        public ISet<string> AllowedHyperlinkUriSchemes { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            Uri.UriSchemeHttp,
            Uri.UriSchemeHttps,
            Uri.UriSchemeMailto
        };

        /// <summary>
        /// How PDF images, and vector drawings rendered as pictures, reach the document. Defaults to
        /// <see cref="PdfWordImageImport.Embedded"/>; images never add placeholder text unless a placeholder mode is chosen.
        /// </summary>
        public PdfWordImageImport ImageImport { get; set; }

        /// <summary>Where embedded images sit. Defaults to <see cref="PdfWordImagePlacement.Inline"/>.</summary>
        public PdfWordImagePlacement ImagePlacement { get; set; }

        /// <summary>Whether AcroForm widgets should be represented by editable placeholder paragraphs.</summary>
        public bool IncludeFormFieldPlaceholders { get; set; } = true;

        /// <summary>Maximum body rows to import per detected table. Null imports all rows; a value must be positive.</summary>
        public int? MaxTableRows { get; set; }

        /// <summary>Word table style applied to imported PDF tables.</summary>
        public WordTableStyle TableStyle { get; set; } = WordTableStyle.TableGrid;

        /// <summary>When true, tables with inferred column headers repeat the first row at the top of each Word page.</summary>
        public bool RepeatHeaderRows { get; set; } = true;

        /// <summary>When true, imported tables use the full content width while preserving detected PDF column proportions.</summary>
        public bool FitTablesToPageWidth { get; set; } = true;

        /// <summary>When true, body cells in inferred numeric PDF columns are right-aligned in the generated Word tables.</summary>
        public bool AlignNumericColumns { get; set; } = true;

        /// <summary>Paragraph text written when no supported PDF content is detected, keeping the produced document meaningful.</summary>
        public string EmptyDocumentMessage { get; set; } = "No supported PDF content detected.";

        internal PdfCore.PdfConversionReport Report { get; } = new PdfCore.PdfConversionReport();

        internal bool EmbedsImages => ImageImport is PdfWordImageImport.Embedded or PdfWordImageImport.EmbeddedWithPlaceholders;

        internal bool WritesImagePlaceholders => ImageImport is PdfWordImageImport.EmbeddedWithPlaceholders or PdfWordImageImport.Placeholders;

        internal bool ImportsImages => ImageImport != PdfWordImageImport.None;

        internal bool KeepsImageSourceSize => ImagePlacement is PdfWordImagePlacement.Inline or PdfWordImagePlacement.Positioned;

        internal bool PositionsImages => ImagePlacement is PdfWordImagePlacement.Positioned or PdfWordImagePlacement.PositionedIntrinsicSize;

        /// <summary>Creates an import profile that reconstructs only detected PDF tables.</summary>
        public static PdfWordExportOptions CreateTablesOnly() => new PdfWordExportOptions {
            IncludeMetadata = false,
            PreservePageBreaks = false,
            IncludeEmptyPages = false,
            ImportHeadings = false,
            ImportParagraphs = false,
            ImportLists = false,
            ImportTables = true,
            ImportUriLinks = false,
            ImportInternalLinks = false,
            ImageImport = PdfWordImageImport.None,
            IncludeFormFieldPlaceholders = false,
            EmptyDocumentMessage = "No PDF tables detected."
        };

        /// <summary>Creates an independent copy of these settings, including <see cref="PageImages"/>. Never validates.</summary>
        public PdfWordExportOptions Clone() => (PdfWordExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = new PdfWordExportOptions {
                Mode = Mode,
                PageImages = PageImages.Clone(),
                MaxPages = MaxPages,
                MaxImageTextOverlapComparisons = MaxImageTextOverlapComparisons,
                ReadOptions = ReadOptions.Clone(),
                IncludeMetadata = IncludeMetadata,
                PreservePageBreaks = PreservePageBreaks,
                PreserveSourcePageSize = PreserveSourcePageSize,
                EditablePageMargin = EditablePageMargin,
                PreserveCompactSourceSpacing = PreserveCompactSourceSpacing,
                IncludeEmptyPages = IncludeEmptyPages,
                ImportHeadings = ImportHeadings,
                ImportParagraphs = ImportParagraphs,
                ImportHeadersAndFooters = ImportHeadersAndFooters,
                ReadingOrder = ReadingOrder,
                ImportLists = ImportLists,
                ImportTables = ImportTables,
                ImportUriLinks = ImportUriLinks,
                ImportInternalLinks = ImportInternalLinks,
                BookmarkPrefix = BookmarkPrefix,
                ImageImport = ImageImport,
                ImagePlacement = ImagePlacement,
                IncludeFormFieldPlaceholders = IncludeFormFieldPlaceholders,
                MaxTableRows = MaxTableRows,
                TableStyle = TableStyle,
                RepeatHeaderRows = RepeatHeaderRows,
                FitTablesToPageWidth = FitTablesToPageWidth,
                AlignNumericColumns = AlignNumericColumns,
                EmptyDocumentMessage = EmptyDocumentMessage
            };
            copy.AllowedHyperlinkUriSchemes.Clear();
            foreach (string scheme in AllowedHyperlinkUriSchemes) copy.AllowedHyperlinkUriSchemes.Add(scheme);
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Word");
            if (Progress != null) throw new ArgumentException("PDF to Word conversion reports no progress, so Progress must stay null.", nameof(Progress));
#pragma warning disable CA2263 // Generic Enum.IsDefined is unavailable on netstandard2.0.
            if (!Enum.IsDefined(typeof(WordPdfImportMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
            if (!Enum.IsDefined(typeof(PdfWordImageImport), ImageImport)) throw new ArgumentOutOfRangeException(nameof(ImageImport));
            if (!Enum.IsDefined(typeof(PdfWordImagePlacement), ImagePlacement)) throw new ArgumentOutOfRangeException(nameof(ImagePlacement));
            if (!Enum.IsDefined(typeof(PdfWordReadingOrder), ReadingOrder)) throw new ArgumentOutOfRangeException(nameof(ReadingOrder));
#pragma warning restore CA2263
            if (MaxPages < 1) throw new ArgumentOutOfRangeException(nameof(MaxPages), MaxPages, "The page limit must be positive.");
            if (MaxImageTextOverlapComparisons < 1L) {
                throw new ArgumentOutOfRangeException(nameof(MaxImageTextOverlapComparisons), MaxImageTextOverlapComparisons, "The comparison limit must be positive.");
            }
            if (MaxTableRows is < 1) throw new ArgumentOutOfRangeException(nameof(MaxTableRows), MaxTableRows, "The table row limit must be positive; use null to import all rows.");
            if (EditablePageMargin < OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(EditablePageMargin), EditablePageMargin, "The editable page margin must not be negative.");
            }
            if (BookmarkPrefix == null) throw new ArgumentNullException(nameof(BookmarkPrefix));
            if (EmptyDocumentMessage == null) throw new ArgumentNullException(nameof(EmptyDocumentMessage));
            ValidatePageImages(PageImages, nameof(PageImages));
            PageImages.RejectContinueOnError();
        }

        /// <summary>The copy an entry point works on: the shared settings apply to <see cref="PageImages"/> too, and the copy is validated.</summary>
        internal static PdfWordExportOptions CreateEffective(PdfWordExportOptions? options) {
            PdfWordExportOptions effective = (options ?? new PdfWordExportOptions()).Clone();
            effective.CopyOutputOptionsTo(effective.PageImages);
            effective.Validate();
            return effective;
        }

        internal static void ValidatePageImages(PdfCore.PdfImageExportOptions pageImages, string name) {
            pageImages.Validate();
            if (pageImages.Format is not (OfficeImageExportFormat.Png or OfficeImageExportFormat.Jpeg)) {
                throw new ArgumentException("Rendered pages are embedded as pictures, so the page image format must be PNG or JPEG.", name);
            }
            if (pageImages.PageSelector != null) {
                throw new ArgumentException("Select pages with ReadOptions.PageSelector instead of the page image selector.", name);
            }
            if (pageImages.HasMaxOutputs) {
                throw new ArgumentException("Limit the rendered pages with MaxPages instead of the page image output limit.", name);
            }
        }

        private static PdfCore.PdfImageExportOptions CreateDefaultPageImages() => new PdfCore.PdfImageExportOptions {
            Scale = DefaultPageImageScale
        };
    }
}
