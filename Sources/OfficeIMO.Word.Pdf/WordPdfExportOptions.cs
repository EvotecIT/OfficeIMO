using PdfCore = OfficeIMO.Pdf;
using DrawingCore = OfficeIMO.Drawing;

namespace OfficeIMO.Word.Pdf {
    /// <summary>
    /// Options controlling first-party OfficeIMO PDF export.
    /// </summary>
    /// <remarks>
    /// PDF writer settings, including the body font, the host-resource policy, text fallbacks, document metadata and the
    /// page theme, live on <see cref="PdfOptions"/>. <see cref="OfficeOutputOptions.LossPolicy"/> is the only loss switch
    /// and <see cref="OfficeOutputOptions.MaxOutputBytes"/> the only output byte limit. Word to PDF formats no
    /// culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
    /// <see cref="OfficeOutputOptions.Progress"/> must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordPdfExportOptions : OfficeOutputOptions {
        private global::OfficeIMO.OfficeChartRenderOptions _chartRendering = new global::OfficeIMO.OfficeChartRenderOptions();

        /// <summary>How native charts are drawn, including what happens to formatting the chart renderer cannot reproduce exactly.</summary>
        public global::OfficeIMO.OfficeChartRenderOptions ChartRendering {
            get => _chartRendering;
            set => _chartRendering = value ?? throw new ArgumentNullException(nameof(value));
        }

        internal CancellationToken CancellationToken { get; set; }
        internal WordDocument? ConversionSource { get; set; }

        /// <summary>Writes page labels, including layout page-number labels, so field pagination can read displayed page numbers. Labels do not change the layout.</summary>
        internal bool IncludeLayoutPageLabels { get; set; }

        /// <summary>Default maximum images collected from one paragraph (1,000).</summary>
        public static int DefaultMaxImagesPerParagraph => 1_000;

        /// <summary>Maximum images collected from one Word paragraph during PDF export. Must be positive.</summary>
        public int MaxImagesPerParagraph { get; set; } = DefaultMaxImagesPerParagraph;

        /// <summary>Default maximum paragraphs in the main document story (1,000,000).</summary>
        public static int DefaultMaxParagraphs => 1_000_000;

        /// <summary>Maximum paragraphs in the main document story, table cells included. A larger document is refused before conversion starts. Must be positive.</summary>
        public int MaxParagraphs { get; set; } = DefaultMaxParagraphs;

        private PdfCore.PdfCreateOptions _pdfOptions = new PdfCore.PdfCreateOptions();
        private bool _pdfOptionsCreatedByRenderingProfile;
        private long? _renderingProfileFontConfigurationState;
        private long? _renderingProfileFontAssignmentVersion;
        private long? _renderingProfileOwnedFontConfigurationState;
        private long? _renderingProfileOwnedFontAssignmentVersion;
        private long? _renderingProfileDefaultFontSizeAssignmentVersion;
        /// <summary>
        /// PDF writer settings. <see cref="PdfCore.PdfCreateOptions.FontFamily"/> is the body font used instead of the
        /// document's own, and it also sets headers and footers unless their own font is set;
        /// <see cref="PdfCore.PdfCreateOptions.ResourcePolicy"/> decides whether installed fonts may be embedded, so a policy
        /// that forbids them also turns <see cref="PdfCore.PdfCreateOptions.EmbedDefaultFonts"/> off for the conversion;
        /// <see cref="PdfCore.PdfCreateOptions.Properties"/> replaces the Word document properties it sets. Page styling is
        /// neutral unless <see cref="PdfCore.PdfCreateOptions.Theme"/> is set. Set <see cref="OfficeOutputOptions.MaxOutputBytes"/>
        /// instead of <see cref="PdfCore.PdfCreateOptions.MaxGeneratedOutputBytes"/>. The options are copied before export.
        /// </summary>
        public PdfCore.PdfCreateOptions PdfOptions {
            get => _pdfOptions;
            set {
                _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
                _pdfOptionsCreatedByRenderingProfile = false;
                _renderingProfileFontConfigurationState = null;
                _renderingProfileFontAssignmentVersion = null;
                _renderingProfileOwnedFontConfigurationState = null;
                _renderingProfileOwnedFontAssignmentVersion = null;
                _renderingProfileDefaultFontSizeAssignmentVersion = null;
            }
        }

        internal bool HasExplicitPdfFontConfiguration =>
            _pdfOptions.HasDocumentFontConfiguration
            && (!_renderingProfileFontConfigurationState.HasValue
                || _pdfOptions.FontConfigurationState
                    != _renderingProfileFontConfigurationState.Value
                || !_renderingProfileFontAssignmentVersion.HasValue
                 || _pdfOptions.FontConfigurationAssignmentVersion
                     != _renderingProfileFontAssignmentVersion.Value);

        // The nested PDF page setup applies when the Word-level PageSize or Margins are not set.
        internal global::OfficeIMO.OfficePageSize? EffectivePageSize =>
            PageSize ?? (_pdfOptions.HasExplicitPageSize ? _pdfOptions.PageSetup.Size : null);

        internal global::OfficeIMO.OfficeInsets? EffectiveMargins =>
            Margins ?? (_pdfOptions.HasExplicitMargins ? _pdfOptions.Margins : null);

        internal bool HasExplicitPdfDefaultFontSizeConfiguration =>
            _pdfOptions.DefaultFontSizeAssignmentVersion
                != (_renderingProfileDefaultFontSizeAssignmentVersion ?? 0L);

        /// <summary>
        /// Whether DATE and TIME fields keep their cached results or are refreshed before conversion. Defaults to
        /// <see cref="WordDateTimeFieldMode.Cached"/>. <see cref="KeepCachedFieldResults"/> decides about other fields. The refresh applies to the rendered
        /// copy; the source <see cref="WordDocument"/> keeps its cached results.
        /// </summary>
        public WordDateTimeFieldMode DateTimeFields { get; set; }

        /// <summary>
        /// Whether fields of the body show the results stored in the document. By default PAGE, NUMPAGES, SECTION, SECTIONPAGES, PAGEREF,
        /// REF, SEQ and IF fields show their current result, as Word prints them, and keep the stored one where it is not certain.
        /// Does not apply to DATE and TIME fields, or to headers and footers.
        /// </summary>
        public bool KeepCachedFieldResults { get; set; }

        /// <summary>
        /// Date and time that refreshed DATE and TIME fields show when <see cref="DateTimeFields"/> is
        /// <see cref="WordDateTimeFieldMode.Refresh"/>. Null uses the current local date and time. Must stay null with
        /// <see cref="WordDateTimeFieldMode.Cached"/>.
        /// </summary>
        public DateTime? CurrentDateTime { get; set; }

        /// <summary>
        /// Optional page size in PDF points. The supplied geometry is preserved unless <see cref="Orientation"/> is also set.
        /// </summary>
        public global::OfficeIMO.OfficePageSize? PageSize { get; set; }

        /// <summary>
        /// Optional page margins in PDF points.
        /// </summary>
        public global::OfficeIMO.OfficeInsets? Margins { get; set; }

        /// <summary>
        /// Optional page orientation for the generated PDF.
        /// </summary>
        public OfficePageOrientation? Orientation { get; set; }

        /// <summary>
        /// Page size used only when a source section has no usable page size.
        /// </summary>
        public global::OfficeIMO.OfficePageSize? FallbackPageSize { get; set; }

        /// <summary>
        /// Fallback orientation when the source section has no landscape orientation and no export override applies.
        /// </summary>
        public OfficePageOrientation? FallbackOrientation { get; set; }

        internal List<PdfExportWarning> Warnings { get; } = new List<PdfExportWarning>();

        internal PdfCore.PdfConversionReport Report { get; } = new PdfCore.PdfConversionReport();

        internal NativeFieldResultDiagnosticIndex? FieldResultDiagnostics { get; set; }
        internal HashSet<OfficeXmlNode> DiagnosedFrameParagraphs { get; } = new();
        /// <summary>Bookmarks at the end of a section that point to the first page of the next one.</summary>
        internal List<string> CarriedBookmarks { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedCellTextBoxParagraphs { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedBarTabElements { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedImageWrapElements { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedWrappedImageClippingElements { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedSvgFallbackImages { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedPlaceholderImages { get; } = new();
        internal HashSet<OfficeXmlNode> DiagnosedImageEffects { get; } = new();
        /// <summary>Pictures whose color effects were already applied in this export, by the element that holds the effects.</summary>
        internal Dictionary<OfficeXmlNode, (byte[] Source, byte[] Result)> RecoloredImages { get; } = new();

        /// <summary>
        /// Determines whether generated page numbers are rendered when the Word source has no page-number field. Defaults to false.
        /// </summary>
        public bool IncludePageNumbers { get; set; }

        /// <summary>
        /// Optional format for page numbers. Use "{current}" for the current page and "{total}" for total pages.
        /// </summary>
        public string? PageNumberFormat { get; set; }

        /// <summary>
        /// When true, draws subtle borders for table cells that do not define borders in the Word document.
        /// Defaults to false to preserve strict fidelity.
        /// </summary>
        public bool DefaultTableBorders { get; set; } = false;

        /// <summary>
        /// Selects how review markup appears. Defaults to <see cref="WordPdfMarkupView.AllMarkup"/>, which matches
        /// Word's own PDF export: tracked changes are coloured inline with change bars, and a document with comments
        /// shows each page scaled beside a markup pane of comment balloons. <see cref="WordPdfMarkupView.Inline"/>
        /// keeps pages full size without comments, and <see cref="WordPdfMarkupView.Final"/> shows the accepted document.
        /// </summary>
        public WordPdfMarkupView Markup { get; set; } = WordPdfMarkupView.AllMarkup;

        /// <summary>
        /// Selects whether pages follow Word for Windows or Word for Mac where their PDF output differs: the grid text is
        /// set on, the font metrics that give a line its height and the markup pane of <see cref="WordPdfMarkupView.AllMarkup"/>. Defaults to <see cref="WordPdfWordEdition.Automatic"/>, which follows the system the export runs
        /// on; choose one Word to get the same pages on every system.
        /// </summary>
        public WordPdfWordEdition WordEdition { get; set; }

        /// <summary>Overrides the runtime switch that turns off Word's rounding of painted positions.</summary>
        internal bool? UseExactPlacement { get; set; }

        /// <summary>
        /// Applies shared deterministic typography resources to the first-party PDF engine.
        /// Word pagination and layout settings remain owned by this converter.
        /// </summary>
        [PowerForge.Fluent.FluentMutator("RenderingProfile")]
        internal WordPdfExportOptions UseRenderingProfile(
            DrawingCore.OfficeRenderingProfile profile,
            DrawingCore.OfficeRenderingProfileApplyMode mode = DrawingCore.OfficeRenderingProfileApplyMode.Replace) {
            ArgumentNullException.ThrowIfNull(profile);
            if (mode != DrawingCore.OfficeRenderingProfileApplyMode.Replace
                && mode != DrawingCore.OfficeRenderingProfileApplyMode.Overlay) {
                throw new ArgumentOutOfRangeException(nameof(mode));
            }

            // The default PDF settings count as created by the first profile while nothing has configured their fonts.
            bool createdPdfOptions = !_pdfOptionsCreatedByRenderingProfile
                && !_pdfOptions.HasDocumentFontConfiguration
                && _pdfOptions.DefaultFontSizeAssignmentVersion == 0L;
            bool profileOwnsCurrentFontConfiguration =
                _renderingProfileOwnedFontConfigurationState.HasValue
                && _pdfOptions.FontConfigurationState
                    == _renderingProfileOwnedFontConfigurationState.Value
                && _renderingProfileOwnedFontAssignmentVersion.HasValue
                && _pdfOptions.FontConfigurationAssignmentVersion
                    == _renderingProfileOwnedFontAssignmentVersion.Value;
            bool profileOwnsCurrentDefaultFontSize =
                _renderingProfileDefaultFontSizeAssignmentVersion.HasValue
                && _pdfOptions.DefaultFontSizeAssignmentVersion
                    == _renderingProfileDefaultFontSizeAssignmentVersion.Value;
            PdfCore.PdfCreateOptions target = _pdfOptions;
            target.UseRenderingProfile(profile, mode);
            if (createdPdfOptions) {
                _pdfOptionsCreatedByRenderingProfile = true;
            }
            _renderingProfileFontConfigurationState =
                profile.Fonts.Faces.Count == 0
                && _pdfOptionsCreatedByRenderingProfile
                && (createdPdfOptions
                    || (profileOwnsCurrentFontConfiguration
                        && (mode == DrawingCore.OfficeRenderingProfileApplyMode.Replace
                            || _renderingProfileFontConfigurationState.HasValue)))
                        ? target.FontConfigurationState
                        : null;
            _renderingProfileFontAssignmentVersion =
                _renderingProfileFontConfigurationState.HasValue
                    ? target.FontConfigurationAssignmentVersion
                    : null;
            _renderingProfileOwnedFontConfigurationState =
                _pdfOptionsCreatedByRenderingProfile
                && (createdPdfOptions || profileOwnsCurrentFontConfiguration)
                    ? target.FontConfigurationState
                    : null;
            _renderingProfileOwnedFontAssignmentVersion =
                _renderingProfileOwnedFontConfigurationState.HasValue
                    ? target.FontConfigurationAssignmentVersion
                    : null;
            _renderingProfileDefaultFontSizeAssignmentVersion =
                _pdfOptionsCreatedByRenderingProfile
                && (createdPdfOptions || profileOwnsCurrentDefaultFontSize)
                    ? target.DefaultFontSizeAssignmentVersion
                    : null;
            return this;
        }

        /// <summary>
        /// Applies a high-level export profile by setting the Word PDF options that correspond to that profile.
        /// </summary>
        [PowerForge.Fluent.FluentMutator("Profile")]
        internal WordPdfExportOptions UseProfile(OfficeConversionProfile profile) {
            switch (profile) {
                case OfficeConversionProfile.Faithful:
                    IncludePageNumbers = false;
                    DefaultTableBorders = false;
                    break;
                case OfficeConversionProfile.Lightweight:
                    IncludePageNumbers = false;
                    DefaultTableBorders = false;
                    break;
                case OfficeConversionProfile.PrintReady:
                    IncludePageNumbers = false;
                    DefaultTableBorders = true;
                    break;
                case OfficeConversionProfile.TextOnly:
                    IncludePageNumbers = false;
                    DefaultTableBorders = false;
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported PDF export profile.");
            }

            return this;
        }

        /// <summary>Creates an independent copy of these settings, including the PDF options. Never validates.</summary>
        public WordPdfExportOptions Clone() => (WordPdfExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var clone = new WordPdfExportOptions {
                ChartRendering = ChartRendering.Clone(),
                IncludeLayoutPageLabels = IncludeLayoutPageLabels,
                MaxImagesPerParagraph = MaxImagesPerParagraph,
                MaxParagraphs = MaxParagraphs,
                DateTimeFields = DateTimeFields,
                CurrentDateTime = CurrentDateTime,
                KeepCachedFieldResults = KeepCachedFieldResults,
                PageSize = PageSize,
                Margins = Margins,
                Orientation = Orientation,
                FallbackPageSize = FallbackPageSize,
                FallbackOrientation = FallbackOrientation,
                IncludePageNumbers = IncludePageNumbers,
                PageNumberFormat = PageNumberFormat,
                DefaultTableBorders = DefaultTableBorders,
                Markup = Markup,
                WordEdition = WordEdition,
                UseExactPlacement = UseExactPlacement
            };
            CopyOutputOptionsTo(clone);
            // The setter would forget what the rendering profile owns of the PDF settings, so the fields move directly.
            clone._pdfOptions = _pdfOptions.Clone();
            clone._pdfOptionsCreatedByRenderingProfile = _pdfOptionsCreatedByRenderingProfile;
            clone._renderingProfileFontConfigurationState = _renderingProfileFontConfigurationState;
            clone._renderingProfileFontAssignmentVersion = _renderingProfileFontAssignmentVersion;
            clone._renderingProfileOwnedFontConfigurationState = _renderingProfileOwnedFontConfigurationState;
            clone._renderingProfileOwnedFontAssignmentVersion = _renderingProfileOwnedFontAssignmentVersion;
            clone._renderingProfileDefaultFontSizeAssignmentVersion = _renderingProfileDefaultFontSizeAssignmentVersion;
            return clone;
        }

        /// <summary>A copy of a running conversion's settings with its cancellation but its own, empty diagnostics.</summary>
        internal WordPdfExportOptions CloneForProjection() {
            WordPdfExportOptions clone = Clone();
            clone.CancellationToken = CancellationToken;
            return clone;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Word to PDF");
            if (Progress != null) throw new ArgumentException("Word to PDF reports no progress, so Progress must stay null.", nameof(Progress));
            if (MaxImagesPerParagraph < 1) throw new ArgumentOutOfRangeException(nameof(MaxImagesPerParagraph), "The image limit must be positive.");
            if (MaxParagraphs < 1) throw new ArgumentOutOfRangeException(nameof(MaxParagraphs), "The paragraph limit must be positive.");
            if (!Enum.IsDefined(typeof(WordDateTimeFieldMode), DateTimeFields)) throw new ArgumentOutOfRangeException(nameof(DateTimeFields));
            if (CurrentDateTime.HasValue && DateTimeFields != WordDateTimeFieldMode.Refresh) {
                throw new ArgumentException("CurrentDateTime applies only when DateTimeFields is Refresh.", nameof(CurrentDateTime));
            }
            if (!Enum.IsDefined(typeof(WordPdfMarkupView), Markup)) throw new ArgumentOutOfRangeException(nameof(Markup));
            if (!Enum.IsDefined(typeof(WordPdfWordEdition), WordEdition)) throw new ArgumentOutOfRangeException(nameof(WordEdition));
            if (_pdfOptions.MaxGeneratedOutputBytes.HasValue) {
                throw new ArgumentException("Set MaxOutputBytes on WordPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
            }
        }

        /// <summary>
        /// The validated copy one conversion works on: the PDF settings become a conversion snapshot (neutral unless a
        /// theme is set) limited to <see cref="OfficeOutputOptions.MaxOutputBytes"/>, and per-call state starts empty.
        /// </summary>
        internal static WordPdfExportOptions CreateEffective(WordPdfExportOptions? options) {
            WordPdfExportOptions effective = (options ?? new WordPdfExportOptions()).Clone();
            effective.Validate();
            effective._pdfOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(effective._pdfOptions);
            effective._pdfOptions.MaxGeneratedOutputBytes = effective.MaxOutputBytes;
            return effective;
        }
    }
}
