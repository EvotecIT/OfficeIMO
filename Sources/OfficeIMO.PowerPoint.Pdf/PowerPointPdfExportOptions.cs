using PdfCore = OfficeIMO.Pdf;
using DrawingCore = OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint.Pdf;

/// <summary>Page composition used for PowerPoint PDF export.</summary>
public enum PowerPointPdfPageLayout {
    /// <summary>One full-bleed slide per PDF page.</summary>
    Slides,
    /// <summary>One slide thumbnail with its speaker notes per portrait page.</summary>
    NotesPages,
    /// <summary>Several slide thumbnails per landscape handout page.</summary>
    Handouts
}

/// <summary>Slide content a PowerPoint PDF export draws. Combine members to choose several.</summary>
[Flags]
public enum PowerPointPdfContent {
    /// <summary>No optional content.</summary>
    None = 0,
    /// <summary>Supported slide pictures, embedded through the shared PDF image pipeline.</summary>
    Pictures = 1 << 0,
    /// <summary>Supported auto-shapes, drawn with the shared drawing primitives.</summary>
    AutoShapes = 1 << 1,
    /// <summary>Text boxes, drawn as styled canvas text boxes.</summary>
    TextBoxes = 1 << 2,
    /// <summary>Supported slide backgrounds, drawn before the slide shapes.</summary>
    SlideBackgrounds = 1 << 3,
    /// <summary>Supported tables, drawn with the shared PDF table primitives.</summary>
    Tables = 1 << 4,
    /// <summary>Supported charts, drawn with the shared vector chart primitives.</summary>
    Charts = 1 << 5,
    /// <summary>Supported SmartArt diagrams, drawn with the shared vector diagram primitives.</summary>
    SmartArt = 1 << 6,
    /// <summary>Existing speaker-note text on notes-page and handout layouts.</summary>
    SpeakerNotes = 1 << 7,
    /// <summary>Slides marked hidden in PowerPoint.</summary>
    HiddenSlides = 1 << 8,
    /// <summary>Shapes marked hidden in PowerPoint.</summary>
    HiddenShapes = 1 << 9,
    /// <summary>Every visible kind of content and speaker notes, without hidden slides or shapes. This is the default.</summary>
    Default = Pictures | AutoShapes | TextBoxes | SlideBackgrounds | Tables | Charts | SmartArt | SpeakerNotes,
    /// <summary>Everything, hidden slides and shapes included.</summary>
    All = Default | HiddenSlides | HiddenShapes
}

/// <summary>
/// Options controlling first-party OfficeIMO PowerPoint-to-PDF export.
/// </summary>
/// <remarks>
/// PDF writer settings, including the body font, the host-resource policy, text fallbacks, document metadata and the page
/// theme, live on <see cref="PdfOptions"/>. <see cref="OfficeOutputOptions.LossPolicy"/> is the only loss switch and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> the only output byte limit.
/// <see cref="OfficeOutputOptions.Culture"/> formats chart labels; null keeps them invariant. Other slide text, fields
/// included, is drawn as stored. PowerPoint to PDF reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PowerPointPdfExportOptions : OfficeOutputOptions {
    /// <summary>Default for <see cref="MaxEmbeddedImageBytes"/>: 64 MiB.</summary>
    public static int DefaultMaxEmbeddedImageBytes => 64 * 1024 * 1024;

    /// <summary>Default for <see cref="MaxTotalEmbeddedImageBytes"/>: 256 MiB.</summary>
    public static long DefaultMaxTotalEmbeddedImageBytes => 256L * 1024 * 1024;

    /// <summary>Default for <see cref="MaxGroupShapeDepth"/>: 32.</summary>
    public static int DefaultMaxGroupShapeDepth => 32;

    private global::OfficeIMO.OfficeChartRenderOptions _chartRendering = new global::OfficeIMO.OfficeChartRenderOptions();

    /// <summary>How native charts are drawn, including what happens to formatting the chart renderer cannot reproduce exactly.</summary>
    public global::OfficeIMO.OfficeChartRenderOptions ChartRendering {
        get => _chartRendering;
        set => _chartRendering = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Maximum bytes read from a single embedded picture or background. Must be positive.</summary>
    public int MaxEmbeddedImageBytes { get; set; } = DefaultMaxEmbeddedImageBytes;
    /// <summary>Maximum aggregate embedded image bytes read during one conversion. Must be positive.</summary>
    public long MaxTotalEmbeddedImageBytes { get; set; } = DefaultMaxTotalEmbeddedImageBytes;
    private PowerPointSlideImageRenderer.PowerPointEmbeddedImageReadBudget? _imageBudget;
    /// <summary>The image bytes this conversion may still read. A clone starts anew.</summary>
    internal PowerPointSlideImageRenderer.PowerPointEmbeddedImageReadBudget ImageBudget => _imageBudget ??= new(MaxEmbeddedImageBytes, MaxTotalEmbeddedImageBytes);

    internal HashSet<PowerPointSlide>? SelectedSlides { get; set; }
    internal bool IncludesSlide(PowerPointSlide slide) =>
        (Includes(PowerPointPdfContent.HiddenSlides) || !slide.Hidden) && (SelectedSlides == null || SelectedSlides.Contains(slide));

    internal CancellationToken CancellationToken { get; set; }
    internal Func<string?, double, string?, DrawingCore.OfficeFontStyle, double>? NativeTextMeasure { get; set; }
    internal string? NativeTextDefaultFontFamily { get; set; }
    internal PdfCore.PdfWriter.DrawingEffectFonts? NativeTextEffectFonts { get; set; }
    internal HashSet<string> SlideLinkDestinations { get; private set; } = new(StringComparer.Ordinal);

    private PdfCore.PdfCreateOptions _pdfOptions = new PdfCore.PdfCreateOptions();
    private bool _pdfOptionsCreatedByRenderingProfile;
    // The caller assigned PdfOptions: like a caller-built PDF configuration, it counts as an explicit font choice.
    private bool _pdfOptionsAssignedByCaller;
    private long? _renderingProfileFontConfigurationState;
    private long? _renderingProfileFontAssignmentVersion;
    private long? _renderingProfileOwnedFontConfigurationState;
    private long? _renderingProfileOwnedFontAssignmentVersion;
    /// <summary>
    /// PDF writer settings. <see cref="PdfCore.PdfCreateOptions.FontFamily"/> is the body font used instead of the
    /// presentation's own; <see cref="PdfCore.PdfCreateOptions.ResourcePolicy"/> decides whether installed fonts may be
    /// embedded, so a policy that forbids them also turns <see cref="PdfCore.PdfCreateOptions.EmbedDefaultFonts"/> off for the
    /// conversion; <see cref="PdfCore.PdfCreateOptions.Properties"/> sets the document information. Page styling is neutral
    /// unless <see cref="PdfCore.PdfCreateOptions.Theme"/> is set. A page size applies only to notes and handout pages,
    /// margins are not supported, and <see cref="OfficeOutputOptions.MaxOutputBytes"/> replaces
    /// <see cref="PdfCore.PdfCreateOptions.MaxGeneratedOutputBytes"/>. The options are copied before export.
    /// </summary>
    public PdfCore.PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set {
            _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
            _pdfOptionsAssignedByCaller = true;
            _pdfOptionsCreatedByRenderingProfile = false;
            _renderingProfileFontConfigurationState = null;
            _renderingProfileFontAssignmentVersion = null;
            _renderingProfileOwnedFontConfigurationState = null;
            _renderingProfileOwnedFontAssignmentVersion = null;
        }
    }

    internal bool HasExplicitPdfFontConfiguration =>
        (_pdfOptionsAssignedByCaller || _pdfOptionsCreatedByRenderingProfile
            || _pdfOptions.HasDocumentFontConfiguration || _pdfOptions.HasNamedFontFamilies)
        && (!_renderingProfileFontConfigurationState.HasValue
            || _pdfOptions.FontConfigurationState
                != _renderingProfileFontConfigurationState.Value
            || !_renderingProfileFontAssignmentVersion.HasValue
            || _pdfOptions.FontConfigurationAssignmentVersion
                != _renderingProfileFontAssignmentVersion.Value);

    /// <summary>Slide content the export draws. Defaults to <see cref="PowerPointPdfContent.Default"/>.</summary>
    public PowerPointPdfContent Content { get; set; } = PowerPointPdfContent.Default;

    internal bool Includes(PowerPointPdfContent content) => (Content & content) == content;

    /// <summary>Slide, notes-page, or handout PDF composition.</summary>
    public PowerPointPdfPageLayout PageLayout { get; set; } = PowerPointPdfPageLayout.Slides;

    /// <summary>Number of thumbnails per handout page. Supported values are 1, 2, 3, 4, 6, and 9. Defaults to 6.</summary>
    public int HandoutSlidesPerPage { get; set; } = 6;

    /// <summary>
    /// Maximum nested group-shape depth rendered during PDF export. Defaults to <see cref="DefaultMaxGroupShapeDepth"/>;
    /// null draws every level. Must not be negative; zero draws no group content.
    /// </summary>
    public int? MaxGroupShapeDepth { get; set; } = DefaultMaxGroupShapeDepth;

    internal bool AllowsGroupDepth(int depth) => !MaxGroupShapeDepth.HasValue || depth < MaxGroupShapeDepth.Value;

    /// <summary>
    /// Image fit mode used for uncropped PowerPoint pictures: Stretch, Contain or Cover. Defaults to Stretch to match
    /// authored PowerPoint picture frames.
    /// </summary>
    public global::OfficeIMO.OfficeImageFit PictureFit { get; set; } = global::OfficeIMO.OfficeImageFit.Stretch;

    /// <summary>When true, warns when stretched uncropped pictures visibly change their original aspect ratio. Defaults to false.</summary>
    public bool WarnOnPictureAspectRatioDistortion { get; set; }

    /// <summary>
    /// Applies shared deterministic typography resources to the first-party PDF engine.
    /// Slide composition and feature switches remain owned by this converter.
    /// </summary>
    [PowerForge.Fluent.FluentMutator("RenderingProfile")]
    internal PowerPointPdfExportOptions UseRenderingProfile(
        DrawingCore.OfficeRenderingProfile profile,
        DrawingCore.OfficeRenderingProfileApplyMode mode = DrawingCore.OfficeRenderingProfileApplyMode.Replace) {
        ArgumentNullException.ThrowIfNull(profile);
        if (mode != DrawingCore.OfficeRenderingProfileApplyMode.Replace
            && mode != DrawingCore.OfficeRenderingProfileApplyMode.Overlay) {
            throw new ArgumentOutOfRangeException(nameof(mode));
        }

        // The default PDF settings count as created by the first profile while nothing has configured their fonts.
        bool createdPdfOptions = !_pdfOptionsCreatedByRenderingProfile && !_pdfOptionsAssignedByCaller
            && !_pdfOptions.HasDocumentFontConfiguration && !_pdfOptions.HasNamedFontFamilies;
        bool profileOwnsCurrentFontConfiguration =
            _renderingProfileOwnedFontConfigurationState.HasValue
            && _pdfOptions.FontConfigurationState
                == _renderingProfileOwnedFontConfigurationState.Value
            && _renderingProfileOwnedFontAssignmentVersion.HasValue
            && _pdfOptions.FontConfigurationAssignmentVersion
                == _renderingProfileOwnedFontAssignmentVersion.Value;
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
        return this;
    }

    /// <summary>
    /// Applies a high-level export profile by setting the PowerPoint PDF options that correspond to that profile.
    /// </summary>
    [PowerForge.Fluent.FluentMutator("Profile")]
    internal PowerPointPdfExportOptions UseProfile(OfficeConversionProfile profile) {
        // Profiles choose drawn content; they keep the caller's speaker-notes and hidden-shape choices.
        const PowerPointPdfContent drawn = PowerPointPdfContent.Pictures | PowerPointPdfContent.AutoShapes
            | PowerPointPdfContent.TextBoxes | PowerPointPdfContent.SlideBackgrounds | PowerPointPdfContent.Tables
            | PowerPointPdfContent.Charts | PowerPointPdfContent.SmartArt | PowerPointPdfContent.HiddenSlides;
        PowerPointPdfContent selected = profile switch {
            OfficeConversionProfile.Faithful or OfficeConversionProfile.PrintReady => PowerPointPdfContent.Pictures
                | PowerPointPdfContent.AutoShapes | PowerPointPdfContent.TextBoxes | PowerPointPdfContent.SlideBackgrounds
                | PowerPointPdfContent.Tables | PowerPointPdfContent.Charts | PowerPointPdfContent.SmartArt,
            OfficeConversionProfile.Lightweight => PowerPointPdfContent.AutoShapes | PowerPointPdfContent.TextBoxes
                | PowerPointPdfContent.Tables | PowerPointPdfContent.SmartArt,
            OfficeConversionProfile.TextOnly => PowerPointPdfContent.TextBoxes | PowerPointPdfContent.Tables,
            _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported PDF export profile.")
        };
        Content = (Content & ~drawn) | selected;
        return this;
    }

    /// <summary>Warnings recorded during the latest export.</summary>
    internal IList<PowerPointPdfExportWarning> Warnings { get; private set; } = new List<PowerPointPdfExportWarning>();

    /// <summary>
    /// Shared conversion report populated alongside <see cref="Warnings"/> for wrapper-friendly diagnostics.
    /// The report is cleared at the start of each export.
    /// </summary>
    internal PdfCore.PdfConversionReport Report { get; private set; } = new PdfCore.PdfConversionReport();

    /// <summary>Creates an independent copy of these settings, including the PDF options. Never validates.</summary>
    public PowerPointPdfExportOptions Clone() => (PowerPointPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = new PowerPointPdfExportOptions {
            ChartRendering = ChartRendering.Clone(),
            MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
            MaxTotalEmbeddedImageBytes = MaxTotalEmbeddedImageBytes,
            SelectedSlides = SelectedSlides == null ? null : new HashSet<PowerPointSlide>(SelectedSlides),
            NativeTextMeasure = NativeTextMeasure,
            NativeTextDefaultFontFamily = NativeTextDefaultFontFamily,
            NativeTextEffectFonts = NativeTextEffectFonts,
            Content = Content,
            PageLayout = PageLayout,
            HandoutSlidesPerPage = HandoutSlidesPerPage,
            MaxGroupShapeDepth = MaxGroupShapeDepth,
            PictureFit = PictureFit,
            WarnOnPictureAspectRatioDistortion = WarnOnPictureAspectRatioDistortion,
        };
        CopyOutputOptionsTo(clone);
        // The setter would forget what the rendering profile owns of the PDF settings, so the fields move directly.
        clone._pdfOptions = _pdfOptions.Clone();
        clone._pdfOptionsCreatedByRenderingProfile = _pdfOptionsCreatedByRenderingProfile;
        clone._pdfOptionsAssignedByCaller = _pdfOptionsAssignedByCaller;
        clone._renderingProfileFontConfigurationState = _renderingProfileFontConfigurationState;
        clone._renderingProfileFontAssignmentVersion = _renderingProfileFontAssignmentVersion;
        clone._renderingProfileOwnedFontConfigurationState = _renderingProfileOwnedFontConfigurationState;
        clone._renderingProfileOwnedFontAssignmentVersion = _renderingProfileOwnedFontAssignmentVersion;
        return clone;
    }

    // Notes and handout layouts reserve fixed margins and gutters; below three inches nothing fits inside them.
    private const double MinLayoutPagePoints = 216D;

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("PowerPoint to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxEmbeddedImageBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxEmbeddedImageBytes), "The image byte limit must be positive.");
        if (MaxTotalEmbeddedImageBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxTotalEmbeddedImageBytes), "The image byte limit must be positive.");
        if (MaxGroupShapeDepth < 0) throw new ArgumentOutOfRangeException(nameof(MaxGroupShapeDepth), "The group depth limit cannot be negative.");
        if ((Content & ~PowerPointPdfContent.All) != 0) throw new ArgumentOutOfRangeException(nameof(Content));
        if (!Enum.IsDefined(typeof(PowerPointPdfPageLayout), PageLayout)) throw new ArgumentOutOfRangeException(nameof(PageLayout));
        if (HandoutSlidesPerPage is not (1 or 2 or 3 or 4 or 6 or 9)) {
            throw new ArgumentOutOfRangeException(nameof(HandoutSlidesPerPage), "Handout slides per page must be 1, 2, 3, 4, 6, or 9.");
        }
        if (PictureFit != global::OfficeIMO.OfficeImageFit.Stretch && PictureFit != global::OfficeIMO.OfficeImageFit.Contain
            && PictureFit != global::OfficeIMO.OfficeImageFit.Cover) {
            throw new ArgumentException("PowerPoint picture fit must be Stretch, Contain, or Cover.", nameof(PictureFit));
        }
        // Slide pages are the slide itself and every layout places its own margins.
        if (_pdfOptions.HasExplicitMargins) {
            throw new ArgumentException("PowerPoint PDF pages place their own margins; PdfOptions margins are not supported.", nameof(PdfOptions));
        }
        if (_pdfOptions.HasExplicitPageSize) {
            if (PageLayout == PowerPointPdfPageLayout.Slides) {
                throw new ArgumentException("Slide pages take the presentation's slide size; set a PdfOptions page size only for notes or handout pages.", nameof(PdfOptions));
            }
            global::OfficeIMO.OfficePageSize requested = _pdfOptions.PageSetup.Size;
            if (requested.Width.ToPoints() < MinLayoutPagePoints || requested.Height.ToPoints() < MinLayoutPagePoints) {
                throw new ArgumentException("Notes and handout pages must be at least 3 by 3 inches.", nameof(PdfOptions));
            }
        }
        if (_pdfOptions.MaxGeneratedOutputBytes.HasValue) {
            throw new ArgumentException("Set MaxOutputBytes on PowerPointPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        }
    }

    /// <summary>
    /// The validated copy one conversion works on: the PDF settings become a conversion snapshot (neutral unless a theme
    /// is set) limited to <see cref="OfficeOutputOptions.MaxOutputBytes"/>, and per-call state starts empty.
    /// </summary>
    internal static PowerPointPdfExportOptions CreateEffective(PowerPointPdfExportOptions? options) {
        PowerPointPdfExportOptions effective = (options ?? new PowerPointPdfExportOptions()).Clone();
        effective.Validate();
        effective._pdfOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(effective._pdfOptions);
        effective._pdfOptions.MaxGeneratedOutputBytes = effective.MaxOutputBytes;
        return effective;
    }
}
