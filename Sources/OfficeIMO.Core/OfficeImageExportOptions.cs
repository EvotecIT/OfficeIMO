using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Shared options for dependency-free image export pipelines.
/// </summary>
/// <remarks>
/// Format packages derive from this type for format-neutral settings and keep format-specific layout settings in
/// their own options. <see cref="Scale"/> 1 is 96 pixels per inch in every format.
/// </remarks>
[PowerForge.Fluent.Fluent]
public class OfficeImageExportOptions : OfficeOutputOptions {
    /// <summary>Default maximum number of pixels allocated for one raster export.</summary>
    public static long DefaultMaxRasterPixels => 50_000_000L;

    /// <summary>Default maximum number of images produced by one batch export.</summary>
    public static int DefaultMaxOutputs => 10_000;

    /// <summary>Default maximum total raster pixels produced by one batch export: the default number of outputs, each of the default size.</summary>
    public static long DefaultMaxTotalRasterPixels => DefaultMaxOutputs * DefaultMaxRasterPixels;

    /// <summary>Creates image-export options with the default settings.</summary>
    public OfficeImageExportOptions() {
    }

    /// <summary>Image encoding used by options-based exports.</summary>
    public OfficeImageExportFormat Format { get; set; } = OfficeImageExportFormat.Png;

    /// <summary>One-based source surfaces in caller order, including repeated surfaces. Null exports every surface.
    /// For documents these are pages, for presentations slides, for workbooks worksheets, and for EPUB publications chapters.
    /// Formats with named parts also accept names, such as worksheet names.</summary>
    public OfficePageSelector? PageSelector { get; set; }

    private OfficeChartRenderOptions _chartRendering = new OfficeChartRenderOptions();

    /// <summary>How native charts are drawn, including what happens to formatting the chart renderer cannot reproduce exactly.</summary>
    public OfficeChartRenderOptions ChartRendering {
        get => _chartRendering;
        set => _chartRendering = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Output density, where 1 is 96 pixels per inch in every format. 2 renders at 192 DPI. The value written into the image's
    /// resolution metadata comes from <see cref="OfficeRasterEncodingOptions.Resolution"/>.
    /// </summary>
    public double Scale { get; set; } = 1D;

    /// <summary>
    /// Optional maximum output width in pixels (or CSS pixels for SVG). The requested scale is
    /// reduced as needed while preserving aspect ratio; smaller outputs are never enlarged.
    /// </summary>
    public int? MaxOutputWidth { get; set; }

    /// <summary>
    /// Optional maximum output height in pixels (or CSS pixels for SVG). The requested scale is
    /// reduced as needed while preserving aspect ratio; smaller outputs are never enlarged.
    /// </summary>
    public int? MaxOutputHeight { get; set; }

    /// <summary>Background color used behind rendered document content.</summary>
    public OfficeColor BackgroundColor { get; set; } = OfficeColor.White;

    private OfficeRasterEncodingOptions _rasterEncoding = new OfficeRasterEncodingOptions();

    /// <summary>
    /// Format-specific settings used when the selected output is raster-based, including PNG and lossless WebP encoding effort.
    /// </summary>
    public OfficeRasterEncodingOptions RasterEncoding {
        get => _rasterEncoding;
        set => _rasterEncoding = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Draws SVG text as outlines of the registered fonts instead of embedding them, with the layout of the raster output.
    /// The default is false. Text with a character that no registered font has an outline for, a picture glyph or a
    /// script that can't be shaped stays text, and the part of its font that it needs is embedded.
    /// Formats whose SVG writer cannot draw text as paths reject true.
    /// </summary>
    public bool SvgTextAsPaths { get; set; }

    /// <summary>
    /// Unit written on the SVG root width and height. <see cref="OfficeSvgSizeUnit.Pixel"/> (the default) writes CSS pixels;
    /// <see cref="OfficeSvgSizeUnit.Point"/> writes points at the same physical size. The view box stays in drawing coordinates.
    /// Raster formats ignore it.
    /// </summary>
    public OfficeSvgSizeUnit SvgSizeUnit { get; set; } = OfficeSvgSizeUnit.Pixel;

    /// <summary>
    /// Optional prefix for the resource IDs (gradients, clip paths, fonts) written in SVG output, so several SVG images can be
    /// inlined in one HTML document. ASCII letters, digits, '-', '_', '.' and ':' only. Raster formats ignore it.
    /// </summary>
    public string? SvgResourceIdPrefix { get; set; }

    /// <summary>
    /// Maximum number of pixels allocated for one raster export. Encoder-specific limits may reduce
    /// the effective ceiling further.
    /// </summary>
    public long MaxRasterPixels { get; set; } = DefaultMaxRasterPixels;

    /// <summary>
    /// Controls whether an oversized raster request is reduced to a safe scale or rejected.
    /// </summary>
    public OfficeRasterOverflowBehavior RasterOverflowBehavior { get; set; } = OfficeRasterOverflowBehavior.ReduceScale;

    /// <summary>
    /// Optional decoder for embedded source-image formats not handled by the dependency-free Drawing core.
    /// </summary>
    public IOfficeRasterImageCodec? ImageCodec { get; set; }

    private OfficeFontFaceCollection _fonts = new OfficeFontFaceCollection();

    /// <summary>Caller-supplied deterministic TrueType faces used before platform fallback.</summary>
    public OfficeFontFaceCollection Fonts {
        get => _fonts;
        set => _fonts = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Text shaper for raster output. Without one, complex scripts use <see cref="OfficeManagedTextShapingProvider"/>.
    /// </summary>
    /// <remarks>
    /// Hosts can adapt HarfBuzz, DirectWrite, Core Text, or another shaping engine without adding
    /// that dependency to OfficeIMO. When batch concurrency is enabled, the provider must be safe
    /// for concurrent calls. Returning <see langword="null"/> keeps the managed fallback path.
    /// </remarks>
    public IOfficeTextShapingProvider? TextShapingProvider { get; set; }

    /// <summary>Optional BCP 47 language hint passed to <see cref="TextShapingProvider"/>.</summary>
    public string? TextShapingLanguage { get; set; }

    /// <summary>Maximum number of images accepted from one batch export.</summary>
    public int MaxOutputs { get => _maxOutputs ?? DefaultMaxOutputs; set => _maxOutputs = value; }

    /// <summary>Whether <see cref="MaxOutputs"/> was assigned, whatever the value.</summary>
    internal bool HasMaxOutputs => _maxOutputs.HasValue;

    private int? _maxOutputs;

    /// <summary>Maximum total raster pixels accepted from one batch export.</summary>
    public long MaxTotalRasterPixels { get; set; } = DefaultMaxTotalRasterPixels;

    /// <summary>
    /// Maximum duration allowed for one render operation. The default is unlimited.
    /// Cancellation-aware renderers are interrupted at the deadline; renderers that do not
    /// observe cancellation are rejected when they return after the deadline.
    /// </summary>
    public TimeSpan RenderTimeout { get; set; } = System.Threading.Timeout.InfiniteTimeSpan;

    /// <summary>
    /// Maximum concurrent page, slide or sheet renders in a batch export. Defaults to one because callers must opt in when
    /// their document can be read concurrently.
    /// </summary>
    public int MaxDegreeOfParallelism { get; set; } = 1;

    /// <summary>
    /// Logical document units in one inch: 96 for pixel-based formats, 72 for point-based ones. Derived types for
    /// point-based formats override it so <see cref="Scale"/> means the same density everywhere.
    /// </summary>
    protected virtual double LogicalUnitsPerInch => 96D;

    /// <summary>Whether the export formats numbers and dates itself, so it accepts <see cref="OfficeOutputOptions.Culture"/>.</summary>
    internal virtual bool FormatsCultureValues => false;

    internal double UnitsPerInch => LogicalUnitsPerInch;

    /// <summary>Raster pixels per logical unit for <see cref="Scale"/>, before the output size limits apply.</summary>
    internal double UnitScale => Scale * 96D / LogicalUnitsPerInch;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public OfficeImageExportOptions Clone() => (OfficeImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopyImageExportOptionsTo(new OfficeImageExportOptions());

    internal static void ValidateScale(double scale, string paramName = "scale") {
        if (scale <= 0D || double.IsNaN(scale) || double.IsInfinity(scale)) {
            throw new ArgumentOutOfRangeException(paramName, "Scale must be a finite positive number.");
        }
    }

    /// <summary>Throws when an exported result reports loss under <see cref="OfficeLossPolicy.Fail"/>.</summary>
    internal OfficeImageExportResult EnsureAccepted(OfficeImageExportResult result) {
        ArgumentNullException.ThrowIfNull(result);
        if (LossPolicy == OfficeLossPolicy.Fail) OfficeImageExportEvidence.CreateReport(result.Source ?? "Image", result).ThrowIfLoss();
        return result;
    }

    /// <summary>Applies the same acceptance checks to output that has no encoded result, such as raw pixels.</summary>
    internal void EnsureAccepted(string source, IReadOnlyList<OfficeDiagnostic> diagnostics) {
        if (LossPolicy == OfficeLossPolicy.Fail) OfficeImageExportEvidence.CreateReport(source, OfficeImageExportFormat.Png, diagnostics, 1).ThrowIfLoss();
    }

    /// <summary>Copies the shared image-export settings to another options instance. Derived types call this from their clone.</summary>
    protected T CopyImageExportOptionsTo<T>(T target) where T : OfficeImageExportOptions {
        ArgumentNullException.ThrowIfNull(target);
        CopyOutputOptionsTo(target);
        target.Format = Format;
        target.PageSelector = PageSelector;
        target.ChartRendering = ChartRendering.Clone();
        target.Scale = Scale;
        target.MaxOutputWidth = MaxOutputWidth;
        target.MaxOutputHeight = MaxOutputHeight;
        target.BackgroundColor = BackgroundColor;
        target.SvgTextAsPaths = SvgTextAsPaths;
        target.SvgSizeUnit = SvgSizeUnit;
        target.SvgResourceIdPrefix = SvgResourceIdPrefix;
        target.RasterEncoding = RasterEncoding.Clone();
        target.MaxRasterPixels = MaxRasterPixels;
        target.RasterOverflowBehavior = RasterOverflowBehavior;
        target.ImageCodec = ImageCodec;
        target.Fonts = Fonts.Clone();
        target.TextShapingProvider = TextShapingProvider;
        target.TextShapingLanguage = TextShapingLanguage;
        target._maxOutputs = _maxOutputs;
        target.MaxTotalRasterPixels = MaxTotalRasterPixels;
        target.RenderTimeout = RenderTimeout;
        target.MaxDegreeOfParallelism = MaxDegreeOfParallelism;
        return target;
    }

    /// <summary>Copies the shared image-export settings to options of another type, such as a chart inside the document.</summary>
    internal T CopySharedImageExportOptionsTo<T>(T target) where T : OfficeImageExportOptions => CopyImageExportOptionsTo(target);

    /// <summary>
    /// Creates the detached, validated copy one image export works on. The caller's options are never changed.
    /// </summary>
    internal T CreateEffectiveImageExportOptions<T>() where T : OfficeImageExportOptions {
        if (CloneCore() is not T effective) {
            throw new InvalidOperationException(GetType().FullName + " must override CloneCore to return its own type, so an export can work on a copy.");
        }
        effective.Validate();
        // The public call delivers the report from the caller's options; the renders it makes with this copy must not.
        effective.OnReport = null;
        effective.ChartRendering.Culture = effective.Culture;
        if (string.IsNullOrWhiteSpace(effective.TextShapingLanguage)) effective.TextShapingLanguage = null;
        else effective.TextShapingLanguage = effective.TextShapingLanguage!.Trim();
        return effective;
    }

    /// <summary>Maps shared settings to the logical coordinate system owned by a fixed-surface renderer.</summary>
    internal OfficeImageExportOptions SnapshotForUnits(double logicalUnitsPerInch) =>
        CopyImageExportOptionsTo(new SurfaceOptions(logicalUnitsPerInch)).CreateEffectiveImageExportOptions<OfficeImageExportOptions>();

    private sealed class SurfaceOptions : OfficeImageExportOptions {
        private readonly double _units;
        internal SurfaceOptions(double units) { _units = units; }
        protected override double LogicalUnitsPerInch => _units;
        protected override OfficeOutputOptions CloneCore() => CopyImageExportOptionsTo(new SurfaceOptions(_units));
    }

    /// <summary>Validates the shared image-export settings. Derived types override it and call the base first.</summary>
    protected override void ValidateCore() {
        if (!FormatsCultureValues) RejectCulture("Image");
        if (!Enum.IsDefined(typeof(OfficeImageExportFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
        ChartRendering.Validate();
        ValidateScale(Scale, nameof(Scale));
        if (!Enum.IsDefined(typeof(OfficeSvgSizeUnit), SvgSizeUnit)) throw new ArgumentOutOfRangeException(nameof(SvgSizeUnit));
        if (SvgResourceIdPrefix != null) {
            foreach (char character in SvgResourceIdPrefix) {
                if ((character >= 'a' && character <= 'z') || (character >= 'A' && character <= 'Z') || (character >= '0' && character <= '9')
                    || character == '-' || character == '_' || character == '.' || character == ':') continue;
                throw new ArgumentException("An SVG resource ID prefix can contain only ASCII letters, digits, '-', '_', '.' and ':'.", nameof(SvgResourceIdPrefix));
            }
        }
        if (MaxRasterPixels < 1L) {
            throw new ArgumentOutOfRangeException(nameof(MaxRasterPixels), "Maximum raster pixels must be positive.");
        }
        if (MaxOutputWidth.HasValue && MaxOutputWidth.Value < 1) {
            throw new ArgumentOutOfRangeException(nameof(MaxOutputWidth));
        }
        if (MaxOutputHeight.HasValue && MaxOutputHeight.Value < 1) {
            throw new ArgumentOutOfRangeException(nameof(MaxOutputHeight));
        }
        if (!Enum.IsDefined(typeof(OfficeRasterOverflowBehavior), RasterOverflowBehavior)) {
            throw new ArgumentOutOfRangeException(nameof(RasterOverflowBehavior));
        }
        if (RasterEncoding.Metadata != null) {
            throw new ArgumentException("Image exports write their own metadata, so RasterEncoding.Metadata must stay null.", nameof(RasterEncoding));
        }
        if (RasterEncoding.Resolution != null) {
            ValidateDpi(RasterEncoding.Resolution.Horizontal, nameof(RasterEncoding.Resolution));
            ValidateDpi(RasterEncoding.Resolution.Vertical, nameof(RasterEncoding.Resolution));
        }
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxOutputs, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalRasterPixels, 1L);
        if (RenderTimeout != System.Threading.Timeout.InfiniteTimeSpan &&
            (RenderTimeout <= TimeSpan.Zero || RenderTimeout.TotalMilliseconds > int.MaxValue)) {
            throw new ArgumentOutOfRangeException(
                nameof(RenderTimeout),
                "Render timeout must be positive, no greater than Int32.MaxValue milliseconds, or infinite.");
        }
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDegreeOfParallelism, 1);
    }

    /// <summary>Rejects <see cref="SvgTextAsPaths"/> on a format whose SVG writer keeps text as text.</summary>
    protected void RejectSvgTextAsPaths(string format) {
        if (SvgTextAsPaths) throw new ArgumentException(format + " SVG output keeps text as text, so SvgTextAsPaths must stay false.", nameof(SvgTextAsPaths));
    }

    private static void ValidateDpi(double value, string name) {
        if (value <= 0D || double.IsNaN(value) || double.IsInfinity(value) || value > ushort.MaxValue) {
            throw new ArgumentOutOfRangeException(name, "Raster DPI must be finite, positive, and encodable by every shared raster format.");
        }
    }

    /// <summary>
    /// Resolves the raster scale for a surface measured in logical units, after the output size limits, preserving aspect ratio.
    /// </summary>
    internal double GetSvgRootScale(double scale) =>
        // Point-sized roots keep the physical size of the pixel output: 96 pixels are 72 points.
        SvgSizeUnit == OfficeSvgSizeUnit.Point ? scale * 72D / 96D : scale;

    /// <summary>
    /// The size an SVG reader sees for a root of <paramref name="pixels"/> CSS pixels: pixel roots are whole pixels,
    /// point roots keep their exact physical size, which a reader converts to the nearest CSS pixel.
    /// </summary>
    internal int GetSvgReportedDimension(double pixels) =>
        (int)Math.Max(1D, SvgSizeUnit == OfficeSvgSizeUnit.Point
            ? Math.Min(int.MaxValue, Math.Round(pixels))
            : OfficeRasterScaleLimiter.CeilingPixels(pixels));

    internal double GetEffectiveScale(double logicalWidth, double logicalHeight) {
        if (logicalWidth <= 0D || double.IsNaN(logicalWidth) || double.IsInfinity(logicalWidth)) {
            throw new ArgumentOutOfRangeException(nameof(logicalWidth));
        }
        if (logicalHeight <= 0D || double.IsNaN(logicalHeight) || double.IsInfinity(logicalHeight)) {
            throw new ArgumentOutOfRangeException(nameof(logicalHeight));
        }

        double scale = UnitScale;
        if (MaxOutputWidth.HasValue) {
            scale = Math.Min(scale, GetCeilingSafeMaximumScale(logicalWidth, MaxOutputWidth.Value));
        }
        if (MaxOutputHeight.HasValue) {
            scale = Math.Min(scale, GetCeilingSafeMaximumScale(logicalHeight, MaxOutputHeight.Value));
        }
        if (scale <= 0D || double.IsNaN(scale) || double.IsInfinity(scale)) {
            throw new ArgumentOutOfRangeException(nameof(logicalWidth), "The requested output bounds cannot be represented by a finite positive scale.");
        }
        return WithoutLengthRounding(logicalHeight, WithoutLengthRounding(logicalWidth, scale));
    }

    /// <summary>
    /// The scale without the pixel that a rounded length adds. Lengths are whole EMUs, so a size of 480 pixels can come back
    /// as 480.00004 pixels, which must not become 481.
    /// </summary>
    private double WithoutLengthRounding(double logicalDimension, double scale) {
        double pixels = logicalDimension * scale, nearest = Math.Round(pixels);
        double emu = scale * LogicalUnitsPerInch / 914400D;
        return nearest >= 1D && pixels - nearest <= emu && OfficeRasterScaleLimiter.CeilingPixels(pixels) > nearest
            ? (nearest - emu / 4D) / logicalDimension
            : scale;
    }

    private static double GetCeilingSafeMaximumScale(double logicalDimension, int maximumDimension) {
        double scale = maximumDimension / logicalDimension;
        while (scale > 0D && Math.Ceiling(logicalDimension * scale) > maximumDimension) {
            long bits = BitConverter.DoubleToInt64Bits(scale);
            if (bits <= 0L) return 0D;
            scale = BitConverter.Int64BitsToDouble(bits - 1L);
        }
        return scale;
    }
}
