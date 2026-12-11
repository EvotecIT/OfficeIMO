using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>Returns replacement bytes for one embedded picture, or false to keep the source bytes.</summary>
internal delegate bool OneNoteImageSubstitution(byte[] bytes, string? contentType, out byte[] substitute, out string substituteContentType);

/// <summary>Controls dependency-free OneNote page layout, rendering, and image export.</summary>
/// <remarks>
/// Pages are laid out in points. <see cref="OfficeImageExportOptions.Scale"/> 1 renders 96 pixels per inch.
/// Section and notebook exports select pages through <see cref="OfficeImageExportOptions.PageSelector"/>, which accepts
/// positions in the flattened page order and page titles.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OneNotePageRenderingOptions : OfficeImageExportOptions {
    /// <summary>Default maximum logical width or height contributed by one embedded image.</summary>
    public const double DefaultMaxImageDimensionPoints = 14_400D;

    /// <summary>Default maximum bytes materialized from one embedded image payload.</summary>
    public const long DefaultMaxImageBytes = 64L * 1024L * 1024L;

    private OfficeInkRenderOptions _ink = new OfficeInkRenderOptions();
    private OfficeMathRenderOptions _math = new OfficeMathRenderOptions();

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Parts of the page drawn into the output. Defaults to <see cref="OneNotePageContent.All"/>.</summary>
    public OneNotePageContent Content { get; set; } = OneNotePageContent.All;

    /// <summary>Maximum bytes materialized from any single lazy image payload.</summary>
    public long MaxImageBytes { get; set; } = DefaultMaxImageBytes;

    /// <summary>Maximum logical width or height inferred from an embedded image header, in points.</summary>
    public double MaxImageDimensionPoints { get; set; } = DefaultMaxImageDimensionPoints;

    /// <summary>Minimum width used for automatically sized pages, in points.</summary>
    public double AutomaticPageWidthPoints { get; set; } = 612D;

    /// <summary>Minimum height used for automatically sized pages, in points.</summary>
    public double AutomaticPageHeightPoints { get; set; } = 792D;

    /// <summary>Extra space retained beyond inferred content bounds, in points.</summary>
    public double AutomaticPagePaddingPoints { get; set; } = 36D;

    /// <summary>Default body font used when a OneNote run does not name one.</summary>
    public OfficeFontInfo DefaultFont { get; set; } = new OfficeFontInfo("Calibri", 11D);

    /// <summary>Ink-rendering settings.</summary>
    public OfficeInkRenderOptions Ink {
        get => _ink;
        set => _ink = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Mathematical-rendering settings.</summary>
    /// <remarks>
    /// Expressions are drawn in page points and use <see cref="OfficeImageExportOptions.Fonts"/> after any faces added to
    /// <see cref="OfficeMathRenderOptions.Fonts"/>. Output density comes from <see cref="OfficeImageExportOptions.Scale"/>, so
    /// <see cref="OfficeMathRenderOptions.Scale"/> must stay 1.
    /// </remarks>
    public OfficeMathRenderOptions Math {
        get => _math;
        set => _math = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Lets an output adapter replace embedded picture bytes its writer cannot carry natively,
    /// such as the visual PDF route converting a codec-only format to PNG for that picture alone.
    /// </summary>
    internal OneNoteImageSubstitution? ImageSubstitution { get; set; }

    /// <summary>
    /// Lets an output adapter replace characters its writer cannot render in the given font,
    /// such as the visual PDF route when no installed font covers a glyph.
    /// </summary>
    internal Func<string, OfficeFontInfo, string>? TextSubstitution { get; set; }

    internal bool Includes(OneNotePageContent content) => (Content & content) == content;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new OneNotePageRenderingOptions Clone() => (OneNotePageRenderingOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        OneNotePageRenderingOptions clone = CopyImageExportOptionsTo(new OneNotePageRenderingOptions());
        clone.Content = Content;
        clone.MaxImageBytes = MaxImageBytes;
        clone.MaxImageDimensionPoints = MaxImageDimensionPoints;
        clone.AutomaticPageWidthPoints = AutomaticPageWidthPoints;
        clone.AutomaticPageHeightPoints = AutomaticPageHeightPoints;
        clone.AutomaticPagePaddingPoints = AutomaticPagePaddingPoints;
        clone.DefaultFont = DefaultFont;
        clone.Ink = Ink.Clone();
        clone.Math = Math.Clone();
        clone.ImageSubstitution = ImageSubstitution;
        clone.TextSubstitution = TextSubstitution;
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        RejectSvgTextAsPaths("OneNote");
        if ((Content & ~OneNotePageContent.All) != 0) throw new ArgumentOutOfRangeException(nameof(Content));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxImageBytes, 1);
        ValidatePositive(MaxImageDimensionPoints, nameof(MaxImageDimensionPoints));
        ValidatePositive(AutomaticPageWidthPoints, nameof(AutomaticPageWidthPoints));
        ValidatePositive(AutomaticPageHeightPoints, nameof(AutomaticPageHeightPoints));
        if (double.IsNaN(AutomaticPagePaddingPoints) || double.IsInfinity(AutomaticPagePaddingPoints) || AutomaticPagePaddingPoints < 0D) {
            throw new ArgumentOutOfRangeException(nameof(AutomaticPagePaddingPoints));
        }
        ValidatePositive(DefaultFont.Size, nameof(DefaultFont));
        Ink.Validate();
        Math.Validate();
        if (Math.Scale != 1D) {
            throw new ArgumentOutOfRangeException(nameof(Math),
                "OneNote draws math in page points, so Math.Scale must stay 1. Set Scale on these options to change output density.");
        }
    }

    /// <summary>Math settings for one expression: the caller's math settings with the page fonts after the math fonts.</summary>
    internal OfficeMathRenderOptions CreateMathOptions() {
        OfficeMathRenderOptions math = Math.Clone();
        math.Fonts.AddRangePreservingExisting(Fonts);
        return math;
    }

    private static void ValidatePositive(double value, string name) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0D) throw new ArgumentOutOfRangeException(name);
    }
}

/// <summary>Parts of a OneNote page drawn into rendered output.</summary>
[Flags]
public enum OneNotePageContent {
    /// <summary>Only outlines, text and tables.</summary>
    None = 0,

    /// <summary>The page title.</summary>
    Title = 1,

    /// <summary>Embedded pictures, including printout backgrounds.</summary>
    Images = 2,

    /// <summary>Native ink strokes.</summary>
    Ink = 4,

    /// <summary>Typeset mathematical expressions. Without it, expressions are drawn as linear text.</summary>
    Math = 8,

    /// <summary>Placeholders for attachments and recordings.</summary>
    AttachmentPlaceholders = 16,

    /// <summary>Everything above. The default.</summary>
    All = Title | Images | Ink | Math | AttachmentPlaceholders
}
