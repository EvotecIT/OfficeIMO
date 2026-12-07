using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>Returns replacement bytes for one embedded picture, or false to keep the source bytes.</summary>
internal delegate bool OneNoteImageSubstitution(byte[] bytes, string? contentType, out byte[] substitute, out string substituteContentType);

/// <summary>Controls dependency-free OneNote page layout, rendering, and image export.</summary>
[PowerForge.Fluent.Fluent]
public class OneNotePageRenderingOptions : OfficeImageExportOptions {
    /// <summary>Default maximum logical width or height contributed by one embedded image.</summary>
    public const double DefaultMaximumImageDimensionPoints = 14_400D;

    /// <inheritdoc />
    public override double LogicalUnitsPerInch => 72D;

    /// <summary>Whether the page title is rendered.</summary>
    public bool IncludeTitle { get; set; } = true;

    /// <summary>Whether embedded pictures, including printout backgrounds, are rendered.</summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>Whether native ink strokes are rendered.</summary>
    public bool IncludeInk { get; set; } = true;

    /// <summary>Whether structured mathematical expressions are typeset.</summary>
    public bool IncludeMath { get; set; } = true;

    /// <summary>Whether attachment and recording placeholders are rendered.</summary>
    public bool IncludeAttachmentPlaceholders { get; set; } = true;

    /// <summary>Maximum bytes materialized from any single lazy image payload.</summary>
    public long MaxImageBytes { get; set; } = 64L * 1024L * 1024L;

    /// <summary>Maximum logical width or height inferred from an embedded image header, in points.</summary>
    public double MaximumImageDimensionPoints { get; set; } = DefaultMaximumImageDimensionPoints;

    /// <summary>Minimum width used for automatically sized pages, in points.</summary>
    public double AutomaticPageWidthPoints { get; set; } = 612D;

    /// <summary>Minimum height used for automatically sized pages, in points.</summary>
    public double AutomaticPageHeightPoints { get; set; } = 792D;

    /// <summary>Extra space retained beyond inferred content bounds, in points.</summary>
    public double AutomaticPagePaddingPoints { get; set; } = 36D;

    /// <summary>Default body font used when a OneNote run does not name one.</summary>
    public OfficeFontInfo DefaultFont { get; set; } = new OfficeFontInfo("Calibri", 11D);

    /// <summary>Reusable ink-rendering settings.</summary>
    public OfficeInkRenderOptions Ink { get; set; } = new OfficeInkRenderOptions();

    /// <summary>Reusable mathematical-rendering settings.</summary>
    public OfficeMathRenderOptions Math { get; set; } = new OfficeMathRenderOptions();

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

    /// <summary>Creates a detached copy.</summary>
    public OneNotePageRenderingOptions Clone() => CopyTo(new OneNotePageRenderingOptions());

    internal T CopyTo<T>(T clone) where T : OneNotePageRenderingOptions {
        CopyImageExportOptionsTo(clone);
        clone.IncludeTitle = IncludeTitle;
        clone.IncludeImages = IncludeImages;
        clone.IncludeInk = IncludeInk;
        clone.IncludeMath = IncludeMath;
        clone.IncludeAttachmentPlaceholders = IncludeAttachmentPlaceholders;
        clone.MaxImageBytes = MaxImageBytes;
        clone.MaximumImageDimensionPoints = MaximumImageDimensionPoints;
        clone.AutomaticPageWidthPoints = AutomaticPageWidthPoints;
        clone.AutomaticPageHeightPoints = AutomaticPageHeightPoints;
        clone.AutomaticPagePaddingPoints = AutomaticPagePaddingPoints;
        clone.DefaultFont = DefaultFont;
        clone.Ink = Ink?.Clone() ?? new OfficeInkRenderOptions();
        clone.Math = Math?.Clone() ?? new OfficeMathRenderOptions();
        clone.ImageSubstitution = ImageSubstitution;
        clone.TextSubstitution = TextSubstitution;
        return clone;
    }

    internal void Validate() {
        ValidateImageExportOptions();
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxImageBytes, 1);
        ValidatePositive(MaximumImageDimensionPoints, nameof(MaximumImageDimensionPoints));
        ValidatePositive(AutomaticPageWidthPoints, nameof(AutomaticPageWidthPoints));
        ValidatePositive(AutomaticPageHeightPoints, nameof(AutomaticPageHeightPoints));
        if (double.IsNaN(AutomaticPagePaddingPoints) || double.IsInfinity(AutomaticPagePaddingPoints) || AutomaticPagePaddingPoints < 0D) {
            throw new ArgumentOutOfRangeException(nameof(AutomaticPagePaddingPoints));
        }
        if (DefaultFont.Size <= 0D || double.IsNaN(DefaultFont.Size) || double.IsInfinity(DefaultFont.Size)) {
            throw new ArgumentOutOfRangeException(nameof(DefaultFont));
        }
        if (Ink == null) throw new InvalidOperationException("Ink rendering options cannot be null.");
        if (Math == null) throw new InvalidOperationException("Math rendering options cannot be null.");
    }

    private static void ValidatePositive(double value, string name) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0D) throw new ArgumentOutOfRangeException(name);
    }
}
