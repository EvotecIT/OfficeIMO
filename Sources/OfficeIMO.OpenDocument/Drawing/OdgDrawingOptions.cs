namespace OfficeIMO.OpenDocument;

/// <summary>Controls how Draw pages are projected into <see cref="OfficeIMO.Drawing.OfficeDrawing"/> scenes.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> <see cref="OfficeLossPolicy.Fail"/> rejects approximated shapes too; to accept
/// those, keep <see cref="OfficeLossPolicy.Report"/> and call <see cref="OdfConversionReport.RequireNoSkippedOrUnsupported"/> on the
/// report delivered to <see cref="OfficeOutputOptions.OnReport"/>. The projection writes no file and reports no progress, so
/// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdgDrawingOptions : OfficeOutputOptions {
    /// <summary>Gets or sets whether print-visible layers are used instead of screen-visible layers.</summary>
    public bool ForPrint { get; set; }

    /// <summary>Gets or sets the maximum source page count accepted by <see cref="OdgDocument.ToDrawings"/> before any page is projected. Default: 1000.</summary>
    public int MaxPages { get; set; } = 1000;

    /// <summary>Gets or sets deterministic date/time field evaluation. Null keeps the saved display text.</summary>
    public OdfDateTimeFieldProjectionOptions? DateTimeFields { get; set; }

    /// <summary>Gets or sets caller-supplied fonts and shaping used for text fitting, clipping and the returned drawings.</summary>
    /// <remarks>The returned drawing retains the profile's resources. Changing those resources later can change text layout without updating the loss report.</remarks>
    public global::OfficeIMO.Drawing.OfficeRenderingProfile? RenderingProfile { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdgDrawingOptions Clone() => (OdgDrawingOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdgDrawingOptions {
            ForPrint = ForPrint,
            MaxPages = MaxPages,
            DateTimeFields = DateTimeFields?.Clone(),
            RenderingProfile = RenderingProfile
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Draw page projection");
        if (Progress != null) throw new ArgumentException("Draw page projection reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxPages < 1) throw new ArgumentOutOfRangeException(nameof(MaxPages), "At least one page must be allowed.");
        if (!Enum.IsDefined(typeof(OfficeLossPolicy), LossPolicy)) throw new ArgumentOutOfRangeException(nameof(LossPolicy));
    }

    internal static OdgDrawingOptions CreateEffective(OdgDrawingOptions? options) {
        OdgDrawingOptions effective = options?.Clone() ?? new OdgDrawingOptions();
        effective.Validate();
        return effective;
    }
}
