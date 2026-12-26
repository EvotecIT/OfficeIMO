namespace OfficeIMO.Pdf;

/// <summary>Controls conversion of an existing PDF into a PDF/A archival file.</summary>
/// <remarks>
/// An encrypted source is converted when it was loaded with its owner password in <see cref="PdfLoadOptions.Password"/>:
/// PDF/A forbids encryption, so the converted file is written without it.
/// <para>
/// With <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/>, a conversion whose report
/// records a loss, such as a removed attachment or action, throws instead of returning the file.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the converted file. Conversion reports no progress and formats no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </para>
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfAExportOptions : OfficeOutputOptions {
    private PdfAFontSubstitution _fontSubstitution = PdfAFontSubstitution.InstalledFonts;

    /// <summary>
    /// Gets or sets the target profile: <see cref="PdfComplianceProfile.PdfA1B"/>, <see cref="PdfComplianceProfile.PdfA2B"/> (the default), <see cref="PdfComplianceProfile.PdfA2U"/>,
    /// <see cref="PdfComplianceProfile.PdfA3B"/>, <see cref="PdfComplianceProfile.PdfA3U"/>, <see cref="PdfComplianceProfile.PdfA4"/>
    /// or <see cref="PdfComplianceProfile.PdfA4F"/>. PDF/A-1b files are written as PDF 1.4 and
    /// cannot hold transparency, so a source that draws with any is refused. PDF/A-4 files are written as PDF 2.0; PDF/A-4f requires at least one
    /// embedded file in the source. Other profiles are rejected with <see cref="ArgumentException"/>.
    /// </summary>
    public PdfComplianceProfile Profile { get; set; } = PdfComplianceProfile.PdfA2B;

    /// <summary>
    /// Gets or sets the output intent to add. When <see langword="null"/> (the default), an existing PDF/A output intent is
    /// kept, or the built-in sRGB IEC61966-2.1 output intent is added. Supply one with a CMYK profile to convert files painted
    /// in device CMYK. A source that already has an output intent profile is refused, because PDF/A requires every output
    /// intent to share one profile.
    /// </summary>
    /// <remarks>
    /// The intent is written as a <c>GTS_PDFA1</c> output intent with its profile, output condition identifier, output
    /// condition, registry name and info. Its <see cref="PdfOutputIntent.Subtype"/> must be
    /// <see cref="PdfOutputIntentSubtype.GtsPdfA1"/>; <see cref="PdfOutputIntent.Policy"/> declares readiness for generated
    /// documents and is not used by conversion.
    /// </remarks>
    [PowerForge.Fluent.NoFluent]
    public PdfOutputIntent? OutputIntent { get; set; }

    [PowerForge.Fluent.FluentMutator]
    internal void SetOutputIntent(PdfOutputIntent? value) => OutputIntent = value;

    /// <summary>
    /// Gets or sets what happens to embedded files when the target is PDF/A-1, PDF/A-2 or PDF/A-4, which cannot carry arbitrary
    /// attachments. PDF/A-3 and PDF/A-4f keep attachments. Defaults to <see cref="PdfAAttachmentPolicy.Remove"/>.
    /// </summary>
    public PdfAAttachmentPolicy Attachments { get; set; } = PdfAAttachmentPolicy.Remove;

    /// <summary>
    /// Gets or sets where fonts the source does not embed may be found. Defaults to
    /// <see cref="PdfAFontSubstitution.InstalledFonts"/>.
    /// </summary>
    public PdfAFontSubstitution FontSubstitution {
        get => _fontSubstitution;
        set => _fontSubstitution = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfAExportOptions Clone() => (PdfAExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfAExportOptions {
            Profile = Profile,
            OutputIntent = OutputIntent?.Clone(),
            Attachments = Attachments,
            FontSubstitution = FontSubstitution
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PDF/A conversion");
        if (Progress != null) throw new ArgumentException("PDF/A conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (Profile == PdfComplianceProfile.PdfA4E) {
            throw new ArgumentException("PDF/A-4e conversion is not supported: it permits 3D and rich-media content that this converter does not check. Use PdfA4 or PdfA4F.", nameof(Profile));
        }
        if (Profile is not (PdfComplianceProfile.PdfA1B or PdfComplianceProfile.PdfA2B or PdfComplianceProfile.PdfA2U or PdfComplianceProfile.PdfA3B
            or PdfComplianceProfile.PdfA3U or PdfComplianceProfile.PdfA4 or PdfComplianceProfile.PdfA4F)) {
            throw new ArgumentException("PDF/A conversion supports PdfA1B, PdfA2B, PdfA2U, PdfA3B, PdfA3U, PdfA4 and PdfA4F.", nameof(Profile));
        }
        if (Attachments is not (PdfAAttachmentPolicy.Remove or PdfAAttachmentPolicy.Refuse)) {
            throw new ArgumentOutOfRangeException(nameof(Attachments), "The attachment policy is not a defined PdfAAttachmentPolicy value.");
        }
    }
}

/// <summary>Chooses what PDF/A conversion does with embedded files that the target profile cannot carry.</summary>
public enum PdfAAttachmentPolicy {
    /// <summary>Remove the embedded files and report each removal as an omission.</summary>
    Remove,
    /// <summary>Refuse the source, with a <see cref="PdfAConversionRefusalReason.EmbeddedFileNotAllowed"/> violation per file.</summary>
    Refuse
}
