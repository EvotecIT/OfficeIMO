namespace OfficeIMO.Rtf;

/// <summary>Options controlling RTF serialization and saving.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>, unlike other saves: files from
/// other programs often hold RTF destinations this model doesn't represent, and refusing them would block ordinary edits.
/// Set <see cref="OfficeLossPolicy.Fail"/> to refuse a save that leaves content out. <see cref="RtfDocument.ToRtf"/> delivers the report through <see cref="OfficeOutputOptions.OnReport"/>.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output.
/// RTF saves format no culture-dependent values and report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class RtfSaveOptions : OfficeOutputOptions {
    private string _fontFamily = "Calibri";

    /// <summary>Whether to emit a generator group from document metadata or the OfficeIMO default.</summary>
    public bool IncludeGenerator { get; set; } = true;

    /// <summary>Whether to emit an available Outlook/Exchange HTML encapsulation payload.</summary>
    public bool IncludeHtmlEncapsulation { get; set; } = true;

    /// <summary>Writes effective style formatting as body controls for native readers that require explicit formatting. The source model is unchanged; reopening the output materializes inherited formatting as direct values.</summary>
    public bool MaterializeStyleFormatting { get; set; } = true;

    /// <summary>
    /// Writes the RTF exactly as it was read, without semantic normalization: the original bytes when they were kept,
    /// otherwise the source syntax tree. Changes made to the document model are not written; use
    /// <see cref="RtfDocument.EditLossless"/> for targeted changes that keep the rest of the source. The document must have
    /// been read from RTF. Defaults to <see langword="false"/>.
    /// </summary>
    public bool PreserveSource { get; set; }

    /// <summary>Font family used when the document has no fonts.</summary>
    public string FontFamily {
        get => _fontFamily;
        set => _fontFamily = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Maximum number of RTF characters to produce, or <see langword="null"/> for no limit. Serialization stops with
    /// <see cref="OfficeLimitExceededException"/> as soon as the output exceeds the limit, before the whole document is built.
    /// </summary>
    public int? MaxCharacters { get; set; }

    /// <summary>The text encoding of saved bytes. Null writes UTF-8 without a byte-order mark.</summary>
    public Encoding? Encoding { get; set; }

    /// <summary>The encoding a save writes.</summary>
    internal Encoding EffectiveEncoding => Encoding ?? Utf8WithoutBom;

    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);

    /// <summary>Creates an independent copy.</summary>
    public RtfSaveOptions Clone() => (RtfSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new RtfSaveOptions {
            IncludeGenerator = IncludeGenerator,
            PreserveSource = PreserveSource,
            IncludeHtmlEncapsulation = IncludeHtmlEncapsulation,
            MaterializeStyleFormatting = MaterializeStyleFormatting,
            FontFamily = FontFamily,
            MaxCharacters = MaxCharacters,
            Encoding = Encoding is { IsReadOnly: false } ? (Encoding)Encoding.Clone() : Encoding
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("RTF");
        if (Progress != null) throw new ArgumentException("RTF saves report no progress, so Progress must stay null.", nameof(Progress));
        if (MaxCharacters < 1) throw new ArgumentOutOfRangeException(nameof(MaxCharacters), MaxCharacters, "The character limit must be positive.");
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static RtfSaveOptions CreateEffective(RtfSaveOptions? options) {
        RtfSaveOptions effective = options?.Clone() ?? new RtfSaveOptions();
        effective.Validate();
        return effective;
    }
}
