using OfficeIMO.Email;

namespace OfficeIMO.Mhtml;

/// <summary>Settings for writing an MHTML archive.</summary>
/// <remarks>
/// Known semantic loss blocks the output by default. With <see cref="OfficeLossPolicy.Report"/> the archive is written and each
/// loss is a warning in the report.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MhtmlSaveOptions : OfficeOutputOptions {
    /// <summary>Creates MHTML save options with the defaults.</summary>
    public MhtmlSaveOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>Whether an unchanged archive is written from its preserved source bytes.</summary>
    public bool PreserveRawSource { get; set; }

    /// <summary>Maximum encoded characters on one Base64 line: a multiple of four from 4 through 996. Defaults to 76.</summary>
    public int Base64LineLength { get; set; } = 76;

    /// <summary>
    /// Policy for DKIM, DomainKey, and ARC headers when the archive is regenerated. Defaults to blocking.
    /// This does not verify signatures.
    /// </summary>
    public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; set; } = OfficeSignatureMutationPolicy.BlockSave;

    /// <summary>Creates an independent copy.</summary>
    public MhtmlSaveOptions Clone() => (MhtmlSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MhtmlSaveOptions {
            PreserveRawSource = PreserveRawSource,
            Base64LineLength = Base64LineLength,
            SignatureMutationPolicy = SignatureMutationPolicy
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("MHTML");
        if (!Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), SignatureMutationPolicy))
            throw new ArgumentOutOfRangeException(nameof(SignatureMutationPolicy));
        if (Base64LineLength < 4 || Base64LineLength > 996 || Base64LineLength % 4 != 0)
            throw new ArgumentOutOfRangeException(nameof(Base64LineLength), "Base64 line length must be a multiple of four from 4 through 996.");
    }

    // An archive is always one MIME message, whatever the file extension says.
    internal EmailSaveOptions ToMimeOptions() {
        Validate();
        return new EmailSaveOptions {
            Format = EmailFileFormat.Eml,
            PreserveRawSource = PreserveRawSource,
            Base64LineLength = Base64LineLength,
            SignatureMutationPolicy = SignatureMutationPolicy,
            LossPolicy = LossPolicy,
            FileConflict = FileConflict,
            MaxOutputBytes = MaxOutputBytes,
            Progress = Progress
        };
    }
}
