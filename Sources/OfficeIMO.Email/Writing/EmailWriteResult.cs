namespace OfficeIMO.Email;

/// <summary>Report of one email artifact save: what was written, how its content was chosen and what could not be kept.</summary>
public sealed class EmailWriteResult : OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailWriteResult(long bytesWritten, EmailFileFormat sourceFormat, EmailFileFormat targetFormat,
        IReadOnlyList<EmailDiagnostic> diagnostics, EmailArtifactSourceSelection sourceSelection,
        EmailConversionLossDisposition lossDisposition, EmailAttachmentContentLifetime attachmentContentLifetime, long itemsWritten = 1)
        : base(FormatName(sourceFormat), FormatName(targetFormat), itemsWritten, TimeSpan.Zero) {
        BytesWritten = bytesWritten;
        SourceFormat = sourceFormat;
        TargetFormat = targetFormat;
        NativeDiagnostics = diagnostics;
        _fidelityDiagnostics = EmailConversionReport.Project(diagnostics);
        SourceSelection = sourceSelection;
        LossDisposition = lossDisposition;
        AttachmentContentLifetime = attachmentContentLifetime;
    }

    /// <summary>Number of bytes written.</summary>
    public long BytesWritten { get; }

    /// <summary>Format represented by the input model before this operation.</summary>
    public EmailFileFormat SourceFormat { get; }

    /// <summary>Requested artifact format.</summary>
    public EmailFileFormat TargetFormat { get; }

    /// <summary>The email findings behind <see cref="OfficeConversionReport.Diagnostics"/>, with their limits, locations and suggested actions.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; }

    /// <summary>True when serialization produced at least one error diagnostic.</summary>
    public bool HasErrors {
        get {
            foreach (EmailDiagnostic diagnostic in NativeDiagnostics) {
                if (diagnostic.Severity == EmailDiagnosticSeverity.Error) return true;
            }
            return false;
        }
    }

    /// <summary>Whether preserved bytes or regenerated model content produced the artifact.</summary>
    public EmailArtifactSourceSelection SourceSelection { get; }

    /// <summary>Final disposition of known semantic loss.</summary>
    public EmailConversionLossDisposition LossDisposition { get; }

    /// <summary>Lifetime applied to attachment content sources during this operation.</summary>
    public EmailAttachmentContentLifetime AttachmentContentLifetime { get; }

    /// <summary>Stable diagnostic codes in emission order.</summary>
    public IReadOnlyList<string> DiagnosticCodes => NativeDiagnostics.Select(diagnostic => diagnostic.Code).ToArray();

    /// <summary>True when the original preserved bytes were emitted verbatim.</summary>
    public bool UsedPreservedSource => SourceSelection == EmailArtifactSourceSelection.PreservedSource;

    /// <summary>True when the save was blocked, accepted known semantic loss or failed.</summary>
    public override bool HasLoss => LossDisposition != EmailConversionLossDisposition.None || HasErrors || base.HasLoss;

    /// <inheritdoc />
    protected override IReadOnlyList<OfficeDiagnostic> GetDiagnostics() => _fidelityDiagnostics;

    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() =>
        new(Describe("The email artifact was not produced without semantic loss"), this);

    /// <summary>Throws when nothing usable was written: a refused loss as a conversion failure, anything else as invalid data.</summary>
    internal void ThrowIfFailed(string message) {
        if (!HasErrors) return;
        if (LossDisposition == EmailConversionLossDisposition.Blocked) throw new OfficeConversionException(Describe(message), this);
        throw new InvalidDataException(Describe(message));
    }

    internal EmailWriteResult At(string? path) => path == null ? this : (EmailWriteResult)WithOutputPath(path);

    private string Describe(string message) {
        EmailDiagnostic? diagnostic = NativeDiagnostics.FirstOrDefault(static item => item.Severity == EmailDiagnosticSeverity.Error)
            ?? NativeDiagnostics.FirstOrDefault(static item => item.DataLossRisk != EmailDataLossRisk.None);
        return diagnostic == null ? message + "." : string.Concat(message, ": ", diagnostic.Code, ": ", diagnostic.Message);
    }

    internal static string FormatName(EmailFileFormat format) => format switch {
        EmailFileFormat.Eml => "EML",
        EmailFileFormat.OutlookMsg => "MSG",
        EmailFileFormat.OutlookTemplate => "OFT",
        EmailFileFormat.Tnef => "TNEF",
        EmailFileFormat.Mbox => "MBOX",
        EmailFileFormat.Emlx => "EMLX",
        _ => "Email"
    };
}
