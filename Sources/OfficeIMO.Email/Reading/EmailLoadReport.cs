namespace OfficeIMO.Email;

/// <summary>
/// Report of one message or mailbox load, delivered through <see cref="EmailLoadOptions.OnReport"/> or
/// <see cref="EmailMailboxLoadOptions.OnReport"/>. <see cref="OfficeConversionReport.ItemsWritten"/> counts the messages read.
/// </summary>
public sealed class EmailLoadReport : OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailLoadReport(EmailReadResult result)
        : this(result.Document.Format, result.Diagnostics, result.BytesRead, 1, result.ProcessingBudget) {
    }

    internal EmailLoadReport(EmailFileFormat format, IReadOnlyList<EmailDiagnostic> diagnostics, long bytesRead, long items,
        EmailProcessingBudgetSnapshot? processingBudget = null)
        : base(EmailSaveReport.FormatName(format), "Email", items, TimeSpan.Zero) {
        Format = format;
        NativeDiagnostics = diagnostics;
        BytesRead = bytesRead;
        ProcessingBudget = processingBudget ?? new EmailProcessingBudgetSnapshot(bytesRead, 0, 0, 0, 0, 0, 0);
        _fidelityDiagnostics = EmailConversionReport.Project(diagnostics);
    }

    /// <summary>Format the artifact was read as: <see cref="EmailFileFormat.Mbox"/> for a mailbox.</summary>
    public EmailFileFormat Format { get; }

    /// <summary>The reader's findings behind <see cref="OfficeConversionReport.Diagnostics"/>, with their limits, locations and suggested actions.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; }

    /// <summary>True when part of the source could not be read. The load still returns what was readable, and throws after this report is delivered when nothing was.</summary>
    public bool HasErrors => NativeDiagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    /// <summary>Number of source bytes consumed.</summary>
    public long BytesRead { get; }

    /// <summary>Aggregate resource usage observed across the root artifact and nested parsers.</summary>
    public EmailProcessingBudgetSnapshot ProcessingBudget { get; }

    /// <inheritdoc />
    protected override IReadOnlyList<OfficeDiagnostic> GetDiagnostics() => _fidelityDiagnostics;
}
