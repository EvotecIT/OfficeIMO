namespace OfficeIMO.Email.Store;

/// <summary>Result of a bounded email-store read.</summary>
internal sealed class EmailStoreReadResult {
    internal EmailStoreReadResult(EmailStoreContents store, IReadOnlyList<EmailDiagnostic> diagnostics, long bytesRead) {
        Store = store;
        Diagnostics = diagnostics;
        BytesRead = bytesRead;
    }

    /// <summary>Materialized store.</summary>
    public EmailStoreContents Store { get; }

    /// <summary>Structured diagnostics.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }

    /// <summary>Source length validated by the reader.</summary>
    public long BytesRead { get; }

    /// <summary>True when an error diagnostic was emitted.</summary>
    public bool HasErrors => Diagnostics.Any(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
}
