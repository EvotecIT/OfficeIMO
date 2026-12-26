namespace OfficeIMO.Email;

/// <summary>Result of a bounded email artifact read.</summary>
internal sealed class EmailReadResult : IDisposable {
    private IDisposable? _resources;
    private bool _disposed;

    internal EmailReadResult(EmailDocument document, IReadOnlyList<EmailDiagnostic> diagnostics, long bytesRead,
        IDisposable? resources = null, EmailProcessingBudgetSnapshot? processingBudget = null) {
        Document = document;
        Diagnostics = diagnostics;
        BytesRead = bytesRead;
        _resources = resources;
        ProcessingBudget = processingBudget ?? new EmailProcessingBudgetSnapshot(bytesRead, 0, 0, 0, 0, 0, 0);
    }

    /// <summary>Parsed artifact document.</summary>
    public EmailDocument Document { get; }

    /// <summary>Structured compatibility and fidelity diagnostics.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }

    /// <summary>True when parsing produced at least one error diagnostic.</summary>
    public bool HasErrors {
        get {
            foreach (EmailDiagnostic diagnostic in Diagnostics) {
                if (diagnostic.Severity == OfficeDiagnosticSeverity.Error) return true;
            }
            return false;
        }
    }

    /// <summary>Number of source bytes consumed.</summary>
    public long BytesRead { get; }

    /// <summary>Aggregate resource usage observed across the root artifact and nested parsers.</summary>
    public EmailProcessingBudgetSnapshot ProcessingBudget { get; }

    /// <summary>True when retained attachment payloads are reopenable file-backed sources.</summary>
    public bool UsesFileBackedContent => _resources is EmailReadWorkspace workspace && workspace.HasContent;

    // Transfers temporary-content ownership to a store session without retaining the whole document graph.
    internal IDisposable? DetachResources() {
        if (_disposed) throw new ObjectDisposedException(nameof(EmailReadResult));
        IDisposable? resources = _resources;
        _resources = null;
        return resources;
    }

    /// <summary>Deletes temporary content owned by a streaming read result.</summary>
    public void Dispose() {
        if (_disposed) return;
        _resources?.Dispose();
        _disposed = true;
    }
}
