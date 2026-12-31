namespace OfficeIMO.Pdf;

/// <summary>
/// Holds layout warnings until a layout candidate is accepted. Rejected stabilization passes
/// cannot retain provisional clipping bounds or mutate the options' diagnostic deduplication caches.
/// </summary>
internal sealed class PdfLayoutDiagnosticBuffer : IDisposable {
    private static readonly System.Threading.AsyncLocal<PdfLayoutDiagnosticBuffer?> Active = new();
    private readonly PdfLayoutDiagnosticBuffer? previous;
    private readonly PdfConversionReport? owner;
    private readonly List<Action> pending = new();
    // Findings of table cells can number in the hundreds of thousands, so they are kept as cells rather than as actions.
    private readonly List<(PdfTableCellDiagnosticSummary Summary, PdfTableCellDiagnosticFindings Findings)> tableCells = new();
    private bool disposed;

    internal PdfLayoutDiagnosticBuffer(PdfConversionReport? owner) {
        this.owner = owner;
        previous = Active.Value;
        Active.Value = this;
    }

    internal static bool TryCapture(PdfConversionReport owner, Action record) {
        if (Find(owner) is not { } buffer) return false;
        buffer.pending.Add(record);
        owner.NoteBuffered();
        return true;
    }

    /// <summary>The place for a finding of <paramref name="summary"/> until its layout is accepted, or null when no layout is running.</summary>
    internal static PdfTableCellDiagnosticFindings? CaptureTableCells(PdfConversionReport owner, PdfTableCellDiagnosticSummary summary) {
        if (Find(owner) is not { } buffer) return null;
        owner.NoteBuffered();
        foreach (var entry in buffer.tableCells)
            if (ReferenceEquals(entry.Summary, summary)) return entry.Findings;
        var findings = new PdfTableCellDiagnosticFindings();
        buffer.tableCells.Add((summary, findings));
        return findings;
    }

    private static PdfLayoutDiagnosticBuffer? Find(PdfConversionReport? owner) {
        // Options clones retain the report that owns their layout operation.
        // An independent nested write must complete its own report immediately.
        for (PdfLayoutDiagnosticBuffer? buffer = Active.Value; buffer != null; buffer = buffer.previous)
            if (!buffer.disposed && ReferenceEquals(buffer.owner, owner)) return buffer;
        return null;
    }

    internal void Commit() {
#if NETSTANDARD2_0 || NET472
        if (disposed) throw new ObjectDisposedException(nameof(PdfLayoutDiagnosticBuffer));
#else
        ObjectDisposedException.ThrowIf(disposed, this);
#endif
        Active.Value = previous;
        disposed = true;
        try {
            foreach (Action record in pending) record();
            foreach (var (summary, findings) in tableCells)
                findings.AddTo(owner == null ? summary.Findings : CaptureTableCells(owner, summary) ?? summary.Findings);
        } finally {
            pending.Clear();
            tableCells.Clear();
        }
    }

    public void Dispose() {
        if (disposed) return;
        Active.Value = previous;
        pending.Clear();
        tableCells.Clear();
        disposed = true;
    }
}
