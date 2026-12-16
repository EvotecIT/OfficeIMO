namespace OfficeIMO.Invoicing;

/// <summary>Bounds reported diagnostics while retaining the severity of omitted findings.</summary>
internal sealed class InvoiceDiagnosticBuffer {
    internal const string IncompleteCode = "INV-DIAGNOSTICS-INCOMPLETE";
    private const int MaximumDetails = 999;
    private readonly List<InvoiceDiagnostic> _details = new List<InvoiceDiagnostic>();
    private int _omitted;
    private OfficeDiagnosticSeverity _omittedSeverity;
    private bool _workStopped;
    internal bool HasErrors { get; private set; }
    internal bool HasTruncated => _omitted != 0;
    internal void MarkWorkStopped() => _workStopped = true;

    internal void Add(InvoiceDiagnostic diagnostic) {
        if (diagnostic.Code == IncompleteCode) {
            MarkWorkStopped();
            Omit(OfficeDiagnosticSeverity.Error);
            return;
        }
        if (diagnostic.Severity == OfficeDiagnosticSeverity.Error) HasErrors = true;
        if (_details.Count < MaximumDetails) _details.Add(diagnostic);
        else Omit(diagnostic.Severity);
    }

    internal void Add(string code, string message, string location, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Error) {
        if (severity == OfficeDiagnosticSeverity.Error) HasErrors = true;
        if (_details.Count < MaximumDetails) _details.Add(new InvoiceDiagnostic(code, message, location, severity));
        else Omit(severity);
    }

    internal void AddRange(IEnumerable<InvoiceDiagnostic> diagnostics) {
        foreach (InvoiceDiagnostic diagnostic in diagnostics) Add(diagnostic);
    }

    private void Omit(OfficeDiagnosticSeverity severity) {
        if (_omitted < int.MaxValue) _omitted++;
        if (severity > _omittedSeverity) _omittedSeverity = severity;
    }

    internal List<InvoiceDiagnostic> ToList() {
        var result = new List<InvoiceDiagnostic>(_details);
        bool incomplete = _workStopped && !HasErrors;
        if (_omitted != 0) result.Add(new InvoiceDiagnostic(incomplete ? IncompleteCode : "INV-DIAGNOSTICS-TRUNCATED",
            incomplete
                ? "Diagnostic work stopped at the report limit; additional findings may have been omitted."
                : _omitted + " additional diagnostics were omitted; this summary retains their highest severity.",
            "Invoice", incomplete ? OfficeDiagnosticSeverity.Error : _omittedSeverity));
        return result;
    }
}
