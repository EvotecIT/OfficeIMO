namespace OfficeIMO.Reader;

/// <summary>Operation-local budgets, diagnostics and nested result capture. Iterator callers restore this scope on every move.</summary>
internal sealed class ReaderReadScope : IDisposable {
    // Applies when no depth limit is set. Nested content is read recursively, and an email inside an email, or an archive
    // inside an archive, can otherwise repeat until the process runs out of stack.
    private const int DefaultMaxNestedDepth = 64;
    // Applies when no document count is set, to documents at least this deep: each level can multiply the ones before it.
    // The members of an archive and their attachments are not counted. Each file of a batch or folder has its own count.
    private const int CountedNestedDepth = 3;
    private const int DefaultMaxDeepDocuments = 100_000;
    private readonly int[] _deepDocuments;
    private static readonly AsyncLocal<ReaderReadScope?> Active = new AsyncLocal<ReaderReadScope?>();
    private readonly ReaderReadScope? _previous;
    private readonly List<OfficeDocumentNestedResult> _nested;
    private readonly bool _captureDiagnostics;
    private List<OfficeDocumentDiagnostic>? _diagnostics;
    private Tuple<object, string>? _knownHash;
    internal static ReaderReadScope? Current => Active.Value;
    internal static bool CapturesDiagnostics => Current?._captureDiagnostics == true;
    internal ReaderOperationBudget? Budget { get; }
    internal int Depth { get; }
    internal ReaderProjection Projection { get; }
    private ReaderReadScope(ReaderOperationBudget? budget, int depth, bool activate,
        List<OfficeDocumentNestedResult>? nestedResults = null, ReaderProjection projection = ReaderProjection.Full,
        bool captureDiagnostics = false) {
        Budget = budget; Depth = depth; Projection = projection;
        _deepDocuments = depth == 0 || Active.Value == null ? new int[1] : Active.Value._deepDocuments;
        _captureDiagnostics = captureDiagnostics;
        _nested = nestedResults ?? new List<OfficeDocumentNestedResult>();
        if (activate) { _previous = Active.Value; Active.Value = this; }
    }
    /// <param name="options">The options of the read.</param>
    /// <param name="nested">Whether the read is one level below the current one.</param>
    /// <param name="captureDiagnostics">Whether the scope collects diagnostics recorded outside a result.</param>
    /// <param name="full">Reads everything, even when the current read asked for less.</param>
    internal static ReaderReadScope Enter(ReaderOptions? options, bool nested = false, bool captureDiagnostics = false, bool full = false) {
        var previous = Current;
        var budget = previous?.Budget ?? CreateBudget(options);
        int depth = (previous?.Depth ?? 0) + (nested ? 1 : 0);
        CheckDepth(budget, depth);
        if (nested && previous != null && depth >= CountedNestedDepth && budget?.NestedDocumentsMaximum == null
            && Interlocked.Increment(ref previous._deepDocuments[0]) > DefaultMaxDeepDocuments)
            throw ReaderLimit.Exceeded(nameof(ReaderResourceLimits.MaxNestedDocuments), DefaultMaxDeepDocuments);
        return new ReaderReadScope(budget, depth, activate: true,
            projection: full ? ReaderProjection.Full : ResolveProjection(options), captureDiagnostics: captureDiagnostics);
    }
    internal static ReaderReadScope CreateDetached(ReaderOptions? options) => new ReaderReadScope(
        Current?.Budget ?? CreateBudget(options),
        Current?.Depth ?? 0, activate: false,
        projection: ResolveProjection(options));
    internal static ReaderReadScope EnterContainer(ReaderOptions options) {
        var previous = Current;
        var budget = previous?.Budget ?? CreateBudget(options);
        int depth = (previous?.Depth ?? 0) + 1;
        CheckDepth(budget, depth);
        return new ReaderReadScope(budget, depth, activate: true, nestedResults: previous?._nested,
            projection: ResolveProjection(options));
    }
    private static void CheckDepth(ReaderOperationBudget? budget, int depth) {
        int maximum = budget?.NestedDepthMaximum ?? DefaultMaxNestedDepth;
        if (depth > maximum) throw ReaderLimit.Exceeded(nameof(ReaderResourceLimits.MaxNestedDepth), maximum);
    }
    internal static IDisposable Use(ReaderReadScope scope) {
        var previous = Active.Value; Active.Value = scope; return new Restore(previous);
    }
    private static ReaderOperationBudget? CreateBudget(ReaderOptions? options) =>
        options?.ResourceLimits == null && options?.Inspection == null ? null :
            new ReaderOperationBudget(options?.ResourceLimits ?? new ReaderResourceLimits(), options?.Inspection);
    private static ReaderProjection ResolveProjection(ReaderOptions? options) =>
        DocumentReaderEngine.NarrowestProjection(Current?.Projection ?? ReaderProjection.Full,
            DocumentReaderEngine.RequestedProjection(options));
    internal static OfficeDocumentReadResult Complete(OfficeDocumentReadResult result) {
        var scope = Current;
        if (scope == null) return result;
        DocumentReaderEngine.ApplyProjectionCapability(result, scope.Projection);
        if (scope.Projection == ReaderProjection.Text) {
            DocumentReaderEngine.ReduceToText(result);
        } else {
            lock (scope._nested) if (scope._nested.Count > 0)
                result.NestedDocuments = result.NestedDocuments.Concat(scope._nested).Distinct().ToArray();
        }
        lock (scope._nested) {
            if (scope._diagnostics is { Count: > 0 } diagnostics)
                result.Diagnostics = result.Diagnostics.Concat(diagnostics).ToArray();
        }
        scope.Budget?.AddDocument(result);
        return result;
    }
    internal static void AttachPendingNested(OfficeDocumentReadResult result) {
        var scope = Current;
        if (scope == null) return;
        lock (scope._nested) {
            if (scope._nested.Count == 0) return;
            result.NestedDocuments = result.NestedDocuments.Concat(scope._nested).Distinct().ToArray();
            scope._nested.Clear();
        }
    }
    internal static void RecordDiagnostics(IReadOnlyCollection<OfficeDocumentDiagnostic> diagnostics) {
        var scope = Current;
        if (scope?._captureDiagnostics != true || diagnostics.Count == 0) return;
        lock (scope._nested) (scope._diagnostics ??= new List<OfficeDocumentDiagnostic>()).AddRange(diagnostics);
    }
    // The engine hashes a source before its handler reads it. The handler takes that hash instead of reading it all again.
    internal static void RememberHash(object source, string? hash) {
        if (Current is { } scope) scope._knownHash = hash == null ? null : Tuple.Create(source, hash);
    }
    internal static string? KnownHash(object source) =>
        Current?._knownHash is { } known && known.Item1.Equals(source) ? known.Item2 : null;
    internal static void RecordNested(string path, OfficeDocumentReadResult document) {
        var scope = Current;
        if (scope == null) return;
        lock (scope._nested) scope._nested.Add(new OfficeDocumentNestedResult { Path = path, Document = document });
    }
    // Iterator scopes share budgets, but must release completed item captures between pulls.
    internal void ClearNestedResults() { lock (_nested) _nested.Clear(); }
    public void Dispose() { Active.Value = _previous; }
    private sealed class Restore : IDisposable {
        private readonly ReaderReadScope? _previous;
        internal Restore(ReaderReadScope? previous) { _previous = previous; }
        public void Dispose() { Active.Value = _previous; }
    }
}
