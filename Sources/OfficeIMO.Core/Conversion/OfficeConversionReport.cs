namespace OfficeIMO;

/// <summary>
/// The common record of a completed conversion or format stage. Format-owned reports derive from it and add their typed evidence.
/// Conversion failures throw rather than return a failed report.
/// </summary>
public class OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic>? _diagnostics;
    private IReadOnlyList<OfficeDiagnostic> _writerDiagnostics = Array.Empty<OfficeDiagnostic>();
    private IReadOnlyList<string>? _outputFiles;

    /// <summary>Creates a report, taking a defensive snapshot of all diagnostics.</summary>
    /// <param name="source">Source path, format, or in-memory source description.</param>
    /// <param name="target">Target path, format, or in-memory target description.</param>
    /// <param name="outputPath">Written file path, or null for an in-memory or stream conversion.</param>
    /// <param name="itemsWritten">Number of pages or logical items written, as defined by the converter.</param>
    /// <param name="elapsed">Elapsed conversion time.</param>
    /// <param name="diagnostics">Completed-stage diagnostics, or null for none.</param>
    public OfficeConversionReport(string source, string target, string? outputPath = null, long itemsWritten = 0,
        TimeSpan elapsed = default, IEnumerable<OfficeDiagnostic>? diagnostics = null) : this(source, target) {
        ArgumentOutOfRangeException.ThrowIfNegative(itemsWritten);
        if (elapsed < TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(elapsed));
        var snapshot = diagnostics == null ? new List<OfficeDiagnostic>() : new List<OfficeDiagnostic>(diagnostics);
        if (snapshot.Any(d => d == null)) throw new ArgumentException("Diagnostics cannot contain null entries.", nameof(diagnostics));
        OutputPath = outputPath;
        ItemsWritten = itemsWritten;
        Elapsed = elapsed;
        _diagnostics = snapshot.AsReadOnly();
    }

    /// <summary>Creates a format-owned report whose diagnostics come from <see cref="GetDiagnostics"/>.</summary>
    /// <param name="source">Source format or description.</param>
    /// <param name="target">Target format or description.</param>
    protected OfficeConversionReport(string source, string target) {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(target);
        Source = source;
        Target = target;
    }

    /// <summary>
    /// Creates a format-owned report with item and timing totals whose diagnostics come from <see cref="GetDiagnostics"/>
    /// each time they are read, for findings a format records after the report is created.
    /// </summary>
    /// <param name="source">Source path, format, or in-memory source description.</param>
    /// <param name="target">Target format or description.</param>
    /// <param name="itemsWritten">Number of pages or logical items written, as defined by the format.</param>
    /// <param name="elapsed">Elapsed time.</param>
    protected OfficeConversionReport(string source, string target, long itemsWritten, TimeSpan elapsed) : this(source, target) {
        ArgumentOutOfRangeException.ThrowIfNegative(itemsWritten);
        if (elapsed < TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(elapsed));
        ItemsWritten = itemsWritten;
        Elapsed = elapsed;
    }

    /// <summary>Creates a format-owned report named after the format that owns the derived type.</summary>
    protected OfficeConversionReport() {
        string format = FormatOf(GetType());
        Source = format;
        Target = format;
    }

    /// <summary>Gets the source path, format or description.</summary>
    public string Source { get; }
    /// <summary>Gets the target path, format or description.</summary>
    public string Target { get; }
    /// <summary>Gets the written path, or null for a stream or in-memory result. A save of several images reports their folder.</summary>
    public string? OutputPath { get; internal set; }
    /// <summary>
    /// Gets the full paths of the main files written, in order: every image of <c>SaveAsImages</c> under the name it really got, so
    /// <see cref="OfficeFileConflictPolicy.Rename"/> shows its numbered names, and otherwise <see cref="OutputPath"/> alone. Empty
    /// for a stream or in-memory result.
    /// </summary>
    public IReadOnlyList<string> OutputFiles => _outputFiles ?? (OutputPath == null ? Array.Empty<string>() : new[] { OutputPath });
    /// <summary>Gets pages or logical items written, as defined by the converter.</summary>
    public long ItemsWritten { get; internal set; }
    /// <summary>Gets elapsed conversion time.</summary>
    public TimeSpan Elapsed { get; }
    /// <summary>Gets the common diagnostics. Format-owned reports keep their typed findings in their own members.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics {
        get {
            // Format-owned findings can still grow after the writer's were attached, so the two are joined on each read.
            IReadOnlyList<OfficeDiagnostic> own = _diagnostics ?? GetDiagnostics()
                ?? throw new InvalidOperationException($"{GetType().FullName} returned null diagnostics.");
            return _writerDiagnostics.Count == 0 ? own : new List<OfficeDiagnostic>(own.Concat(_writerDiagnostics)).AsReadOnly();
        }
    }
    /// <summary>Gets whether the report describes an approximation, omission, failure or unassessed content.</summary>
    public virtual bool HasLoss => Diagnostics.Any(static d => d.LossKind != OfficeConversionLossKind.None);

    /// <summary>
    /// Returns a copy of the report that names <paramref name="path"/> as the written file, for output first written elsewhere and then
    /// moved into place. The copy keeps the runtime type, diagnostics and native evidence.
    /// </summary>
    public OfficeConversionReport WithOutputPath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var copy = (OfficeConversionReport)MemberwiseClone();
        copy.OutputPath = path;
        copy._outputFiles = null;
        return copy;
    }

    /// <summary>Attaches the files of a folder save to a separate report, preserving its runtime type and native evidence.</summary>
    internal OfficeConversionReport WithOutputFiles(IEnumerable<string> paths) {
        var copy = (OfficeConversionReport)MemberwiseClone();
        copy._outputFiles = new List<string>(paths).AsReadOnly();
        return copy;
    }

    /// <summary>Adds the writer's findings to a separate report, preserving its runtime type and native evidence.</summary>
    internal OfficeConversionReport WithAddedDiagnostics(IReadOnlyList<OfficeDiagnostic> added) {
        if (added.Count == 0) return this;
        var copy = (OfficeConversionReport)MemberwiseClone();
        copy._writerDiagnostics = new List<OfficeDiagnostic>(_writerDiagnostics.Concat(added)).AsReadOnly();
        return copy;
    }

    /// <summary>Throws an <see cref="OfficeConversionException"/> carrying this report if any fidelity loss is reported.</summary>
    public void ThrowIfLoss() {
        if (HasLoss) throw CreateLossException();
    }

    /// <summary>Produces the common diagnostics of a format-owned report.</summary>
    protected virtual IReadOnlyList<OfficeDiagnostic> GetDiagnostics() => Array.Empty<OfficeDiagnostic>();

    /// <summary>Creates the exception thrown by <see cref="ThrowIfLoss"/>. Format-owned reports can attach typed evidence.</summary>
    protected virtual OfficeConversionException CreateLossException() =>
        new OfficeConversionException("The conversion reported fidelity loss. Inspect the report diagnostics for details.", this);

    private static string FormatOf(Type type) {
        string? ns = type.Namespace;
        if (string.IsNullOrEmpty(ns) || ns == "OfficeIMO") return "OfficeIMO";
        return ns!.StartsWith("OfficeIMO.", StringComparison.Ordinal) ? ns.Substring("OfficeIMO.".Length) : ns;
    }
}
