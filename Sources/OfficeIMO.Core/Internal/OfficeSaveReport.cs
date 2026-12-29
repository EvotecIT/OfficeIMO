using System.Diagnostics;

namespace OfficeIMO.Core.Internal;

/// <summary>
/// Collects what one native save drops or approximates and builds the report the save returns. A save that drops nothing
/// reports nothing.
/// </summary>
internal sealed class OfficeSaveReport {
    private readonly string _format;
    private readonly Stopwatch _timer = Stopwatch.StartNew();
    private readonly List<OfficeDiagnostic> _diagnostics = new();

    /// <param name="format">The document's format name, such as Word.</param>
    internal OfficeSaveReport(string format) => _format = format;

    internal void Add(OfficeDiagnostic diagnostic) => _diagnostics.Add(diagnostic);

    internal void Add(IEnumerable<OfficeDiagnostic> diagnostics) => _diagnostics.AddRange(diagnostics);

    /// <summary>What the save leaves out or approximates so far, in words.</summary>
    internal IEnumerable<string> Losses => _diagnostics.Where(diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None).Select(diagnostic => diagnostic.Message);

    /// <summary>
    /// Refuses the loss collected so far when the options don't accept it. Call before anything is written to the destination.
    /// </summary>
    internal void ThrowIfRefused(OfficeLossPolicy lossPolicy, string message) {
        if (lossPolicy != OfficeLossPolicy.Fail) return;
        OfficeConversionReport report = Complete(_format, null, 0);
        if (report.HasLoss) throw new OfficeConversionException(message, report);
    }

    /// <summary>The refusal of a save whose caller has already found the loss, with everything collected so far.</summary>
    internal OfficeConversionException Refused(string message, Exception? innerException = null) =>
        new(message, Complete(_format, null, 0), innerException);

    /// <summary>The refusal of one item, which its own report names. The save can go on, so its report stays without it.</summary>
    internal OfficeConversionException Refused(string message, OfficeDiagnostic finding) =>
        new(message, new OfficeConversionReport(_format, _format, null, 0, _timer.Elapsed, _diagnostics.Append(finding).ToList()));

    /// <summary>The report of a completed save to a path. The target is the file type its extension names.</summary>
    internal OfficeConversionReport ToPath(string path, long itemsWritten) {
        string extension = Path.GetExtension(path);
        return Complete(extension.Length > 1 ? extension.Substring(1).ToUpperInvariant() : _format, Path.GetFullPath(path), itemsWritten);
    }

    /// <summary>The report of a completed save to a stream, which has no output path.</summary>
    internal OfficeConversionReport ToStream(string target, long itemsWritten) => Complete(target, null, itemsWritten);

    private OfficeConversionReport Complete(string target, string? outputPath, long itemsWritten) =>
        new(_format, target, outputPath, itemsWritten, _timer.Elapsed, _diagnostics);
}
