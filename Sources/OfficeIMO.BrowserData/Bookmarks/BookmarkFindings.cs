namespace OfficeIMO.BrowserData;

/// <summary>Counts what one read or write leaves out or changes, and reports each kind once with the first place it happened.</summary>
internal sealed class BookmarkFindings {
    internal const string Format = "Browser bookmarks";

    private sealed class Finding {
        internal int Count;
        internal OfficeConversionLossKind Kind;
        internal OfficeDiagnosticSeverity Severity;
        internal string? Location;
    }

    private readonly Dictionary<string, Finding> _findings = new(StringComparer.Ordinal);
    private readonly bool _isForBackup;

    /// <param name="isForBackup">Whether the output is only for this library, so that what a browser would ignore in it isn't lost.</param>
    internal BookmarkFindings(bool isForBackup = false) => _isForBackup = isForBackup;

    /// <param name="message">The finding, such as "Chromium browsers have no tags".</param>
    /// <param name="kind">How the output differs from the source.</param>
    /// <param name="node">The item it happened to.</param>
    /// <param name="count">How many items it concerns.</param>
    /// <param name="severity">How much attention it needs.</param>
    internal void Add(string message, OfficeConversionLossKind kind, BrowserBookmarkNode? node = null, int count = 1, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning) {
        if (count == 0) return;
        if (!_findings.TryGetValue(message, out Finding? finding)) {
            string? location = node == null ? null : (node.Parent == null ? string.Empty : node.FolderPath + "/") + BookmarkText.PathSegment(node.Title);
            _findings[message] = finding = new Finding { Kind = kind, Severity = severity, Location = location };
        }
        finding.Count += count;
    }

    /// <summary>Adds a finding about something the file keeps but the browser ignores.</summary>
    internal void AddForBrowser(string message, OfficeConversionLossKind kind, BrowserBookmarkNode node) {
        if (!_isForBackup) Add(message, kind, node);
    }

    internal IEnumerable<OfficeDiagnostic> Diagnostics => _findings.Select(entry => {
        string count = entry.Value.Count == 1 ? " (1 item)." : " (" + entry.Value.Count.ToString(CultureInfo.InvariantCulture) + " items).";
        return Diagnostic(entry.Key + count, entry.Value.Kind, entry.Value.Location, severity: entry.Value.Severity);
    });

    /// <summary>A finding that loses nothing uses <see cref="OfficeConversionLossKind.None"/> and is there for the reader.</summary>
    internal static OfficeDiagnostic Diagnostic(string message, OfficeConversionLossKind kind, string? location = null, string format = Format,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning) => new(
        kind switch {
            OfficeConversionLossKind.None => "browser-notice",
            OfficeConversionLossKind.Approximation => OfficeDiagnosticCodes.ContentApproximated,
            _ => OfficeDiagnosticCodes.ContentOmitted
        }, severity, message, location, format, kind);
}
