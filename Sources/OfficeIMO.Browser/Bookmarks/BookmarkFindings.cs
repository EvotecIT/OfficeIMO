namespace OfficeIMO.Browser;

/// <summary>Counts what one read or write leaves out or changes, and reports each kind once with the first place it happened.</summary>
internal sealed class BookmarkFindings {
    internal const string Format = "Browser bookmarks";

    private sealed class Finding {
        internal int Count;
        internal OfficeConversionLossKind Kind;
        internal string? Location;
    }

    private readonly Dictionary<string, Finding> _findings = new(StringComparer.Ordinal);

    /// <param name="message">The finding, such as "Chromium browsers have no tags".</param>
    /// <param name="kind">How the output differs from the source.</param>
    /// <param name="node">The item it happened to.</param>
    /// <param name="count">How many items it concerns.</param>
    internal void Add(string message, OfficeConversionLossKind kind, BrowserBookmarkNode? node = null, int count = 1) {
        if (count == 0) return;
        if (!_findings.TryGetValue(message, out Finding? finding)) {
            string? location = node == null ? null : (node.Parent == null ? string.Empty : node.FolderPath + "/") + BookmarkText.PathSegment(node.Title);
            _findings[message] = finding = new Finding { Kind = kind, Location = location };
        }
        finding.Count += count;
    }

    /// <summary>Reports fields only the source browser has, by name.</summary>
    internal void AddNativeLoss(BrowserBookmarkNode node, string target) {
        foreach (string name in node.Native?.Meaningful ?? Array.Empty<string>())
            Add($"{target} have no place for the source's \"{name}\" field", OfficeConversionLossKind.Omission, node);
    }

    internal IEnumerable<OfficeDiagnostic> Diagnostics => _findings.Select(entry => {
        string count = entry.Value.Count == 1 ? " (1 item)." : " (" + entry.Value.Count.ToString(CultureInfo.InvariantCulture) + " items).";
        return Diagnostic(entry.Key + count, entry.Value.Kind, entry.Value.Location);
    });

    /// <summary>A finding that loses nothing uses <see cref="OfficeConversionLossKind.None"/> and is a warning for the reader.</summary>
    internal static OfficeDiagnostic Diagnostic(string message, OfficeConversionLossKind kind, string? location = null) => new(
        kind switch {
            OfficeConversionLossKind.None => "browser-notice",
            OfficeConversionLossKind.Approximation => OfficeDiagnosticCodes.ContentApproximated,
            _ => OfficeDiagnosticCodes.ContentOmitted
        }, OfficeDiagnosticSeverity.Warning, message, location, Format, kind);
}
