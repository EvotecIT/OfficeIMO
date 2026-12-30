using System.Globalization;
using System.Text;

namespace OfficeIMO.Reader;

/// <summary>Controls page-aware Markdown projection from a normalized read result.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDocumentPageMarkdownOptions {
    /// <summary>When true, prefixes each page with a portable HTML page marker.</summary>
    public bool IncludePageMarkers { get; set; } = true;
}

/// <summary>Markdown content and citation metadata for one page-like container.</summary>
public sealed class OfficeDocumentPageMarkdown {
    internal OfficeDocumentPageMarkdown(
        OfficeDocumentPage page,
        int totalPageCount,
        OfficeDocumentPageProvenance provenance,
        string markdown) {
        Page = page;
        TotalPageCount = totalPageCount;
        Provenance = provenance;
        Markdown = markdown;
    }

    /// <summary>Source page-like container.</summary>
    public OfficeDocumentPage Page { get; }

    /// <summary>Total physical page count known for the read operation.</summary>
    public int TotalPageCount { get; }

    /// <summary>How this page boundary was obtained.</summary>
    public OfficeDocumentPageProvenance Provenance { get; }

    /// <summary>Portable page-scoped Markdown.</summary>
    public string Markdown { get; }
}

public static partial class OfficeDocumentReadResultExtensions {
    /// <summary>
    /// Projects every page-like container into a separate Markdown value suitable for citations and RAG.
    /// </summary>
    public static IReadOnlyList<OfficeDocumentPageMarkdown> GetPageMarkdown(
        this OfficeDocumentReadResult document,
        OfficeDocumentPageMarkdownOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        OfficeDocumentPageMarkdownOptions effective = options ?? new OfficeDocumentPageMarkdownOptions();
        int total = document.GetTotalPageCount();
        OfficeDocumentPageProvenance provenance = document.GetPageProvenance();
        var pages = new List<OfficeDocumentPageMarkdown>();

        foreach (OfficeDocumentPage page in document.Pages ?? Array.Empty<OfficeDocumentPage>()) {
            var markdown = new StringBuilder();
            if (effective.IncludePageMarkers) {
                markdown.Append("<!-- page: ");
                markdown.Append(page.Number?.ToString(CultureInfo.InvariantCulture) ?? "?");
                if (total > 0) {
                    markdown.Append('/');
                    markdown.Append(total.ToString(CultureInfo.InvariantCulture));
                }
                markdown.Append("; provenance: ");
                markdown.Append(provenance);
                markdown.AppendLine(" -->");
                markdown.AppendLine();
            }

            var pageDocument = new OfficeDocumentReadResult { Pages = new[] { page } };
            IReadOnlyList<OfficeDocumentModelTraversal.ContentEntry> content = OfficeDocumentModelTraversal.ContentEntries(pageDocument);
            var tableLocations = content.Where(item => item.Table != null && !string.IsNullOrWhiteSpace(item.Location?.BlockAnchor))
                .GroupBy(item => item.Location!.BlockAnchor!, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.Select(item => item.Location!).ToArray(), StringComparer.Ordinal);
            // A block that holds more text after its table shows the table itself.
            var blockTables = new HashSet<ReaderLocation>(content.Where(static item => item.Block != null)
                .Select(item => FindStructuredTable(item, tableLocations) is ReaderLocation table && ExtendsPast(item, table) ? table : null).OfType<ReaderLocation>());
            foreach (OfficeDocumentModelTraversal.ContentEntry item in content) {
                if (item.Table != null) {
                    if (item.Location != null && blockTables.Contains(item.Location)) continue;
                    markdown.AppendLine(item.Table.ToMarkdownTable());
                    markdown.AppendLine();
                } else if (item.Block != null && !HasMatchingStructuredTable(item, tableLocations)) {
                    AppendBlockMarkdown(markdown, item.Block);
                }
            }

            pages.Add(new OfficeDocumentPageMarkdown(
                page,
                total,
                provenance,
                markdown.ToString().TrimEnd()));
        }

        return pages.AsReadOnly();
    }

    private static bool HasMatchingStructuredTable(OfficeDocumentModelTraversal.ContentEntry item, IReadOnlyDictionary<string, ReaderLocation[]> tables) =>
        FindStructuredTable(item, tables) is ReaderLocation table && !ExtendsPast(item, table);

    // A chunk that starts with a table takes the table's anchor, but may hold more text after it.
    private static bool ExtendsPast(OfficeDocumentModelTraversal.ContentEntry item, ReaderLocation table) => item.Location!.EndLine > table.EndLine;

    private static ReaderLocation? FindStructuredTable(OfficeDocumentModelTraversal.ContentEntry item, IReadOnlyDictionary<string, ReaderLocation[]> tables) {
        if (item.Block?.Kind != "table" || string.IsNullOrWhiteSpace(item.Location?.BlockAnchor)
            || !tables.TryGetValue(item.Location!.BlockAnchor!, out ReaderLocation[]? locations)) return null;
        ReaderLocation[] matches = locations.Where(location => OfficeDocumentModelTraversal.SameContainerWhenKnown(item.Location, location)).Take(2).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }

    /// <summary>
    /// Projects all page-like containers into one Markdown string separated by portable page markers.
    /// </summary>
    public static string ToPageMarkedMarkdown(this OfficeDocumentReadResult document) =>
        string.Join(
            Environment.NewLine + Environment.NewLine,
            document.GetPageMarkdown(new OfficeDocumentPageMarkdownOptions { IncludePageMarkers = true })
                .Select(static page => page.Markdown));

    private static void AppendBlockMarkdown(StringBuilder markdown, OfficeDocumentBlock block) {
        string text = block.Text ?? string.Empty;
        switch (block.Kind) {
            case "heading":
                int level = Math.Max(1, Math.Min(6, block.Level ?? 1));
                markdown.Append(new string('#', level));
                markdown.Append(' ');
                markdown.AppendLine(text);
                break;
            case "list-item":
                markdown.Append(ResolveMarkdownListMarker(block));
                markdown.Append(' ');
                markdown.AppendLine(text);
                break;
            default:
                markdown.AppendLine(text);
                break;
        }
        markdown.AppendLine();
    }

    private static string ResolveMarkdownListMarker(OfficeDocumentBlock block) {
        // CommonMark has decimal ordered markers and three bullet characters.
        // Keep the source glyph in Marker; project the logical index separately.
        if (block.ListIndex is >= 0 and <= 999999999)
            return block.ListIndex.Value.ToString(CultureInfo.InvariantCulture) + ".";
        string marker = block.Marker?.Trim() ?? string.Empty;
        if (marker is "-" or "+" or "*") return marker;
        if (marker.Length >= 2 && marker.Length <= 10 && (marker[marker.Length - 1] is '.' or ')')
            && marker.Take(marker.Length - 1).All(character => character >= '0' && character <= '9')) return marker;
        return "-";
    }
}
