using OfficeIMO.Reader;

namespace OfficeIMO.Tool.Agent;

/// <summary>Adapter-provided coordinates for a block, chunk, or diagnostic in the registered source.</summary>
internal sealed class AgentDocumentLocation {
    /// <summary>Virtual or nested source path when it differs from the outer document path.</summary>
    public string? Path { get; init; }
    public string? HeadingPath { get; init; }
    public string? BlockAnchor { get; init; }
    public string? Sheet { get; init; }
    public string? A1Range { get; init; }
    public int? Slide { get; init; }
    public int? Page { get; init; }
    public string? PageProvenance { get; init; }
    public int? StartLine { get; init; }
    public int? EndLine { get; init; }
    public int? TableIndex { get; init; }
    public OfficeDocumentRegion? Region { get; init; }

    internal static AgentDocumentLocation? From(
        OfficeDocumentReadResult document,
        ReaderLocation? location,
        IReadOnlyList<OfficeDocumentPageLocation>? pages = null) {
        if (location == null) return null;
        string? path = !string.Equals(location.Path, document.Source.Path, StringComparison.Ordinal) ? location.Path : null;
        int? page = location.PageNumber;
        OfficeDocumentRegion? region = null;
        if (pages is { Count: 1 }) {
            OfficeDocumentPageLocation sourcePage = pages[0];
            page = sourcePage.Number ?? page;
            if (sourcePage.Number.HasValue && sourcePage.Regions.Count == 1) {
                OfficeDocumentRegion candidate = sourcePage.Regions[0];
                if (double.IsFinite(candidate.X) && double.IsFinite(candidate.Y) &&
                    double.IsFinite(candidate.Width) && double.IsFinite(candidate.Height)) {
                    region = candidate;
                }
            }
        } else if (pages is { Count: > 1 }) {
            page = null;
        }
        return new AgentDocumentLocation {
            Path = path,
            HeadingPath = location.HeadingPath,
            BlockAnchor = location.BlockAnchor,
            Sheet = location.Sheet,
            A1Range = location.A1Range,
            Slide = location.Slide,
            Page = page,
            PageProvenance = page.HasValue ? document.GetPageProvenance().ToString() : null,
            StartLine = location.StartLine,
            EndLine = location.EndLine,
            TableIndex = location.TableIndex,
            Region = region
        };
    }
}
