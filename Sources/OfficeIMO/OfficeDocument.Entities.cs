using OfficeIMO.Entities;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

namespace OfficeIMO;

public static partial class OfficeDocument {
    /// <summary>Finds entities in the file's Reader text projection without returning values or source labels.</summary>
    public static OfficeEntityReport InspectEntities(string path, EntityFinderOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        var finder = new EntityFinder(options: options);
        var settings = new OfficeInspectOptions();
        var document = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers(settings.Formats).Build()
            .ReadDocument(Path.GetFullPath(path), settings.Reader, cancellationToken);
        // Keep chunk boundaries hard. Adjacent pages or table rows need not belong to one identifier.
        var result = finder.Find(document.Chunks.Select(chunk => new EntityTextSegment(chunk.Text)), cancellationToken);
        var findings = new List<OfficeEntityFinding>();
        foreach (var match in result.Matches) {
            cancellationToken.ThrowIfCancellationRequested();
            findings.Add(new OfficeEntityFinding(match, document.Chunks[match.SegmentIndex].Location));
        }

        return new OfficeEntityReport(findings.AsReadOnly(), result.Truncated || HasIncompleteProjection(document, cancellationToken));
    }

    private static bool HasIncompleteProjection(OfficeDocumentReadResult document, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return document.Diagnostics.Any(d => d.Category == OfficeDocumentDiagnosticCategory.Limit ||
            d.Severity == OfficeDiagnosticSeverity.Error ||
            (document.Kind == ReaderInputKind.Pdf && d.Code == "reader-warning" && d.Location?.SourceBlockKind == "attachment") ||
            d.Code is "content-truncated" or "content-split" or "subtitle-invalid-block" or "notebook-content-truncated" or "archive-content-omitted" or
                "djvu.text.corrupt" or "EMAIL_ATTACHMENT_READER_FAILED" or
                "unsupported-content" or "parse-failed" or "read-failed") ||
            document.Metadata.Any(m => m.Id == "epub-chapters-complete" && string.Equals(m.Value, "False", StringComparison.OrdinalIgnoreCase)) ||
            document.Metadata.Any(m => string.Equals(m.Name, "SelectionLimitReached", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(m.Value, "True", StringComparison.OrdinalIgnoreCase)) ||
            document.NestedDocuments.Any(nested => HasIncompleteProjection(nested.Document, cancellationToken));
    }
}

/// <summary>Value-free findings from the projected text, excluding source metadata and raw diagnostics.</summary>
public sealed class OfficeEntityReport {
    internal OfficeEntityReport(IReadOnlyList<OfficeEntityFinding> findings, bool truncated) {
        Findings = findings;
        Truncated = truncated;
    }

    /// <summary>Recognized entities in projection order.</summary>
    public IReadOnlyList<OfficeEntityFinding> Findings { get; }

    /// <summary>Whether a reader limit, read error or recognition budget may have omitted findings.</summary>
    public bool Truncated { get; }
}

/// <summary>A recognized entity located within a Reader chunk. Coordinates refer to projected text.</summary>
public sealed class OfficeEntityFinding {
    internal OfficeEntityFinding(EntityMatch match, ReaderLocation location) {
        Kind = match.Kind.ToString();
        Scheme = match.Scheme.Id;
        Confidence = match.Confidence;
        ChunkIndex = match.SegmentIndex;
        Start = match.Start;
        Length = match.Length;
        PageNumber = location.PageNumber;
        Slide = location.Slide;
        BlockIndex = location.BlockIndex;
    }

    /// <summary>Entity category.</summary>
    public string Kind { get; }
    /// <summary>Registered scheme identifier.</summary>
    public string Scheme { get; }
    /// <summary>Recognition confidence from zero to one.</summary>
    public double Confidence { get; }
    /// <summary>Zero-based index into the default inspection's content chunks.</summary>
    public int ChunkIndex { get; }
    /// <summary>Zero-based UTF-16 offset in the chunk text.</summary>
    public int Start { get; }
    /// <summary>Span length in UTF-16 code units.</summary>
    public int Length { get; }
    /// <summary>Reader page number when available.</summary>
    public int? PageNumber { get; }
    /// <summary>Reader slide number when available.</summary>
    public int? Slide { get; }
    /// <summary>Reader block index when available.</summary>
    public int? BlockIndex { get; }
}
