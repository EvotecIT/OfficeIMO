using System.Text.Json.Serialization;
using OfficeIMO.Reader;

namespace OfficeIMO.Tool.Commands.Reader;

/// <summary>Completeness evidence reported by the adapter for the selected projection.</summary>
internal sealed class ReaderToolExtraction {
    /// <summary>Either read, partial, or needs-ocr. Read describes the selected projection.</summary>
    public string Status { get; init; } = "read";
    public int DiagnosticCount { get; init; }
    public int OcrCandidateCount { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool NeedsOcr { get; init; }

    internal static ReaderToolExtraction FromDocument(OfficeDocumentReadResult document) {
        bool partial = false;
        int diagnostics = 0;
        int candidates = 0;
        bool needsRecognition = false;
        var pending = new Stack<OfficeDocumentReadResult>();
        pending.Push(document);
        while (pending.TryPop(out OfficeDocumentReadResult? current)) {
            diagnostics += current.Diagnostics.Count;
            candidates += current.OcrCandidates.Count;
            needsRecognition |= RequiresOcr(current);
            partial |= current.Tables.Any(static table => table.Truncated) || current.Diagnostics.Any(IndicatesOmission);
            foreach (OfficeDocumentNestedResult nested in current.NestedDocuments) pending.Push(nested.Document);
        }
        return new ReaderToolExtraction {
            Status = partial ? "partial" : needsRecognition ? "needs-ocr" : "read",
            DiagnosticCount = diagnostics,
            OcrCandidateCount = candidates,
            NeedsOcr = needsRecognition
        };
    }

    // Ordinary embedded images can be OCR candidates even when the owner extracted native text from that container.
    private static bool RequiresOcr(OfficeDocumentReadResult document) =>
        document.OcrCandidates.Any(static candidate => candidate.TextBlockCount == 0) ||
        document.Kind == ReaderInputKind.Pdf &&
            (document.OcrCandidates.Count > 0 || document.Diagnostics.Any(static diagnostic => diagnostic.Code == "ocr-needed"));

    private static bool IndicatesOmission(OfficeDocumentDiagnostic diagnostic) =>
        diagnostic.Severity == OfficeDocumentDiagnosticSeverity.Error ||
        diagnostic.Severity == OfficeDocumentDiagnosticSeverity.Warning &&
            (diagnostic.Category is OfficeDocumentDiagnosticCategory.Content or OfficeDocumentDiagnosticCategory.Limit ||
             diagnostic.Code is "parse-failed" or "read-failed");
}
