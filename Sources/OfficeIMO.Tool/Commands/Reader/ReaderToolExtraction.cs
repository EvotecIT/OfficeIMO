using System.Text;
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
    /// <summary>Pages of the document itself whose pictures may hold text that was not read, such as 2,4-6. A long list ends with three dots.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? OcrPages { get; init; }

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
            NeedsOcr = needsRecognition,
            OcrPages = needsRecognition ? DescribeOcrPages(document) : null
        };
    }

    private static string? DescribeOcrPages(OfficeDocumentReadResult document) {
        int[] pages = document.OcrCandidates.Select(static candidate => candidate.Location.PageNumber)
            .Concat(document.Diagnostics.Where(static diagnostic => diagnostic.Code == "ocr-needed").Select(static diagnostic => diagnostic.Location?.PageNumber))
            .OfType<int>().Distinct().Order().ToArray();
        var text = new StringBuilder();
        for (int index = 0; index < pages.Length; index++) {
            int first = pages[index];
            while (index + 1 < pages.Length && pages[index + 1] == pages[index] + 1) index++;
            if (text.Length > 0) text.Append(',');
            // The whole answer has a character budget, and this list must not use it up.
            if (text.Length > 100) return text.Append("...").ToString();
            text.Append(first);
            if (pages[index] > first) text.Append('-').Append(pages[index]);
        }
        return text.Length == 0 ? null : text.ToString();
    }

    // Ordinary embedded images can be OCR candidates even when the owner extracted native text from that container.
    private static bool RequiresOcr(OfficeDocumentReadResult document) =>
        document.OcrCandidates.Any(static candidate => candidate.TextBlockCount == 0) ||
        document.Kind == ReaderInputKind.Pdf &&
            (document.OcrCandidates.Count > 0 || document.Diagnostics.Any(static diagnostic => diagnostic.Code == "ocr-needed"));

    private static bool IndicatesOmission(OfficeDocumentDiagnostic diagnostic) =>
        diagnostic.Severity == OfficeDiagnosticSeverity.Error ||
        diagnostic.Severity == OfficeDiagnosticSeverity.Warning &&
            (diagnostic.Category is OfficeDocumentDiagnosticCategory.Content or OfficeDocumentDiagnosticCategory.Limit ||
             diagnostic.Code is "parse-failed" or "read-failed");
}
