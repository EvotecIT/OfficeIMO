using System.Globalization;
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
    /// <summary>Pages of a PDF itself whose pictures may hold text that was not read, as a page selection such as 2,4-6.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? OcrPages { get; private set; }
    /// <summary>True when more pages follow the ones in <see cref="OcrPages"/>.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool OcrPagesTruncated { get; private set; }

    internal static ReaderToolExtraction FromDocument(OfficeDocumentReadResult document, int maxOcrPagesCharacters = 100) {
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
        // Page text recognition takes PDF files only, so other formats keep the status and counts without a page list.
        (string? pages, bool truncated) = needsRecognition && document.Kind == ReaderInputKind.Pdf ? DescribeOcrPages(document, maxOcrPagesCharacters) : (null, false);
        return new ReaderToolExtraction {
            Status = partial ? "partial" : needsRecognition ? "needs-ocr" : "read",
            DiagnosticCount = diagnostics,
            OcrCandidateCount = candidates,
            NeedsOcr = needsRecognition,
            OcrPages = pages,
            OcrPagesTruncated = truncated
        };
    }

    /// <summary>Drops about half of the listed entries, keeping at least one. Returns false when nothing can be dropped.</summary>
    internal bool ReduceOcrPages() {
        string[] entries = OcrPages?.Split(',') ?? [];
        if (entries.Length < 2) return false;
        OcrPages = string.Join(',', entries.Take(entries.Length / 2));
        return OcrPagesTruncated = true;
    }

    /// <summary>Leaves the list out of an answer that has no room for one entry; status and counts still report the pages.</summary>
    internal bool RemoveOcrPages() {
        if (OcrPages == null) return false;
        OcrPages = null;
        OcrPagesTruncated = false;
        return true;
    }

    private static (string? Pages, bool Truncated) DescribeOcrPages(OfficeDocumentReadResult document, int maxCharacters) {
        int[] pages = document.OcrCandidates.Select(static candidate => candidate.Location.PageNumber)
            .Concat(document.Diagnostics.Where(static diagnostic => diagnostic.Code == "ocr-needed").Select(static diagnostic => diagnostic.Location?.PageNumber))
            .OfType<int>().Distinct().Order().ToArray();
        var text = new StringBuilder();
        for (int index = 0; index < pages.Length; index++) {
            int first = pages[index];
            while (index + 1 < pages.Length && pages[index + 1] == pages[index] + 1) index++;
            string entry = pages[index] > first ? first + "-" + pages[index] : first.ToString(CultureInfo.InvariantCulture);
            // The whole answer has a character budget, and this list must not use it up. Whole entries keep it a valid selection.
            if (text.Length > 0 && text.Length + 1 + entry.Length > maxCharacters) return (text.ToString(), true);
            if (text.Length > 0) text.Append(',');
            text.Append(entry);
        }
        return (text.Length == 0 ? null : text.ToString(), false);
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
