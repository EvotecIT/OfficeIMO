using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    private static IReadOnlyList<OfficeDocumentDiagnostic> BuildDocumentDiagnostics(
        IReadOnlyList<ReaderChunk> chunks,
        IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates,
        PdfDocumentPreflight? preflight, IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source, bool hasPageOutcomes,
        IReadOnlyList<int>? unreviewedImagePages = null) {
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        AddMissingPageDiagnostics(diagnostics, pages, source);
        // An inspection read already reports every page whose text could not be decoded.
        if (!hasPageOutcomes) AddOmittedTextDiagnostics(diagnostics, pages, source);
        if (PdfLogicalPage.DescribeSkippedBodyText(pages) is { } skippedBodyText) {
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Content,
                Code = PdfLogicalPage.SkippedBodyTextCode,
                Message = skippedBodyText,
                IsRecoverable = true
            });
        }
        AddChunkWarnings(diagnostics, chunks);
        AddOcrDiagnostics(diagnostics, ocrCandidates);
        AddUnreviewedImageDiagnostic(diagnostics, unreviewedImagePages);
        AddPdfPreflightDiagnostics(diagnostics, preflight);

        return diagnostics.Count == 0 ? Array.Empty<OfficeDocumentDiagnostic>() : diagnostics.AsReadOnly();
    }

    private static void AddMissingPageDiagnostics(List<OfficeDocumentDiagnostic> diagnostics, IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source) {
        for (int index = 0; index < pages.Count; index++) {
            if (!pages[index].IsMissingFromSource) continue;
            int pageNumber = pages[index].PageNumber;
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Content,
                Code = "pdf-page-unreadable",
                Message = BuildMissingPageMessage(pageNumber),
                IsRecoverable = true,
                Location = InspectionLocation(source, pageNumber, GetPageSelectionIndex(source, index))
            });
        }
    }

    private static void AddOmittedTextDiagnostics(List<OfficeDocumentDiagnostic> diagnostics, IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source) {
        for (int index = 0; index < pages.Count; index++) {
            PdfLogicalPage page = pages[index];
            string[] reasons = page.Analysis.TextDecodingDiagnostics.Select(static item => item.Message).Distinct(StringComparer.Ordinal).ToArray();
            if (reasons.Length == 0) continue;
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Content,
                Code = "pdf-page-unmappable-text",
                Message = "PDF page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + " has text that could not be read. " + string.Join(" ", reasons),
                IsRecoverable = true,
                Location = InspectionLocation(source, page.PageNumber, GetPageSelectionIndex(source, index))
            });
        }
    }

    private static void AddChunkWarnings(List<OfficeDocumentDiagnostic> diagnostics, IReadOnlyList<ReaderChunk> chunks) {
        for (int i = 0; i < chunks.Count; i++) {
            ReaderChunk chunk = chunks[i];
            if (chunk.Warnings == null) {
                continue;
            }

            for (int warningIndex = 0; warningIndex < chunk.Warnings.Count; warningIndex++) {
                diagnostics.Add(new OfficeDocumentDiagnostic {
                    Severity = OfficeDiagnosticSeverity.Warning,
                    Code = "reader-warning",
                    Message = chunk.Warnings[warningIndex],
                    Location = chunk.Location
                });
            }
        }
    }

    private static void AddOcrDiagnostics(List<OfficeDocumentDiagnostic> diagnostics, IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates) {
        for (int i = 0; i < ocrCandidates.Count; i++) {
            OfficeDocumentOcrCandidate candidate = ocrCandidates[i];
            // A page scanned as several images needs one notice.
            if (i > 0 && ocrCandidates[i - 1].Location.PageNumber == candidate.Location.PageNumber
                && ocrCandidates[i - 1].Location.SourceBlockIndex == candidate.Location.SourceBlockIndex) continue;
            diagnostics.Add(BuildOcrDiagnostic(candidate.Reason ?? "OCR should be considered for this source region.", candidate.Location));
        }
    }

    /// <summary>Says once that pages with native text also have large images, which are not offered for recognition by default.</summary>
    private static void AddUnreviewedImageDiagnostic(List<OfficeDocumentDiagnostic> diagnostics, IReadOnlyList<int>? pageNumbers) {
        if (pageNumbers is not { Count: > 0 }) return;
        const int shownPages = 20;
        string count = pageNumbers.Count.ToString(CultureInfo.InvariantCulture);
        string shown = string.Join(", ", pageNumbers.Take(shownPages).Select(static page => page.ToString(CultureInfo.InvariantCulture)));
        diagnostics.Add(new OfficeDocumentDiagnostic {
            Severity = OfficeDiagnosticSeverity.Information,
            Category = OfficeDocumentDiagnosticCategory.Ocr,
            Code = "ocr-mixed-pages-not-offered",
            Message = count + (pageNumbers.Count == 1 ? " page has" : " pages have") + " native text and also large images, whose text is not read unless " +
                nameof(ReaderPdfOptions.IncludeMixedPageOcrCandidates) + " is set. Pages: " + shown + (pageNumbers.Count > shownPages ? " and others." : "."),
            Attributes = new Dictionary<string, string> { ["pageCount"] = count, ["pages"] = shown }
        });
    }

    private static OfficeDocumentDiagnostic BuildOcrDiagnostic(string message, ReaderLocation location) => new() {
        Severity = OfficeDiagnosticSeverity.Warning,
        Category = OfficeDocumentDiagnosticCategory.Ocr,
        Code = "ocr-needed",
        Message = message,
        Location = location
    };

    private static void AddPdfPreflightDiagnostics(List<OfficeDocumentDiagnostic> diagnostics, PdfDocumentPreflight? preflight) {
        if (preflight == null) {
            return;
        }

        for (int i = 0; i < preflight.ReadBlockers.Count; i++) {
            AddDistinctDiagnostic(
                diagnostics,
                OfficeDiagnosticSeverity.Error,
                "pdf-read-blocker",
                preflight.ReadBlockers[i].Message);
        }

        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            AddDistinctDiagnostic(
                diagnostics,
                OfficeDiagnosticSeverity.Warning,
                "pdf-rewrite-blocker",
                preflight.RewriteBlockers[i].Message);
        }
    }

    private static void AddDistinctDiagnostic(List<OfficeDocumentDiagnostic> diagnostics, OfficeDiagnosticSeverity severity, string code, string message) {
        if (string.IsNullOrWhiteSpace(message)) {
            return;
        }

        for (int i = 0; i < diagnostics.Count; i++) {
            OfficeDocumentDiagnostic diagnostic = diagnostics[i];
            if (diagnostic.Severity == severity &&
                string.Equals(diagnostic.Code, code, StringComparison.Ordinal) &&
                string.Equals(diagnostic.Message, message, StringComparison.Ordinal)) {
                return;
            }
        }

        diagnostics.Add(new OfficeDocumentDiagnostic {
            Severity = severity,
            Code = code,
            Message = message
        });
    }
}
