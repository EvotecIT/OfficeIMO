using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf;

internal static partial class PdfRedactionPlanner {
    private static PdfRedactionPlan SearchMatchedGlyphs(byte[] pdf, PdfRedactionSearchReading reading,
        PdfRedactionSearchOptions search, Regex[] expressions, PdfTextLayoutOptions? layoutOptions, PdfLoadOptions? readOptions, PdfRedactionReadPages? readPages) {
        PdfReadDocument readDocument = reading.Document;
        var budget = new PdfRedactionSearchWorkBudget("matched-glyph search planning", readDocument.Pages.Count);
        IReadOnlyList<PdfRedactionArea> textAreas = PdfTextEditor.FindRedactionAreas(pdf, reading, search, expressions, readOptions, budget,
            out IReadOnlyList<PdfDiagnosticFinding> selectionFindings);
        var areas = new List<PdfRedactionArea>();
        var keys = new HashSet<string>(StringComparer.Ordinal);
        foreach (PdfRedactionArea area in textAreas) AddArea(areas, keys, area, search.MaxCandidates, area.ContentScope);
        PdfRedactionSearchCriteria? textCriteria = AddAnnotationOnlyAreas(readDocument, search,
            PdfRedactionSearchCriteria.Create(search.LiteralText, expressions, search.MatchCase, search.SearchedPages.Count == 0, search.SearchedPages.ToArray(), search.EntitySearch), areas, keys);
        for (int index = 0; index < areas.Count; index++) areas[index] = areas[index].WithSearchCriteria(textCriteria);
        if (search.FormFieldNames.Count > 0) {
            var fields = new HashSet<string>(search.FormFieldNames, StringComparer.Ordinal);
            PdfDocumentReadResult logical = PdfDocumentReadResult.From(readDocument, layoutOptions, search.CancellationToken);
            reading.Logical = logical;
            foreach (PdfLogicalFormWidget widget in logical.FormWidgets) {
                search.CancellationToken.ThrowIfCancellationRequested();
                if (search.SearchedPages.Count > 0 && !search.SearchedPages.Contains(widget.PageNumber)) continue;
                if (widget.FieldName is not null && fields.Contains(widget.FieldName)) AddArea(areas, keys,
                    new PdfRedactionArea(widget.PageNumber, widget.X1, widget.Y1, widget.Width, widget.Height, "field:" + widget.FieldName),
                    search.MaxCandidates, search.ContentScope);
            }
        }
        if (areas.Count == 0) {
            PdfDiagnosticFinding[] findings = NoMatchFindings(pdf, readDocument, search).Concat(selectionFindings).ToArray();
            return new PdfRedactionPlan(PdfInspector.Preflight(pdf, readOptions, search.CancellationToken), areas.AsReadOnly(),
                Array.Empty<PdfRedactionMatch>(), findings, DescribeCriteria(search), PdfRedactionPlan.ComputeSourceSha256(pdf),
                PdfRedactionPlan.CapturePageIdentities(readDocument, areas), searchMatchCase: search.MatchCase, searchRegexOptions: search.RegexOptions, searchRegexTimeout: search.RegexTimeout, searchPageNumbers: search.SearchedPages.ToArray(), entitySearch: search.EntitySearch);
        }
        PdfRedactionPlan planned = PlanSearched(pdf, areas, layoutOptions, readOptions, reading, readPages, search.CancellationToken);
        search.CancellationToken.ThrowIfCancellationRequested();
        return new PdfRedactionPlan(planned.Preflight, planned.Areas, planned.Matches,
            planned.Findings.Concat(selectionFindings).ToArray(), DescribeCriteria(search), planned.SourceSha256,
            planned.PageIdentities, planned.ReviewedTextObjectScopes, search.MatchCase, search.RegexOptions, search.RegexTimeout, alternateTextSections: planned.AlternateTextSections, alternateTextPlacements: planned.AlternateTextPlacements) { ClearedFields = planned.ClearedFields };
    }
}
