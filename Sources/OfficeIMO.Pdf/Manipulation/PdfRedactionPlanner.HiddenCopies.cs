namespace OfficeIMO.Pdf;

internal static partial class PdfRedactionPlanner {
    private const int MinimumCopyLength = 4;
    private const int MaximumCopySearches = 64;

    /// <summary>
    /// Invisible text lies over the ink a reader sees, as it does on a scan after OCR. Keeping the artwork there would keep
    /// the words, so such an area always covers what is below its text too.
    /// </summary>
    private static PdfRedactionArea[] CoverUnderlayBelowInvisibleText(PdfReadDocument document, PdfRedactionArea[] areas, List<PdfDiagnosticFinding> findings, CancellationToken cancellationToken) {
        PdfRedactionArea[]? changed = null;
        var spansByPage = new Dictionary<int, PdfTextSpan[]>();
        for (int index = 0; index < areas.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRedactionArea area = areas[index];
            if (area.ContentScope != PdfRedactionContentScope.TextOnly || area.IsHiddenOnly || area.PageNumber > document.Pages.Count) continue;
            if (!spansByPage.TryGetValue(area.PageNumber, out PdfTextSpan[]? spans)) {
                spans = document.Pages[area.PageNumber - 1].GetTextSpans().Where(static span => !span.IsVisible && !string.IsNullOrWhiteSpace(span.Text)).ToArray();
                spansByPage.Add(area.PageNumber, spans);
            }
            if (!spans.Any(span => area.TargetsSpan(PdfTextSpanGeometry.GetRedactionBounds(span)))) continue;
            changed ??= (PdfRedactionArea[])areas.Clone();
            changed[index] = area.WithPolicies(PdfRedactionContentScope.TextAndUnderlay, area.AppearanceMode);
            findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Information, "redaction-plan-invisible-text-underlay",
                "The area covers invisible text, such as OCR over a scan. The image or artwork below it shows the same words, so it is removed too although the area asked for text only.", pageNumber: area.PageNumber));
        }
        return changed ?? areas;
    }

    // Words are often painted as separate runs with a gap instead of a space.
    private static bool IsWordGap(PdfTextSpan previous, PdfTextSpan next) {
        if (previous.Text.Length == 0 || next.Text.Length == 0 || char.IsWhiteSpace(previous.Text[previous.Text.Length - 1]) || char.IsWhiteSpace(next.Text[0])) return false;
        double radians = previous.RotationDegrees * Math.PI / 180D;
        double gap = (next.X - previous.X) * Math.Cos(radians) + (next.Y - previous.Y) * Math.Sin(radians) - previous.Advance;
        return Math.Abs(gap) > Math.Max(1D, next.FontSize) * 0.2D;
    }

    /// <summary>An area removes what it covers. It can't know that the same words are also a title or a bookmark, so the plan says so.</summary>
    private static void AddTextCopyFinding(PdfReadDocument document, PdfRedactionArea[] areas, List<PdfRedactionMatch> matches, List<PdfDiagnosticFinding> findings, CancellationToken cancellationToken) {
        var words = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (IGrouping<int, PdfRedactionArea> page in areas.Where(static area => area.SearchCriteria is null && area.PageNumber > 0).GroupBy(static area => area.PageNumber)) {
            if (page.Key > document.Pages.Count) continue;
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<PdfTextSpan> glyphs = document.Pages[page.Key - 1].GetGlyphTextSpans(includeHiddenOptionalContent: true, cancellationToken: cancellationToken);
            foreach (PdfRedactionArea area in page) {
                var covered = new StringBuilder();
                PdfTextSpan? previous = null;
                foreach (PdfTextSpan glyph in glyphs) {
                    if (!area.TargetsSpan(PdfTextSpanGeometry.GetRedactionBounds(glyph))) continue;
                    if (previous is not null && Math.Abs(previous.Y - glyph.Y) > Math.Max(1D, glyph.FontSize) * 0.5D) covered.Append('\n');
                    else if (previous is not null && IsWordGap(previous, glyph)) covered.Append(' ');
                    covered.Append(glyph.Text);
                    previous = glyph;
                }
                foreach (string line in covered.ToString().Split('\n')) {
                    string text = line.Trim();
                    if (text.Length >= MinimumCopyLength && words.Count < MaximumCopySearches) words.Add(text);
                }
            }
        }
        if (words.Count == 0 || PdfRedactionSearchCriteria.Create(words, Array.Empty<System.Text.RegularExpressions.Regex>(), matchCase: false, coversAllPages: true) is not PdfRedactionSearchCriteria criteria) return;
        var removed = new HashSet<int>(matches.Where(static match => match.Kind == PdfRedactionMatchKind.Annotation && match.ObjectNumber.HasValue).Select(static match => match.ObjectNumber!.Value));
        if (PdfRedactionApplier.HoldsTextOutsidePages(document, criteria, removed, cancellationToken)) findings.Add(new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Warning, "redaction-plan-text-copies",
            "The covered text also appears in document data that an area does not reach, such as properties, bookmarks, comments, form values, tags or attachments. Search for the text and apply that plan to remove or report those copies."));
    }
}
