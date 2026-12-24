namespace OfficeIMO.Pdf;

/// <summary>Keeps damage in a compared PDF from being reported as a difference between the documents.</summary>
internal static class PdfComparisonInput {
    /// <summary>
    /// Refuses a PDF that lost pages, and returns a sentence for one that opened only through recovery, or null for a
    /// sound one. <paramref name="label"/> names the document, for example "expected".
    /// </summary>
    internal static string? RequireWholeDocument(PdfReadDocument document, string label) {
        PdfRepairReport repairs = document.RepairReport;
        if (document.Pages.Count == 0 && (document.CatalogDictionary is null || repairs.HasLostPages))
            throw PdfInvalidFile.Create("no-readable-page", "The " + label + " PDF is damaged or incomplete and no page could be recovered from it, so it can't be compared.");
        if (repairs.MissingPageTreeEntries is > 0 and int missing)
            throw PdfInvalidFile.Create("missing-pages", "The " + label + " PDF is damaged or incomplete and at least " +
                missing.ToString(System.Globalization.CultureInfo.InvariantCulture) + (missing == 1 ? " page is" : " pages are") + " missing from it, so it can't be compared.");
        if (repairs.RepairCount == 0) return null;
        return "The " + label + " PDF is damaged and was opened through recovery." +
            (repairs.HasLostPages ? " Some of its pages or content may be missing." : string.Empty);
    }
}
