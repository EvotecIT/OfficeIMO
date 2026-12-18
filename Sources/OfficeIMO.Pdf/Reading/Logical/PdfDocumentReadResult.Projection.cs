namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentReadResult {
    internal PdfDocumentReadResult ProjectPages(
        OfficePageSelector? selection,
        string parameterName,
        System.Threading.CancellationToken cancellationToken = default) {
        if (selection is null) return this;

        int[] pageNumbers = selection.Resolve(SourcePageCount).ToArray();
        var pages = new List<PdfLogicalPage>(pageNumbers.Length);
        for (int pageIndex = 0; pageIndex < pageNumbers.Length; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            int pageNumber = pageNumbers[pageIndex];
            IReadOnlyList<PdfLogicalPage> occurrences = GetPages(pageNumber);
            if (occurrences.Count == 0) {
                throw new ArgumentOutOfRangeException(
                    parameterName,
                    pageNumber,
                    "The PDF page selection references a source page that is not present in this reconstructed result.");
            }

            for (int occurrenceIndex = 0; occurrenceIndex < occurrences.Count; occurrenceIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                pages.Add(occurrences[occurrenceIndex]);
            }
        }

        return WithPages(pages.AsReadOnly());
    }

    internal PdfDocumentReadResult WithPages(IReadOnlyList<PdfLogicalPage> pages) {
        int[] selectedPageNumbers = pages.Select(static page => page.PageNumber).ToArray();
        PdfDocumentSourceFidelityFacts sourceFidelityFacts = SourceFidelityFacts.ForPageNumbers(
            selectedPageNumbers,
            SourcePageCount);
        return new PdfDocumentReadResult(
            Properties,
            pages,
            Catalog.ForPageNumbers(selectedPageNumbers, SourcePageCount),
            sourceFidelityFacts,
            SourcePageCount,
            Profile, IncludesImages, IncludesFormWidgets);
    }
}
