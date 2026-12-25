namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentReadResult {
    internal static PdfDocumentReadResult FromPageNumbers(
        PdfReadDocument document,
        PdfTextLayoutOptions? options,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingPageResult> analyses,
        PdfReadProfile profile,
        CancellationToken cancellationToken,
        bool preserveDocumentWideObjects = false, bool includeImages = true, bool includeFormWidgets = true,
        bool recoverDecodableText = false) {
        bool useDocumentWideObjects = preserveDocumentWideObjects || PdfPageRangeObjectFilter.ShouldUseDocumentWideObjects(document.Pages.Count, pageNumbers);
        IReadOnlyList<PdfLogicalPage> pages = BuildPages(document, options, pageNumbers, analyses, profile, useDocumentWideObjects,
            out IReadOnlyList<PdfFormField> formFields, includeImages, includeFormWidgets, recoverDecodableText, headerStylesOnly: false, cancellationToken);
        return new PdfDocumentReadResult(
            document.Metadata,
            pages,
            PdfReadCatalogScope.From(document, pageNumbers, useDocumentWideObjects, cancellationToken),
            new PdfDocumentSourceFidelityFacts(document, pageNumbers),
            document.Pages.Count,
            profile, includeImages, includeFormWidgets);
    }

    /// <summary>Builds the logical pages. <paramref name="headerStylesOnly"/> reads cell styling only where it can still decide a table's header.</summary>
    internal static IReadOnlyList<PdfLogicalPage> BuildPages(
        PdfReadDocument document,
        PdfTextLayoutOptions? options,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingPageResult> analyses,
        PdfReadProfile profile,
        bool useDocumentWideObjects,
        out IReadOnlyList<PdfFormField> formFields,
        bool includeImages,
        bool includeFormWidgets,
        bool recoverDecodableText,
        bool headerStylesOnly,
        CancellationToken cancellationToken) {
        document.DemandContentExtraction("logical object");
        if (analyses.Count != pageNumbers.Length) {
            throw new ArgumentException("Semantic analysis count must match the selected page count.", nameof(analyses));
        }
        formFields = useDocumentWideObjects
            ? document.FormFields
            : PdfPageRangeObjectFilter.FilterFormFieldsByPageNumbers(document.FormFields, pageNumbers, preservePageDuplicates: false);
        IReadOnlyDictionary<int, IReadOnlyList<PdfLogicalFormWidget>> formWidgetsByPageNumber =
            includeFormWidgets ? IndexFormWidgetsByPageNumber(formFields) : new Dictionary<int, IReadOnlyList<PdfLogicalFormWidget>>();

        var pages = new List<PdfLogicalPage>(pageNumbers.Length);
        var indexedSoftMaskMemo = includeImages && pageNumbers.Length > 1 ? new PdfIndexedSoftMaskPngMemo() : null;
        for (int i = 0; i < pageNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            int pageNumber = pageNumbers[i];
            IReadOnlyList<PdfLogicalFormWidget>? pageFormWidgets = null;
            if (formWidgetsByPageNumber.TryGetValue(pageNumber, out IReadOnlyList<PdfLogicalFormWidget>? sourceWidgets)) {
                pageFormWidgets = CloneFormWidgetsForOccurrence(sourceWidgets, pageNumber);
            }
            pages.Add(PdfLogicalPage.From(
                document,
                document.Pages[pageNumber - 1],
                pageNumber,
                options,
                pageFormWidgets,
                analyses[i],
                includeImages, includeFormWidgets, recoverDecodableText, indexedSoftMaskMemo, headerStylesOnly, cancellationToken));
        }
        if (profile == PdfReadProfile.Structured) {
            ApplyDocumentHeadingFontTiers(
                pages.SelectMany(static page => page.Headings).ToArray(),
                cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return pages.AsReadOnly();
    }

}
