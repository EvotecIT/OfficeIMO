using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Image export for Visio documents and pages. The output format comes from <see cref="OfficeImageExportOptions.Format"/>.</summary>
public static partial class VisioImageExportExtensions {
    private static OfficeImageExportResult RenderPage(VisioPage page, VisioImageExportOptions effective, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(page);
        if (effective.PageSelector != null) {
            throw new ArgumentException("A single Visio page has no pages to select; leave PageSelector null or export the document.",
                nameof(VisioImageExportOptions.PageSelector));
        }
        return VisioImageExportEngine.Render(page, effective, page.Name, "Visio page", cancellationToken);
    }

    private static OfficeImageExportResult RenderSelectedPage(VisioDocument document, VisioImageExportOptions effective,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        if (document.Pages.Count == 0) throw new InvalidOperationException("The document does not contain any pages to export.");
        if (effective.PageSelector == null) return RenderDocumentPage(document, 0, effective, cancellationToken);
        IReadOnlyList<int> pageIndexes = ResolvePageIndexes(document, effective);
        if (pageIndexes.Count != 1) {
            throw new ArgumentException("PageSelector selects " + pageIndexes.Count.ToString(CultureInfo.InvariantCulture) +
                " pages, but a single image needs exactly one. Use ToImages or SaveAsImages for several pages.",
                nameof(VisioImageExportOptions.PageSelector));
        }
        return RenderDocumentPage(document, pageIndexes[0], effective, cancellationToken);
    }

    private static void ExportPages(VisioDocument document, VisioImageExportOptions effective, OfficeImageExportConsumer consumer,
        CancellationToken cancellationToken) {
        IReadOnlyList<int> pageIndexes = ResolvePageIndexes(document, effective);
        var encodingBudget = new OfficeImageExportEncodingBudget(effective.MaxOutputBytes);
        // Pages only read the shared document and the validated snapshot, so workers render them concurrently.
        OfficeImageExportBatchProcessor.ForEachOrdered(
            pageIndexes,
            effective.MaxDegreeOfParallelism,
            (pageIndex, _, token) => RenderDocumentPage(document, pageIndex, effective, token, encodingBudget),
            consumer,
            cancellationToken,
            effective);
    }

    private static OfficeImageExportResult RenderDocumentPage(VisioDocument document, int pageIndex, VisioImageExportOptions effective,
        CancellationToken cancellationToken, OfficeImageExportEncodingBudget? encodingBudget = null) {
        int pageNumber = pageIndex + 1;
        VisioPage page = document.Pages[pageIndex];
        string name = string.IsNullOrWhiteSpace(page.Name)
            ? "Page " + pageNumber.ToString(CultureInfo.InvariantCulture)
            : page.Name;
        return VisioImageExportEngine.Render(page, effective, name, "Visio page " + pageNumber.ToString(CultureInfo.InvariantCulture),
            cancellationToken, encodingBudget);
    }

    /// <summary>Resolves the zero-based pages to export. The selector accepts page numbers and page names.</summary>
    private static IReadOnlyList<int> ResolvePageIndexes(VisioDocument document, VisioImageExportOptions effective) {
        ArgumentNullException.ThrowIfNull(document);
        int pageCount = document.Pages.Count;
        if (pageCount == 0) throw new InvalidOperationException("The document does not contain any pages to export.");
        if (effective.PageSelector == null) {
            if (pageCount > effective.MaxOutputs) {
                throw new OfficeImageExportBatchLimitException(nameof(OfficeImageExportOptions.MaxOutputs), pageCount, effective.MaxOutputs);
            }
            var all = new int[pageCount];
            for (int i = 0; i < pageCount; i++) all[i] = i;
            return all;
        }

        var names = new string[pageCount];
        for (int i = 0; i < pageCount; i++) names[i] = document.Pages[i].Name ?? string.Empty;
        IReadOnlyList<int> numbers = effective.PageSelector.Resolve(names, effective.MaxOutputs);
        var indexes = new int[numbers.Count];
        for (int i = 0; i < indexes.Length; i++) indexes[i] = numbers[i] - 1;
        return indexes;
    }
}
