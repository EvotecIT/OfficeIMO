using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

internal static class OneNoteImageExportEngine {
    internal static void ExportSection(
        OneNoteSection section,
        OneNotePageRenderingOptions effective,
        OfficeImageExportConsumer consumer,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(section);
        Export(OneNotePageTraversal.Flatten(section), string.Empty, effective, consumer, cancellationToken);
    }

    internal static void ExportNotebook(
        OneNoteNotebook notebook,
        OneNotePageRenderingOptions effective,
        OfficeImageExportConsumer consumer,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(notebook);
        Export(OneNotePageTraversal.Flatten(notebook), notebook.Name + "/", effective, consumer, cancellationToken);
    }

    private static void Export(
        IReadOnlyList<OneNotePageReference> pages,
        string sourcePrefix,
        OneNotePageRenderingOptions effective,
        OfficeImageExportConsumer consumer,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(consumer);
        OneNotePageReference[] selected = Select(pages, effective);
        var encodingBudget = new OfficeImageExportEncodingBudget(effective.MaxOutputBytes);
        // Pages only read the loaded model and the validated snapshot; each render clones the options it changes.
        OfficeImageExportBatchProcessor.ForEachOrdered(
            selected,
            effective.MaxDegreeOfParallelism,
            (item, _, token) => OneNotePageImageRenderer.Render(
                item.Page,
                effective,
                item.Page.Title,
                sourcePrefix + item.SectionPath + "/page[" + item.Index + "]",
                token,
                encodingBudget),
            consumer,
            cancellationToken,
            effective);
    }

    /// <summary>Resolves the pages to export. The selector accepts positions in the flattened page order and page titles.</summary>
    private static OneNotePageReference[] Select(IReadOnlyList<OneNotePageReference> pages, OneNotePageRenderingOptions effective) {
        if (effective.PageSelector == null) {
            if (pages.Count > effective.MaxOutputs) {
                throw new OfficeImageExportBatchLimitException(nameof(OfficeImageExportOptions.MaxOutputs), pages.Count, effective.MaxOutputs);
            }
            return pages.ToArray();
        }
        if (pages.Count == 0) throw new InvalidOperationException("There are no pages to select.");
        var titles = new string[pages.Count];
        for (int index = 0; index < titles.Length; index++) titles[index] = pages[index].Page.Title ?? string.Empty;
        IReadOnlyList<int> numbers = effective.PageSelector.Resolve(titles, effective.MaxOutputs);
        var selected = new OneNotePageReference[numbers.Count];
        for (int index = 0; index < selected.Length; index++) selected[index] = pages[numbers[index] - 1];
        return selected;
    }
}
