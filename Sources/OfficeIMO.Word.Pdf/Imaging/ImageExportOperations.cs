using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    public static partial class WordImageExportExtensions {
        /// <summary>Saves selected pages and retains per-image metadata for in-process consumers.</summary>
        internal static IReadOnlyList<OfficeImageExportResult> SaveImageResults(this WordDocument document,
            string folderPath, WordImageExportOptions options) =>
            CreateImageExportBatchOperation(document, options).Save(folderPath);

        private static OfficeImageExportOperation<WordImageExportOptions> CreateImageExportOperation(
            WordDocument document, WordImageExportOptions? options) {
            WordImageExportOptions snapshot = options?.Clone() ?? new WordImageExportOptions();
            return new OfficeImageExportOperation<WordImageExportOptions>(snapshot, snapshot.Format,
                snapshot.FileConflict,
                (encoding, effective) => WordPageImageExport.Render(document, encoding, effective, CancellationToken.None),
                (encoding, effective, token) => WordPageImageExport.Render(document, encoding, effective, token),
                (encoding, effective, token) => WordPageImageExport.RenderAsync(document, encoding, effective, token));
        }

        private static OfficeImageExportBatchOperation<WordImageExportOptions> CreateImageExportBatchOperation(
            WordDocument document, WordImageExportOptions? options) {
            WordImageExportOptions snapshot = options?.Clone() ?? new WordImageExportOptions();
            return new OfficeImageExportBatchOperation<WordImageExportOptions>(snapshot, snapshot.Format,
                snapshot.FileConflict,
                (encoding, effective) => {
                    var results = new List<OfficeImageExportResult>();
                    WordPageImageExport.RenderPages(document, encoding, effective, results.Add, CancellationToken.None);
                    return results.AsReadOnly();
                },
                exportEach: (encoding, effective, consumer, token) =>
                    WordPageImageExport.RenderPages(document, encoding, effective, consumer, token),
                exportEachAsync: (encoding, effective, consumer, token) =>
                    WordPageImageExport.RenderPagesAsync(document, encoding, effective, consumer, token));
        }
    }
}
