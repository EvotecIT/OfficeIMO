using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Asynchronously loads an Excel workbook from a remote URI.
        /// </summary>
        /// <param name="uri">HTTP or HTTPS URI of the workbook.</param>
        /// <param name="options">Access, persistence, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        public static Task<ExcelDocument> LoadAsync(Uri uri, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Excel, async () => EnforceLossPolicy(await LoadCoreAsync(uri, options, cancellationToken).ConfigureAwait(false), options, "Excel download")),
                (document, elapsed) => document.CreateLoadReport("Excel download", elapsed), DiscardLoaded);

        private static async Task<ExcelDocument> LoadCoreAsync(Uri uri, ExcelLoadOptions? options, CancellationToken cancellationToken) {
            ExcelLoadOptions resolved = (options ?? new ExcelLoadOptions()).Snapshot();
            ValidateRemoteLoadLifecycle(resolved);
            resolved.XlsbImportOptions.CancellationToken = cancellationToken;
            long? inputLimit = ResolveInputLimit(resolved);
            bool inputLimitIsPackageSize = resolved.PackageSecurity != null
                && inputLimit == resolved.PackageSecurity.MaxPackageBytes;
            byte[] bytes = await ExcelHttpWorkbookLoader.DownloadAsync(
                uri,
                resolved,
                cancellationToken,
                inputLimit,
                sourceLimitIsPackageSize: inputLimitIsPackageSize).ConfigureAwait(false);
            return LoadFromByteArray(bytes, resolved, filePath: null);
        }

        private static void ValidateRemoteLoadLifecycle(ExcelLoadOptions options) {
            OfficeIMO.Core.Internal.OfficeDocumentLifecycle.Validate(
                options.AccessMode,
                options.PersistenceMode,
                "workbook");
            if (options.PersistenceMode == OfficeIMO.OfficeDocumentPersistenceMode.SaveOnDispose) {
                throw new ArgumentException(
                    "SaveOnDispose requires an associated file path or writable stream. Remote URI loads are detached and must be saved explicitly.",
                    nameof(options));
            }
        }
    }
}
