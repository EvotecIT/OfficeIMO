using OfficeIMO.Comic;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    internal static bool IsDiskBackedComicRoute(string? id) => id is "ebook-cbt-cbz" or "ebook-cb7-cbz" or "ebook-cbr-cbz";

    internal static void ValidateCbzArtifact(Stream output, long maximumOutputBytes, bool allowLargeComic, CancellationToken token) =>
        ComicWriter.VerifyStagedCbz(output, maximumOutputBytes, allowLargeComic, token);

    private sealed class ComicCbzRoute(string id) : IOfficeConversionRoute, IOfficeConversionArtifactValidation, IOfficeConversionDiskStaging {
        public string Id => id;
        public bool UseDiskStaging => IsDiskBackedComicRoute(Id);

        public Task<OfficeConversionReport> ConvertAsync(Stream source, Stream destination,
            OfficeConversionOptions options, CancellationToken cancellationToken = default) {
            OfficeConversionReport written = UseDiskStaging
                ? ComicWriter.WriteComicToStage(source, options.SourceName!, destination, options.MaxInputBytes,
                    options.MaxOutputBytes, options.LossPolicy, cancellationToken, sourceIsPrivateSnapshot: true,
                    sourcePassword: options.SourcePassword)
                : ComicWriter.ExportCbz(source, destination, new ComicCbzExportOptions {
                    SourceName = options.SourceName!, MaxInputBytes = options.MaxInputBytes, MaxOutputBytes = options.MaxOutputBytes,
                    LossPolicy = options.LossPolicy, Password = options.SourcePassword
                }, cancellationToken);
            return Task.FromResult(new OfficeConversionReport(options.SourceName!, options.TargetName!,
                itemsWritten: written.ItemsWritten, diagnostics: written.Diagnostics));
        }

        public Task<bool> TryValidateArtifactAsync(Stream output, OfficeConversionOptions options, CancellationToken token) {
            ValidateCbzArtifact(output, options.MaxOutputBytes, UseDiskStaging, token);
            return Task.FromResult(true);
        }
    }
}
