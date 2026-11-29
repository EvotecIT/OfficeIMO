using OfficeIMO.Comic;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    internal static bool IsDiskBackedComicRoute(string? id) => id == "ebook-cbt-cbz";

    internal static void ValidateCbzArtifact(Stream output, long maximumOutputBytes, bool allowLargeCbt, CancellationToken token) =>
        ComicWriter.VerifyStagedCbz(output, maximumOutputBytes, allowLargeCbt, token);

    private sealed class ComicCbzRoute(string id) : IOfficeConversionRoute, IOfficeConversionArtifactValidation, IOfficeConversionDiskStaging {
        public string Id => id;
        public bool UseDiskStaging => IsDiskBackedComicRoute(Id);

        public Task<OfficeConversionReport> ConvertAsync(Stream source, Stream destination,
            OfficeConversionOptions options, CancellationToken cancellationToken = default) {
            OfficeConversionReport written = UseDiskStaging
                ? ComicWriter.WriteCbtToStage(source, options.SourceName!, destination, options.MaximumInputBytes,
                    options.MaximumOutputBytes, options.FailOnLoss, cancellationToken, sourceIsPrivateSnapshot: true)
                : ComicWriter.ExportCbz(source, options.SourceName!, destination, options.MaximumInputBytes,
                    options.MaximumOutputBytes, options.FailOnLoss, cancellationToken);
            return Task.FromResult(new OfficeConversionReport(options.SourceName!, options.TargetName!,
                itemsWritten: written.ItemsWritten, diagnostics: written.Diagnostics));
        }

        public Task<bool> TryValidateArtifactAsync(Stream output, OfficeConversionOptions options, CancellationToken token) {
            ValidateCbzArtifact(output, options.MaximumOutputBytes, UseDiskStaging, token);
            return Task.FromResult(true);
        }
    }
}
