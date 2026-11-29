using OfficeIMO.Archives;
using OfficeIMO.Comic;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    internal static void ValidateCbzArtifact(Stream output, long maximumOutputBytes, CancellationToken token) {
        output.Position = 0;
        using var archive = ArchiveInspector.Open(output, new ArchiveInspectionOptions {
            MaxInputBytes = Math.Min(ComicReader.MaximumInputBytes, maximumOutputBytes), MaxEntryCount = 2_000,
            MaxEntryBytes = 16L * 1024 * 1024, MaxExpandedBytes = 120L * 1024 * 1024
        }, token);
        if (archive.Format != ArchiveFormat.Zip || archive.Entries.Count == 0 ||
            archive.Verify(cancellationToken: token).Members.Any(member => member.Status != ArchiveVerificationStatus.Verified))
            throw new InvalidDataException("The staged CBZ failed ZIP integrity verification.");
        output.Position = output.Length;
    }

    private sealed class ComicCbzRoute(string id) : IOfficeConversionRoute, IOfficeConversionArtifactValidation {
        public string Id => id;

        public Task<OfficeConversionReport> ConvertAsync(Stream source, Stream destination,
            OfficeConversionOptions options, CancellationToken cancellationToken = default) {
            OfficeConversionReport written = ComicWriter.ExportCbz(source, options.SourceName!, destination,
                options.MaximumInputBytes, options.MaximumOutputBytes, options.FailOnLoss, cancellationToken);
            return Task.FromResult(new OfficeConversionReport(options.SourceName!, options.TargetName!,
                itemsWritten: written.ItemsWritten, diagnostics: written.Diagnostics));
        }

        public Task<bool> TryValidateArtifactAsync(Stream output, OfficeConversionOptions options, CancellationToken token) {
            ValidateCbzArtifact(output, options.MaximumOutputBytes, token);
            return Task.FromResult(true);
        }
    }
}
