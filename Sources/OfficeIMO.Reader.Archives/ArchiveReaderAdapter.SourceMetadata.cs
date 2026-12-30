using System.Globalization;

namespace OfficeIMO.Reader.Archives {

    internal static partial class ArchiveReaderAdapter {
        private static ReaderChunk BuildWarningChunk(
            ReaderSource archiveSource,
            string archivePath,
            string entryName,
            int warningIndex,
            string warning,
            bool computeHashes,
            long? sourceLengthBytes = null,
            DateTimeOffset? sourceLastWriteTime = null) {
            var warningPath = string.IsNullOrWhiteSpace(entryName)
                ? archivePath
                : BuildVirtualPath(archivePath, entryName);

            var chunk = new ReaderChunk {
                Id = $"zip-warning-{warningIndex.ToString("D4", System.Globalization.CultureInfo.InvariantCulture)}",
                Kind = ReaderInputKind.Zip,
                Location = new ReaderLocation {
                    Path = warningPath,
                    BlockIndex = warningIndex,
                    SourceBlockKind = DocumentReaderEngine.ArchiveOmissionKind
                },
                Text = warning,
                Warnings = new[] { warning }
            };

            ApplyWarningSourceMetadata(chunk, archiveSource, warningPath, sourceLengthBytes, sourceLastWriteTime, computeHashes);
            return chunk;
        }

        private static string BuildVirtualPath(string zipPath, string entryName) {
            return zipPath + "::" + entryName.Replace('\\', '/');
        }

        private static void ApplyVirtualSourceMetadata(
            ReaderChunk chunk,
            ReaderSource archiveSource,
            string entrySourceId,
            bool computeHashes) {
            ArgumentNullException.ThrowIfNull(chunk);

            if (string.Equals(chunk.SourceId, entrySourceId, StringComparison.Ordinal)) {
                chunk.SourceHash ??= archiveSource.SourceHash;
                chunk.SourceLastWriteUtc ??= archiveSource.LastWriteUtc;
            } else {
                // Rebase the descendant's stable identity, keeping the hash, length and time of its own bytes.
                chunk.SourceId = ReaderSource.IdForMember(chunk.Location.Path!);
            }

            chunk.TokenEstimate ??= ReaderSource.EstimateTokens(chunk.Markdown ?? chunk.Text);
            if (computeHashes) chunk.ChunkHash = DocumentReaderEngine.ComputeChunkHash(chunk);
        }

        private static void ApplyWarningSourceMetadata(
            ReaderChunk chunk,
            ReaderSource archiveSource,
            string sourcePath,
            long? sourceLengthBytes,
            DateTimeOffset? sourceLastWriteTime,
            bool computeHashes) {
            ArgumentNullException.ThrowIfNull(chunk);

            chunk.Location.Path = sourcePath;
            chunk.SourceId = ReaderSource.IdForMember(sourcePath);
            chunk.SourceHash ??= archiveSource.SourceHash;

            if (sourceLengthBytes.HasValue && sourceLengthBytes.Value >= 0) {
                chunk.SourceLength = sourceLengthBytes.Value;
            } else if (string.Equals(sourcePath, archiveSource.Path, StringComparison.OrdinalIgnoreCase)) {
                chunk.SourceLength ??= archiveSource.Length;
            }

            if (sourceLastWriteTime.HasValue) {
                var normalized = NormalizeLastWriteUtc(sourceLastWriteTime.Value);
                if (normalized.HasValue) {
                    chunk.SourceLastWriteUtc = normalized.Value;
                }
            } else if (string.Equals(sourcePath, archiveSource.Path, StringComparison.OrdinalIgnoreCase)) {
                chunk.SourceLastWriteUtc ??= archiveSource.LastWriteUtc;
            }

            chunk.TokenEstimate ??= ReaderSource.EstimateTokens(chunk.Markdown ?? chunk.Text);
            if (computeHashes) chunk.ChunkHash = DocumentReaderEngine.ComputeChunkHash(chunk);
        }

        private static DateTime? NormalizeLastWriteUtc(DateTimeOffset lastWriteTime) {
            if (lastWriteTime == default) return null;

            // Zip archives sometimes surface sentinel timestamps; keep only practical values.
            var utc = lastWriteTime.UtcDateTime;
            if (utc.Year < 1980) return null;
            return utc;
        }

        private sealed class WarningCounter {
            public int Value { get; set; }
            public int Next() {
                var current = Value;
                Value = current + 1;
                return current;
            }
        }
    }
}
