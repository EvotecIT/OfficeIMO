using System.Globalization;

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    internal static string ComputeChunkHash(ReaderChunk chunk) {
        ReaderReadScope.Current?.Budget?.AddChunk(chunk);
        string[] fields = {
            chunk.Kind.ToString(), chunk.SourceId ?? string.Empty,
            chunk.Location?.Path ?? string.Empty, chunk.Location?.HeadingPath ?? string.Empty,
            chunk.Location?.HeadingSlug ?? string.Empty, chunk.Location?.SourceBlockKind ?? string.Empty,
            chunk.Location?.BlockAnchor ?? string.Empty, chunk.Location?.Sheet ?? string.Empty,
            chunk.Location?.A1Range ?? string.Empty,
            chunk.Location?.PageNumber?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            chunk.Location?.Slide?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            chunk.Location?.StartLine?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            chunk.Location?.NormalizedStartLine?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            chunk.Location?.NormalizedEndLine?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            chunk.Text ?? string.Empty, chunk.Markdown ?? string.Empty
        };
        // Versioned length framing prevents user text from impersonating field separators.
        using ChunkHashWriter data = ChunkHashWriter.ForHash();
        data.Append("officeimo.reader.chunk.v2:");
        foreach (string field in fields) data.AppendFramed(field);
        if (HasChunkMetadataHashInput(chunk)) {
            using (ChunkHashWriter metadataLength = ChunkHashWriter.ForLength()) {
                AppendChunkMetadataHashInput(metadataLength, chunk);
                data.AppendNumber(metadataLength.Length);
            }
            data.Append(':');
            AppendChunkMetadataHashInput(data, chunk);
        } else {
            data.AppendFramed(string.Empty);
        }
        if (chunk.Location?.LogicalOrder is long order) {
            const string label = "logicalOrder:";
            data.AppendNumber(label.Length + ChunkHashWriter.CountDigits(order));
            data.Append(':');
            data.Append(label);
            data.AppendNumber(order);
        }
        return data.FinishHex();
    }

    private static ReaderSourceDocument BuildSourceDocument(ReaderSource source, bool parsed, IReadOnlyList<ReaderChunk>? chunks, IReadOnlyList<string>? sourceWarnings) {
        IReadOnlyList<ReaderChunk> materialized = chunks ?? Array.Empty<ReaderChunk>();
        var warnings = new List<string>();
        if (sourceWarnings != null) foreach (string warning in sourceWarnings) AddWarning(warnings, warning);
        int tokenEstimate = 0;
        foreach (ReaderChunk chunk in materialized) {
            tokenEstimate += chunk.TokenEstimate ?? ReaderSource.EstimateTokens(chunk.Text);
            if (chunk.Warnings != null) foreach (string warning in chunk.Warnings) AddWarning(warnings, warning);
        }
        return new ReaderSourceDocument {
            Path = source.Path,
            SourceId = source.SourceId,
            SourceHash = source.SourceHash,
            SourceLastWriteUtc = source.LastWriteUtc,
            SourceLength = source.Length,
            Parsed = parsed,
            ChunksProduced = materialized.Count,
            TokenEstimateTotal = tokenEstimate,
            Warnings = warnings.Count == 0 ? null : warnings,
            Chunks = materialized
        };
    }

    private static ReaderChunk BuildFolderWarningChunk(string path, int warningIndex, string warning) {
        string fileName = Path.GetFileName(path);
        if (string.IsNullOrWhiteSpace(fileName)) fileName = "folder";
        return new ReaderChunk {
            Id = "warn:" + fileName + ":" + warningIndex.ToString("D4", CultureInfo.InvariantCulture),
            Kind = ReaderInputKind.Unknown,
            Location = new ReaderLocation { Path = path, BlockIndex = warningIndex },
            Text = string.Empty,
            Warnings = new[] { warning }
        };
    }

    private static void AddWarning(List<string> warnings, string? warning) {
        if (string.IsNullOrWhiteSpace(warning)) return;
        if (!warnings.Any(existing => string.Equals(existing, warning, StringComparison.OrdinalIgnoreCase))) warnings.Add(warning!);
    }
}
