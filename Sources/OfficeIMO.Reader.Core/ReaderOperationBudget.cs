using System.Runtime.CompilerServices;

namespace OfficeIMO.Reader;

/// <summary>Counts operation work without retaining past streamed chunks or decoded inputs.</summary>
internal sealed class ReaderOperationBudget {
    private readonly ReaderResourceLimits _limits;
    private ReaderInspectionOptions? _inspection;
    private readonly object _gate = new object();
    private readonly ConditionalWeakTable<object, Entry> _seen = new ConditionalWeakTable<object, Entry>();
    private long _chunks, _characters, _blocks, _assets, _assetBytes, _nestedBytes, _nestedDocuments;
    private long _inspectionRecords, _inspectionCharacters;
    internal ReaderOperationBudget(ReaderResourceLimits limits, ReaderInspectionOptions? inspection = null) {
        _limits = limits.CloneValidated(); _inspection = inspection?.CloneValidated();
    }

    internal void IncludeInspectionLimits(ReaderInspectionOptions inspection) {
        ReaderInspectionOptions snapshot = inspection.CloneValidated();
        lock (_gate) {
            if (_inspection == null) _inspection = snapshot;
            else {
                _inspection.MaxRecords = Math.Min(_inspection.MaxRecords, snapshot.MaxRecords);
                _inspection.MaxCharacters = Math.Min(_inspection.MaxCharacters, snapshot.MaxCharacters);
            }
        }
    }

    internal void AddInspectionRecord(OfficeDocumentMetadataEntry record) {
        lock (_gate) {
            if (_seen.TryGetValue(record, out _)) return;
            long characters = (long)record.Id.Length + record.Category.Length + record.Name.Length +
                (record.Value?.Length ?? 0) + (record.ValueType?.Length ?? 0) + (record.SourceObjectId?.Length ?? 0) +
                (record.Location?.Path?.Length ?? 0) + (record.Location?.BlockAnchor?.Length ?? 0) +
                (record.Location?.SourceBlockKind?.Length ?? 0) + (record.Location?.Sheet?.Length ?? 0) +
                (record.Location?.A1Range?.Length ?? 0);
            foreach (var attribute in record.Attributes) characters = checked(characters + attribute.Key.Length + attribute.Value.Length);
            Add(ref _inspectionRecords, 1, _inspection?.MaxRecords, "Inspection.MaxRecords");
            Add(ref _inspectionCharacters, characters, _inspection?.MaxCharacters, "Inspection.MaxCharacters");
            _seen.Add(record, new Entry());
        }
    }

    internal long? NestedInputMaximum => _limits.MaxNestedInputBytes;

    internal long? RemainingNestedBytes { get { lock (_gate) return _limits.MaxNestedInputBytes.HasValue
        ? Math.Max(0, _limits.MaxNestedInputBytes.Value - _nestedBytes) : null; } }

    /// <summary>Whether the caller limits nested content or the result. What the content that was asked for needs is only known
    /// once it is read, so optional content is then left out.</summary>
    internal bool LimitsContent => _limits.MaxNestedInputBytes.HasValue || _limits.MaxNestedDocuments.HasValue
        || _limits.MaxChunks.HasValue || _limits.MaxChunkCharacters.HasValue || _limits.MaxBlocks.HasValue
        || _limits.MaxAssets.HasValue || _limits.MaxAssetBytes.HasValue || _limits.MaxNestedDepth.HasValue;

    /// <summary>Whether another chunk with this many characters stays within the limits.</summary>
    internal bool HasRoomForChunk(long characters) {
        lock (_gate) return !(_limits.MaxChunks <= _chunks) && !(_limits.MaxChunkCharacters - _characters < characters);
    }

    internal int? NestedDepthMaximum => _limits.MaxNestedDepth;
    internal long? NestedDocumentsMaximum => _limits.MaxNestedDocuments;

    internal void AddChunk(ReaderChunk chunk) {
        lock (_gate) {
            long characters = (long)(chunk.Text?.Length ?? 0) + (chunk.Markdown?.Length ?? 0);
            if (_seen.TryGetValue(chunk, out var prior)) {
                Add(ref _characters, characters - prior.Characters, _limits.MaxChunkCharacters, nameof(ReaderResourceLimits.MaxChunkCharacters));
                prior.Characters = characters;
                return;
            }
            Add(ref _chunks, 1, _limits.MaxChunks, nameof(ReaderResourceLimits.MaxChunks));
            Add(ref _characters, characters, _limits.MaxChunkCharacters, nameof(ReaderResourceLimits.MaxChunkCharacters));
            _seen.Add(chunk, new Entry { Characters = characters });
        }
    }

    internal void AddDocument(OfficeDocumentReadResult document) => AddDocument(document, new HashSet<OfficeDocumentReadResult>());

    private void AddDocument(OfficeDocumentReadResult document, HashSet<OfficeDocumentReadResult> ancestors) {
        if (!ancestors.Add(document)) throw new InvalidOperationException("Nested document results cannot contain a cycle.");
        foreach (var nested in document.NestedDocuments ?? Array.Empty<OfficeDocumentNestedResult>()) AddDocument(nested.Document, ancestors);
        foreach (var chunk in document.Chunks ?? Array.Empty<ReaderChunk>()) AddChunk(chunk);
        lock (_gate) {
            foreach (var block in (document.Blocks ?? Array.Empty<OfficeDocumentBlock>()).Concat(
                         (document.Pages ?? Array.Empty<OfficeDocumentPage>()).SelectMany(page => page.Blocks ?? Array.Empty<OfficeDocumentBlock>()))) {
                if (_seen.TryGetValue(block, out _)) continue;
                Add(ref _blocks, 1, _limits.MaxBlocks, nameof(ReaderResourceLimits.MaxBlocks));
                _seen.Add(block, new Entry());
            }
            foreach (var asset in (document.Assets ?? Array.Empty<OfficeDocumentAsset>()).Concat(
                         (document.Pages ?? Array.Empty<OfficeDocumentPage>()).SelectMany(page => page.Assets ?? Array.Empty<OfficeDocumentAsset>()))) {
                var assetEntry = _seen.GetValue(asset, _ => new Entry());
                if (!assetEntry.AssetRecord) {
                    Add(ref _assets, 1, _limits.MaxAssets, nameof(ReaderResourceLimits.MaxAssets));
                    assetEntry.AssetRecord = true;
                }
                long bytes = asset.PayloadBytes?.LongLength ?? Math.Max(0, asset.Length ?? 0);
                if (asset.PayloadBytes == null) {
                    long representedBytes = Math.Max(0, bytes - assetEntry.MaterializedAssetBytes);
                    Add(ref _assetBytes, Math.Max(0, representedBytes - assetEntry.KnownAssetBytes), _limits.MaxAssetBytes, nameof(ReaderResourceLimits.MaxAssetBytes));
                    assetEntry.KnownAssetBytes = Math.Max(assetEntry.KnownAssetBytes, representedBytes);
                } else {
                    // A descriptor becoming a payload represents the same bytes, not two allocations.
                    Add(ref _assetBytes, -assetEntry.KnownAssetBytes, _limits.MaxAssetBytes, nameof(ReaderResourceLimits.MaxAssetBytes));
                    assetEntry.KnownAssetBytes = 0;
                    assetEntry.MaterializedAssetBytes = Math.Max(assetEntry.MaterializedAssetBytes, bytes);
                    var payloadEntry = _seen.GetValue(asset.PayloadBytes, _ => new Entry());
                    if (!payloadEntry.AssetPayload) {
                        Add(ref _assetBytes, bytes, _limits.MaxAssetBytes, nameof(ReaderResourceLimits.MaxAssetBytes));
                        payloadEntry.AssetPayload = true;
                    }
                }
            }
        }
        ancestors.Remove(document);
    }

    internal void ReserveNestedInput(long bytes) {
        lock (_gate) {
            Add(ref _nestedDocuments, 1, _limits.MaxNestedDocuments, nameof(ReaderResourceLimits.MaxNestedDocuments));
            ReserveNestedBytes(bytes);
        }
    }

    internal void ReserveNestedBytes(long bytes) {
        lock (_gate) Add(ref _nestedBytes, bytes, _limits.MaxNestedInputBytes, nameof(ReaderResourceLimits.MaxNestedInputBytes));
    }

    internal void MarkReservedPayload(byte[] payload) {
        lock (_gate) _seen.GetValue(payload, _ => new Entry()).ReservedInput = true;
    }

    internal bool IsReserved(Stream stream) {
        if (stream is not MemoryStream memory || !memory.TryGetBuffer(out var buffer) || buffer.Array == null) return false;
        lock (_gate) return _seen.TryGetValue(buffer.Array, out var entry) && entry.ReservedInput;
    }

    private static void Add(ref long current, long amount, long? maximum, string name) {
        if (amount > 0 && maximum.HasValue && amount > maximum.Value - current)
            throw ReaderLimit.Operation(name, maximum.Value);
        current = checked(current + amount);
    }
    private sealed class Entry { internal long Characters; internal bool ReservedInput; internal bool AssetPayload; internal bool AssetRecord; internal long KnownAssetBytes; internal long MaterializedAssetBytes; }
}
