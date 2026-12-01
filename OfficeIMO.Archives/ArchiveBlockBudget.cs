namespace OfficeIMO.Archives;

/// <summary>Local and operation-wide decompression accounting for formats with whole-block decoding.</summary>
internal sealed class ArchiveBlockBudget {
    private readonly ArchiveLimits _limits;
    private readonly long _previousWork;
    private readonly bool _expansionReserved;
    internal long Work { get; private set; }
    internal long Expanded { get; private set; }
    internal long MaximumWindow => _limits.Window;
    internal long MaximumTemporary => _limits.TemporaryBytes;

    internal ArchiveBlockBudget(ArchiveLimits limits, long previousWork = 0, bool expansionReserved = false) {
        _limits = limits;
        _previousWork = previousWork;
        _expansionReserved = expansionReserved;
    }

    internal void Charge(long expanded, long work) {
        long next = Work;
        ArchiveLimits.Add(ref next, work, _limits.DecompressionWork.MaximumBytes - _previousWork,
            nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.Decode(_expansionReserved ? 0 : expanded, work);
        Work = next;
        Expanded = checked(Expanded + expanded);
    }
}
