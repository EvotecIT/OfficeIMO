namespace OfficeIMO.Archives;

/// <summary>Local and operation-wide decompression accounting for formats with whole-block decoding.</summary>
internal sealed class ArchiveBlockBudget {
    private readonly ArchiveLimits _limits;
    private readonly long _previousWork;
    private readonly bool _expansionReserved;
    private readonly Compression.ZstandardSeekableWork? _shared;
    private long _sevenZipKeyRounds, _sevenZipKeyBytes;
    private int _sevenZipKeys;
    private Dictionary<(int Power, string Salt), byte[]>? _sevenZipKeyCache;
    internal long Work { get; private set; }
    internal long Expanded { get; private set; }
    internal long MaximumWindow => _limits.Window;
    internal string? SevenZipPassword => _limits.SevenZipPassword;
    internal long MaximumTemporary => _limits.TemporaryBytes;

    internal ArchiveBlockBudget(ArchiveLimits limits, long previousWork = 0, bool expansionReserved = false) {
        _limits = limits;
        _previousWork = previousWork;
        _expansionReserved = expansionReserved;
    }

    /// <summary>A budget whose MaxDecompressionWorkBytes is shared with every other budget on <paramref name="shared"/>,
    /// which each charge claims atomically, so budgets used at the same time can't together exceed it.</summary>
    internal ArchiveBlockBudget(ArchiveLimits limits, Compression.ZstandardSeekableWork shared, bool expansionReserved = false)
        : this(limits, 0, expansionReserved) => _shared = shared;

    /// <summary>Counts work that was already charged to the operation budget, such as a probe decoded under its own
    /// budget, against this budget's MaxDecompressionWorkBytes.</summary>
    internal void AddCharged(long work) {
        long next = Work;
        ArchiveLimits.Add(ref next, work, _limits.DecompressionWork.MaxBytes - _previousWork,
            nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes));
        Work = next;
    }

    /// <summary>Whether <see cref="Charge"/> would accept these amounts now, without charging them.</summary>
    internal bool Allows(long expanded, long work) {
        if (_shared != null || work > _limits.DecompressionWork.MaxBytes - _previousWork - Work) return false;
        try {
            _limits.Operation.CheckRead(0, _expansionReserved ? 0 : expanded, work);
            return true;
        } catch (OfficeLimitExceededException) {
            return false;
        }
    }

    internal void Charge(long expanded, long work, long? selected = null) {
        long next = Work;
        ArchiveLimits.Add(ref next, work, _shared == null ? _limits.DecompressionWork.MaxBytes - _previousWork : long.MaxValue,
            nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes));
        long nextExpanded = checked(Expanded + expanded);
        long sharedExpanded = _expansionReserved ? 0 : expanded;
        _shared?.Claim(work, _limits.DecompressionWork.MaxBytes);
        try {
            if (selected is long selectedBytes)
                _limits.Operation.ReserveRead(selectedBytes, sharedExpanded, work);
            else
                _limits.Operation.Decode(sharedExpanded, work);
        } catch {
            _shared?.Release(work);
            throw;
        }
        Work = next;
        Expanded = nextExpanded;
    }

    /// <summary>The work that this budget and the operation still allow.</summary>
    internal long RemainingWork => Math.Min(OwnWork, _limits.Operation.RemainingWorkBytes);

    private long OwnWork => Math.Max(0, _limits.DecompressionWork.MaxBytes - _previousWork - Work);

    /// <summary>The refusal of more than <see cref="RemainingWork"/>.</summary>
    internal OfficeLimitExceededException WorkExceeded() => OwnWork <= _limits.Operation.RemainingWorkBytes
        ? ArchiveLimits.Exceeded(nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes), _limits.DecompressionWork.MaxBytes - _previousWork)
        : ArchiveLimits.Exceeded("Operation.MaxDecompressionWorkBytes", _limits.Operation.WorkLimitBytes);

    /// <summary>Counts work that was done before a read was refused or failed, up to the limits. It never throws, so the next
    /// read under the same operation budget doesn't get that work again.</summary>
    internal void Spend(long work) {
        if (_shared == null) Work += Math.Min(work, OwnWork);
        _limits.Operation.Spend(work);
    }

    /// <summary>Charges work whose amount was only known after it was done. A refusal still counts it.</summary>
    internal void ChargeDone(long expanded, long work) {
        try {
            Charge(expanded, work);
        } catch (OfficeLimitExceededException) {
            Spend(work);
            throw;
        }
    }

    internal const long MaximumSevenZipKdfRounds = 1 << 22, MaximumSevenZipKdfBytes = 128L * 1024 * 1024;

    internal void ChargeSevenZipKey(int rounds, long bytes) {
        const int maximumKeys = 64;
        ArchiveLimits.Check(_sevenZipKeys + 1, maximumKeys, "MaxSevenZipAesKeyDerivations");
        long nextRounds = _sevenZipKeyRounds, nextBytes = _sevenZipKeyBytes;
        ArchiveLimits.Add(ref nextRounds, rounds, MaximumSevenZipKdfRounds, "MaxSevenZipAesKdfRounds");
        ArchiveLimits.Add(ref nextBytes, bytes, MaximumSevenZipKdfBytes, "MaxSevenZipAesKdfBytes");
        Charge(0, rounds + bytes);
        _sevenZipKeyRounds = nextRounds;
        _sevenZipKeyBytes = nextBytes;
        _sevenZipKeys++;
    }

    internal byte[]? FindSevenZipKey((int Power, string Salt) key) =>
        _sevenZipKeyCache != null && _sevenZipKeyCache.TryGetValue(key, out byte[]? value) ? value : null;

    internal void RememberSevenZipKey((int Power, string Salt) key, byte[] value) =>
        (_sevenZipKeyCache ??= new()).Add(key, value);

    internal void ClearSevenZipKeys() {
        if (_sevenZipKeyCache == null) return;
        foreach (byte[] key in _sevenZipKeyCache.Values) Array.Clear(key, 0, key.Length);
        _sevenZipKeyCache.Clear();
        _sevenZipKeyCache = null;
    }
}
