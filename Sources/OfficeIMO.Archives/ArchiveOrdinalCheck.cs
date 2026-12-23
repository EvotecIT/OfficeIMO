namespace OfficeIMO.Archives;

/// <summary>Finds a repeated ordinal in a request. Ordinals in rising order, as in the inventory, need no set.</summary>
internal struct ArchiveOrdinalCheck {
    private readonly int[] _ordinals;
    private HashSet<int>? _seen;
    private int _count;

    /// <param name="ordinals">Receives each accepted ordinal, in request order.</param>
    internal ArchiveOrdinalCheck(int[] ordinals) { _ordinals = ordinals; _seen = null; _count = 0; }

    /// <summary>Accepts the next ordinal, or returns false when it repeats an earlier one.</summary>
    internal bool Add(int ordinal) {
        if (_seen == null && _count > 0 && ordinal <= _ordinals[_count - 1]) {
            _seen = new HashSet<int>();
            for (int index = 0; index < _count; index++) _seen.Add(_ordinals[index]);
        }
        if (_seen?.Add(ordinal) == false) return false;
        _ordinals[_count++] = ordinal;
        return true;
    }
}
