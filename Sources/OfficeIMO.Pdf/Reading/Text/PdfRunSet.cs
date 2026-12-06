namespace OfficeIMO.Pdf;

/// <summary>
/// Issues the identity numbers of text runs. Each thread takes numbers from its own block, so the runs one page
/// parse creates are numbered nearly consecutively and run sets over a page stay small arrays.
/// </summary>
internal static class PdfRunIds {
    private const int BlockSize = 4096;
    private static long s_next;
    [ThreadStatic] private static long t_next;
    [ThreadStatic] private static long t_limit;

    internal static long Next() {
        long next = t_next;
        if (next == t_limit) {
            next = Interlocked.Add(ref s_next, BlockSize) - BlockSize + 1;
            t_limit = next + BlockSize;
        }
        t_next = next + 1;
        return next;
    }
}

/// <summary>
/// The window of run identity numbers an index covers. Numbers outside a window that would grow too large go
/// to a hash-based overflow instead, so the result never depends on how the numbers were issued.
/// </summary>
internal struct PdfRunIdWindow {
    private long _first;
    private int _length;

    internal int Length => _length;

    /// <summary>The position of <paramref name="id"/> in the window, or -1.</summary>
    internal readonly int IndexOf(long id) {
        long offset = id - _first;
        return offset >= 0 && offset < _length ? (int)offset : -1;
    }

    /// <summary>
    /// Widens the window to hold <paramref name="id"/> when its length stays within <paramref name="maximumLength"/>. Lengths are whole multiples of 64
    /// and the window grows towards the new number, so existing entries move by <paramref name="shift"/>, which is
    /// also a multiple of 64. Returns false to use the overflow.
    /// </summary>
    internal bool TryInclude(long id, long maximumLength, out int newLength, out int shift) {
        shift = 0;
        newLength = _length;
        if (_length == 0) {
            _first = id - 64;
            newLength = _length = 256;
            return true;
        }
        if (IndexOf(id) >= 0) return true;
        long end = _first + _length;
        long needed = id < _first ? end - id : id + 1 - _first;
        needed = (needed + 63) & ~63L;
        if (needed > maximumLength) return false;
        long length = Math.Min(maximumLength & ~63L, Math.Max((long)_length * 2, needed));
        if (id < _first) {
            shift = (int)(length - _length);
            _first = end - length;
        }
        newLength = _length = (int)length;
        return true;
    }
}

/// <summary>A set of text runs by identity, as one bit per run number over the numbers it holds.</summary>
internal sealed class PdfRunSet {
    private const long MaximumBits = 1L << 22;
    private PdfRunIdWindow _window;
    private ulong[] _bits = Array.Empty<ulong>();
    private HashSet<PdfTextSpan>? _overflow;

    internal int Count { get; private set; }

    internal bool Add(PdfTextSpan run) {
        if (_overflow is not null && _overflow.Contains(run)) return false;
        long id = run.RunId;
        int index = _window.IndexOf(id);
        if (index < 0) {
            int oldLength = _window.Length;
            // A bit costs far less than a hash entry, so the window may be much wider than the set is large.
            if (!_window.TryInclude(id, Math.Min(MaximumBits, Math.Max(4096L, (Count + 1L) * 64L)), out int length, out int shift)) {
                (_overflow ??= new HashSet<PdfTextSpan>()).Add(run);
                Count++;
                return true;
            }
            if (length != oldLength || shift != 0) _bits = Resize(_bits, length, shift);
            index = _window.IndexOf(id);
        }
        ulong mask = 1UL << (index & 63);
        ref ulong word = ref _bits[index >> 6];
        if ((word & mask) != 0) return false;
        word |= mask;
        Count++;
        return true;
    }

    internal bool Contains(PdfTextSpan run) {
        int index = _window.IndexOf(run.RunId);
        if (index >= 0 && (_bits[index >> 6] & (1UL << (index & 63))) != 0) return true;
        return _overflow is not null && _overflow.Contains(run);
    }

    private static ulong[] Resize(ulong[] bits, int length, int shift) {
        var resized = new ulong[length >> 6];
        Array.Copy(bits, 0, resized, shift >> 6, bits.Length);
        return resized;
    }
}

/// <summary>A map from text runs, by identity, to values, as an array over the run numbers it holds.</summary>
internal sealed class PdfRunMap<TValue> {
    private PdfRunIdWindow _window;
    private PdfTextSpan?[] _keys = Array.Empty<PdfTextSpan?>();
    private TValue[] _values = Array.Empty<TValue>();
    private Dictionary<PdfTextSpan, TValue>? _overflow;
    private int _count;
    private readonly int _capacity;

    /// <param name="capacity">The number of runs the map is expected to hold, which widens the window it may use from the start.</param>
    internal PdfRunMap(int capacity = 0) => _capacity = capacity;

    internal bool TryGetValue(PdfTextSpan run, out TValue value) {
        int index = _window.IndexOf(run.RunId);
        if (index >= 0 && ReferenceEquals(_keys[index], run)) {
            value = _values[index];
            return true;
        }
        if (_overflow is not null && _overflow.TryGetValue(run, out value!)) return true;
        value = default!;
        return false;
    }

    /// <summary>Adds or replaces the value of <paramref name="run"/>.</summary>
    internal void Set(PdfTextSpan run, TValue value) {
        if (_overflow is not null && _overflow.ContainsKey(run)) {
            _overflow[run] = value;
            return;
        }
        long id = run.RunId;
        int index = _window.IndexOf(id);
        if (index < 0) {
            int oldLength = _window.Length;
            // A slot costs about half a dictionary entry, so the window stays near the number of entries.
            if (!_window.TryInclude(id, Math.Max(256L, (Math.Max(_count, _capacity) + 1L) * 2L), out int length, out int shift)) {
                (_overflow ??= new Dictionary<PdfTextSpan, TValue>())[run] = value;
                return;
            }
            if (length != oldLength || shift != 0) {
                var keys = new PdfTextSpan?[length];
                var values = new TValue[length];
                Array.Copy(_keys, 0, keys, shift, _keys.Length);
                Array.Copy(_values, 0, values, shift, _values.Length);
                _keys = keys;
                _values = values;
            }
            index = _window.IndexOf(id);
        }
        if (_keys[index] is null) _count++;
        _keys[index] = run;
        _values[index] = value;
    }
}
