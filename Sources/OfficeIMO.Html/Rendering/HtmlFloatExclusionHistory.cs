namespace OfficeIMO.Html;

/// <summary>
/// The floats that content of one box has to stay clear of: those of the boxes around it, seen from its own origin, and
/// those placed in it so far. A nested box reads the surrounding ones where they are, so a long document does not copy
/// all earlier floats for each of its blocks.
/// </summary>
internal sealed class HtmlFloatExclusionHistory {
    private readonly HtmlFloatExclusionHistory? _surrounding;
    private readonly int _surroundingItems;
    private readonly double _x;
    private readonly double _y;
    private readonly List<HtmlFloatExclusion> _items = new();
    private readonly HtmlFloatReach _reach = new();

    internal HtmlFloatExclusionHistory(HtmlFloatExclusionHistory? surrounding = null, double x = 0D, double y = 0D) {
        _surrounding = surrounding;
        _surroundingItems = surrounding?._items.Count ?? 0;
        _x = x;
        _y = y;
        Count = surrounding?.Count ?? 0;
    }

    internal int Count { get; private set; }

    internal void Add(HtmlFloatExclusion exclusion) {
        _items.Add(exclusion);
        _reach.Add(exclusion.Side, exclusion.Y, exclusion.Bottom);
        Count++;
    }

    /// <summary>Moves the floats of this box, without those of the boxes around it.</summary>
    internal void MoveOwn(double offset) {
        HtmlFloatExclusion[] items = _items.ToArray();
        _items.Clear();
        _reach.RemoveFrom(0);
        Count -= items.Length;
        foreach (HtmlFloatExclusion item in items) Add(item.Shift(0D, offset));
    }

    /// <summary>The floats that reach below a start and stand above an end, newest first.</summary>
    internal IEnumerable<HtmlFloatExclusion> Between(double start, double end, Action<long> charge) => Between(_items.Count, start, end, charge);

    private IEnumerable<HtmlFloatExclusion> Between(int count, double start, double end, Action<long> charge) {
        foreach (int index in _reach.Below(start, count, charge)) {
            if (_items[index].Y < end) yield return _items[index];
        }
        if (_surrounding == null) yield break;
        // The margin keeps floats that rounding moves across an edge; callers apply their exact tests.
        foreach (HtmlFloatExclusion item in _surrounding.Between(_surroundingItems, start - _y - 0.0001D, end - _y + 0.0001D, charge))
            yield return item.Shift(_x, _y);
    }

    internal double FurthestBottom(string side) => FurthestBottom(side, _items.Count);

    private double FurthestBottom(string side, int count) => Math.Max(_reach.FurthestBottom(side, count),
        _surrounding == null ? double.NegativeInfinity : _surrounding.FurthestBottom(side, _surroundingItems) + _y);

    internal double LowestTop => LowestTopOf(_items.Count);

    private double LowestTopOf(int count) => Math.Max(_reach.LowestTop(count),
        _surrounding == null ? double.NegativeInfinity : _surrounding.LowestTopOf(_surroundingItems) + _y);
}

/// <summary>
/// How far down the floats of a list reach. Floats are placed downwards, so the ones near a position are found from the
/// end of the list, past the many shorter floats that a tall one, such as a sidebar, stands beside.
/// </summary>
internal sealed class HtmlFloatReach {
    private readonly List<Entry> _entries = new();

    internal void Add(string side, double top, double bottom) {
        int longer = _entries.Count - 1;
        while (longer >= 0 && _entries[longer].Bottom <= bottom) longer = _entries[longer].PreviousLonger;
        Entry last = _entries.Count == 0
            ? new Entry(0D, -1, double.NegativeInfinity, double.NegativeInfinity, double.NegativeInfinity) : _entries[_entries.Count - 1];
        _entries.Add(new Entry(bottom, longer,
            side == "right" ? last.FurthestLeft : Math.Max(last.FurthestLeft, bottom),
            side == "right" ? Math.Max(last.FurthestRight, bottom) : last.FurthestRight,
            Math.Max(last.LowestTop, top)));
    }

    internal void RemoveFrom(int index) => _entries.RemoveRange(index, _entries.Count - index);

    /// <summary>The indexes of those of the first floats that end below a position, newest first.</summary>
    internal IEnumerable<int> Below(double position, int count, Action<long> charge) {
        for (int index = count - 1; index >= 0;) {
            charge(1L);
            Entry entry = _entries[index];
            if (entry.Bottom > position) yield return index--;
            else index = entry.PreviousLonger;
        }
    }

    /// <summary>The furthest bottom among the first floats of a side.</summary>
    internal double FurthestBottom(string side, int count) {
        if (count == 0) return double.NegativeInfinity;
        Entry last = _entries[count - 1];
        return side == "left" ? last.FurthestLeft : side == "right" ? last.FurthestRight : Math.Max(last.FurthestLeft, last.FurthestRight);
    }

    /// <summary>The lowest top among the first floats.</summary>
    internal double LowestTop(int count) => count == 0 ? double.NegativeInfinity : _entries[count - 1].LowestTop;

    /// <param name="Bottom">The bottom of the float itself.</param>
    /// <param name="PreviousLonger">The nearest earlier float that ends below it, or -1. All floats between them end above both.</param>
    /// <param name="FurthestLeft">The furthest bottom of this left float and those before it.</param>
    /// <param name="FurthestRight">The furthest bottom of this right float and those before it.</param>
    /// <param name="LowestTop">The lowest top of this float and those before it.</param>
    private readonly record struct Entry(double Bottom, int PreviousLonger, double FurthestLeft, double FurthestRight, double LowestTop);
}
