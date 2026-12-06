using System.Runtime.InteropServices;

namespace OfficeIMO.Csv;

/// <summary>
/// Shares repeated field strings within one read. The table has a fixed size, so it costs the same however many
/// distinct values a file holds: a value that comes back after many other distinct values may be a new instance.
/// </summary>
/// <remarks>
/// Readers also sample each column. When fewer than one in eight of a column's first <see cref="ColumnSample"/>
/// values were already cached, the reader stops sharing that column for the rest of the read, so columns of unique
/// values such as keys and timestamps cost no lookups. Each value has two candidate slots, and a miss replaces the
/// older of the two, so a colliding value can't push out a value that keeps repeating. The hash isn't randomized:
/// colliding input can only cost reuse, never time, because a lookup checks at most two slots.
/// </remarks>
internal sealed class CsvStringCache
{
    private const int SlotCount = 4096;
    private const int ColumnSample = 512;
    private readonly string?[] _slots = new string?[SlotCount];
    // Per column: lookups so far, then hits, until the sample decides; -1 once the column is skipped.
    private int[] _columnLookups = new int[16];
    private int[] _columnHits = new int[16];
    // Whether the last Reuse found the value already cached.
    private bool _hit;

    /// <summary>Whether the sample showed that this column's values rarely repeat.</summary>
    internal bool Skips(int column) => column < _columnLookups.Length && _columnLookups[column] < 0;

    /// <summary>Shares <paramref name="value"/> and counts the lookup toward <paramref name="column"/>'s sample.</summary>
    internal string Reuse(ReadOnlySpan<char> value, int column)
    {
        string result = Reuse(value);
        Count(column, _hit);
        return result;
    }

    /// <summary>Shares <paramref name="value"/> and counts the lookup toward <paramref name="column"/>'s sample.</summary>
    internal string Reuse(string value, int column)
    {
        string result = Reuse(value);
        Count(column, _hit);
        return result;
    }

    private void Count(int column, bool hit)
    {
        if (column >= _columnLookups.Length)
        {
            int size = Math.Max(column + 1, _columnLookups.Length * 2);
            Array.Resize(ref _columnLookups, size);
            Array.Resize(ref _columnHits, size);
        }
        int lookups = _columnLookups[column];
        if (lookups < 0 || lookups >= ColumnSample) return;
        if (hit) _columnHits[column]++;
        _columnLookups[column] = ++lookups;
        if (lookups == ColumnSample && _columnHits[column] < ColumnSample / 8) _columnLookups[column] = -1;
    }

    /// <summary>Returns the cached string equal to <paramref name="value"/>, caching it when there is none.</summary>
    internal string Reuse(string value)
    {
        _hit = true;
        if (value.Length == 0) return string.Empty;
        int slot = FirstSlot(value.AsSpan());
        string? first = _slots[slot];
        if (first is not null && string.Equals(first, value, StringComparison.Ordinal)) return first;
        string? second = _slots[slot + 1];
        if (second is not null && string.Equals(second, value, StringComparison.Ordinal)) return Promote(slot, second, first);
        _hit = false;
        return Insert(slot, value, first);
    }

    /// <summary>Returns the cached string equal to <paramref name="value"/>, allocating one only on a miss.</summary>
    internal string Reuse(ReadOnlySpan<char> value)
    {
        _hit = true;
        if (value.IsEmpty) return string.Empty;
        int slot = FirstSlot(value);
        string? first = _slots[slot];
        if (first is not null && value.SequenceEqual(first.AsSpan())) return first;
        string? second = _slots[slot + 1];
        if (second is not null && value.SequenceEqual(second.AsSpan())) return Promote(slot, second, first);
        _hit = false;
        return Insert(slot, value.ToString(), first);
    }

#if NET8_0_OR_GREATER
    /// <summary>Shares an ASCII field read straight from its UTF-8 bytes, which equal its characters.</summary>
    internal string ReuseAscii(ReadOnlySpan<byte> value, int column)
    {
        _hit = true;
        string result;
        if (value.IsEmpty) result = string.Empty;
        else
        {
            int slot = FirstSlot(value);
            string? first = _slots[slot];
            if (first is not null && System.Text.Ascii.Equals(value, first.AsSpan())) result = first;
            else
            {
                string? second = _slots[slot + 1];
                if (second is not null && System.Text.Ascii.Equals(value, second.AsSpan())) result = Promote(slot, second, first);
                else
                {
                    _hit = false;
                    result = Insert(slot, System.Text.Encoding.ASCII.GetString(value), first);
                }
            }
        }
        Count(column, _hit);
        return result;
    }

    /// <summary>The same slot <see cref="FirstSlot(ReadOnlySpan{char})"/> gives the characters these ASCII bytes encode.</summary>
    private static int FirstSlot(ReadOnlySpan<byte> value)
    {
        uint hash = (uint)value.Length * 0x9E3779B1u;
        int pairs = value.Length >> 1;
        for (int i = 0; i < pairs; i++)
            hash = (RotateLeft(hash, 5) ^ (value[2 * i] | (uint)value[2 * i + 1] << 16)) * 0x27D4EB2Fu;
        if ((value.Length & 1) != 0) hash = (RotateLeft(hash, 5) ^ value[value.Length - 1]) * 0x27D4EB2Fu;
        hash ^= hash >> 15;
        return (int)(hash & (SlotCount - 2));
    }
#endif

    /// <summary>Forgets every cached string, so a later read shares none of this read's instances.</summary>
    internal void Clear()
    {
        Array.Clear(_slots, 0, _slots.Length);
        Array.Clear(_columnLookups, 0, _columnLookups.Length);
        Array.Clear(_columnHits, 0, _columnHits.Length);
    }

    private string Promote(int slot, string hit, string? first)
    {
        _slots[slot] = hit;
        _slots[slot + 1] = first;
        return hit;
    }

    private string Insert(int slot, string value, string? first)
    {
        _slots[slot + 1] = first;
        _slots[slot] = value;
        return value;
    }

    /// <summary>The even index of the slot pair for <paramref name="value"/>.</summary>
    private static int FirstSlot(ReadOnlySpan<char> value)
    {
        uint hash = (uint)value.Length * 0x9E3779B1u;
        ReadOnlySpan<uint> pairs = MemoryMarshal.Cast<char, uint>(value);
        for (int i = 0; i < pairs.Length; i++) hash = (RotateLeft(hash, 5) ^ pairs[i]) * 0x27D4EB2Fu;
        if ((value.Length & 1) != 0) hash = (RotateLeft(hash, 5) ^ value[value.Length - 1]) * 0x27D4EB2Fu;
        hash ^= hash >> 15;
        return (int)(hash & (SlotCount - 2));
    }

    private static uint RotateLeft(uint value, int count) => (value << count) | (value >> (32 - count));
}

internal static partial class CsvParser
{
    private static CsvStringCache? CreateStringCache(CsvParsingSettings options) =>
        options.InternStrings ? new CsvStringCache() : null;

    /// <summary>Shares normalized field strings only within the caller's read operation.</summary>
    private static string ReuseFieldString(string value, CsvStringCache? cache) => cache is null ? value : cache.Reuse(value);
}
