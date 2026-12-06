using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics;
#endif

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
    private const int SlotBits = 11;
    private const int SlotCount = 2 << SlotBits;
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
    /// <summary>
    /// Shares an ASCII field read straight from its UTF-8 bytes, which equal its characters, and counts the lookup
    /// toward <paramref name="column"/>'s sample. Returns null, and looks nothing up, when the column is skipped.
    /// </summary>
    internal string? ShareAscii(ReadOnlySpan<byte> value, int column)
    {
        int[] lookups = _columnLookups;
        int state = (uint)column < (uint)lookups.Length ? lookups[column] : 0;
        if (state < 0) return null;
        if (value.IsEmpty) return string.Empty;
        int slot = FirstSlot(value);
        string? first = _slots[slot];
        if (first is not null && SameAscii(value, first))
        {
            if (state < ColumnSample) Count(column, hit: true);
            return first;
        }
        return ShareAsciiMiss(value, column, slot, first);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private string ShareAsciiMiss(ReadOnlySpan<byte> value, int column, int slot, string? first)
    {
        string? second = _slots[slot + 1];
        bool hit = second is not null && SameAscii(value, second);
        string result = hit ? Promote(slot, second!, first) : Insert(slot, System.Text.Encoding.ASCII.GetString(value), first);
        Count(column, hit);
        return result;
    }

    /// <summary>Whether <paramref name="text"/> holds exactly the characters of the ASCII <paramref name="value"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool SameAscii(ReadOnlySpan<byte> value, string text)
    {
        int length = value.Length;
        if (text.Length != length) return false;
        ref byte bytes = ref MemoryMarshal.GetReference(value);
        ref ushort characters = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(text.AsSpan()));
        if (length < 8 || !Vector128.IsHardwareAccelerated)
        {
            for (int i = 0; i < length; i++)
                if (Unsafe.Add(ref characters, i) != Unsafe.Add(ref bytes, i)) return false;
            return true;
        }
        for (int offset = 0; offset < length - 8; offset += 8)
            if (!SameEight(ref bytes, ref characters, offset)) return false;
        return SameEight(ref bytes, ref characters, length - 8);
    }

    // Widening the eight bytes keeps them exact, so any character above 0xFF can't match.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool SameEight(ref byte bytes, ref ushort characters, int offset) =>
        Vector128.WidenLower(Vector128.CreateScalarUnsafe(Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref bytes, offset))).AsByte())
            == Vector128.LoadUnsafe(ref characters, (nuint)offset);

    /// <summary>The same slot <see cref="FirstSlot(ReadOnlySpan{char})"/> gives the characters these ASCII bytes encode.</summary>
    private static int FirstSlot(ReadOnlySpan<byte> value)
    {
        ref byte first = ref MemoryMarshal.GetReference(value);
        int length = value.Length;
        ulong hash = (ulong)length * 0x9E3779B97F4A7C15UL;
        if (length < 8)
        {
            ulong word;
            if (length >= 4)
                word = Unsafe.ReadUnaligned<uint>(ref first) | (ulong)Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref first, length - 4)) << 32;
            else
            {
                word = 0;
                for (int i = 0; i < length; i++) word |= (ulong)Unsafe.Add(ref first, i) << (8 * i);
            }
            return Slot(Mix(hash, word));
        }
        for (int offset = 0; offset < length - 8; offset += 8)
            hash = Mix(hash, Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref first, offset)));
        return Slot(Mix(hash, Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref first, length - 8))));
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

    /// <summary>
    /// The even index of the slot pair for <paramref name="value"/>. It hashes the low byte of each character, eight at
    /// a time and the first and last four of shorter text, so ASCII text gives the slot its UTF-8 bytes give; other
    /// text only needs a consistent slot.
    /// </summary>
    private static int FirstSlot(ReadOnlySpan<char> value)
    {
        int length = value.Length;
        ulong hash = (ulong)length * 0x9E3779B97F4A7C15UL;
        if (length < 8)
        {
            ulong word = 0;
            if (length >= 4)
            {
                for (int i = 0; i < 4; i++)
                    word |= (ulong)(byte)value[i] << (8 * i) | (ulong)(byte)value[length - 4 + i] << (32 + 8 * i);
            }
            else
            {
                for (int i = 0; i < length; i++) word |= (ulong)(byte)value[i] << (8 * i);
            }
            return Slot(Mix(hash, word));
        }
        for (int offset = 0; offset < length - 8; offset += 8) hash = Mix(hash, LowBytes(value, offset));
        return Slot(Mix(hash, LowBytes(value, length - 8)));
    }

    /// <summary>The low bytes of the eight characters at <paramref name="offset"/>, first character lowest.</summary>
    private static ulong LowBytes(ReadOnlySpan<char> value, int offset)
    {
#if NET8_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated && BitConverter.IsLittleEndian)
        {
            Vector128<ushort> characters = Vector128.LoadUnsafe(
                ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(value)), (nuint)offset);
            return Vector128.Narrow(characters, characters).AsUInt64().ToScalar();
        }
#endif
        ulong word = 0;
        for (int i = 0; i < 8; i++) word |= (ulong)(byte)value[offset + i] << (8 * i);
        return word;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static ulong Mix(ulong hash, ulong word) => (hash ^ word) * 0xFF51AFD7ED558CCDUL;

    /// <summary>The top bits of the hash pick a pair of slots.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int Slot(ulong hash) => (int)(hash >> (64 - SlotBits)) << 1;
}

internal static partial class CsvParser
{
    private static CsvStringCache? CreateStringCache(CsvParsingSettings options) =>
        options.InternStrings ? new CsvStringCache() : null;

    /// <summary>Shares normalized field strings only within the caller's read operation.</summary>
    private static string ReuseFieldString(string value, CsvStringCache? cache) => cache is null ? value : cache.Reuse(value);
}
