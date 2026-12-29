#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvWriter
{
    /// <summary>Rows that may need more room than this in the staging buffer are appended field by field.</summary>
    private const int MaxStagedTextRowLength = 1 << 20;

    /// <summary>
    /// Appends a row of text under the default quoting rule as <see cref="AppendRecordDefault(StringBuilder, string?[], char, string)"/>
    /// does, but escapes fields into one staging buffer and appends it with as few builder calls as it can: short fields
    /// with the one-pass and vector escapers, longer ones holding quotes with a vector search and a copy that doubles
    /// quotes eight units at a time, and longer ones without quotes straight from the string.
    /// </summary>
    internal static void AppendRecordDefault(StringBuilder buffer, string?[] values, char delimiter, string newLine, ref char[]? staging)
    {
        long room = newLine.Length + values.Length;
        foreach (string? value in values) room += (value?.Length ?? 0) * 2L + 2;
        if (room > MaxStagedTextRowLength)
        {
            AppendRecordDefault(buffer, values, delimiter, newLine);
            return;
        }

        if (staging == null || staging.Length < room)
        {
            staging = new char[Math.Max((int)room, Math.Max(1024, (staging?.Length ?? 0) * 2))];
        }

        Span<char> destination = staging;
        int position = 0;
        for (int index = 0; index < values.Length; index++)
        {
            if (index > 0) destination[position++] = delimiter;
            string? text = values[index];
            if (text == null) continue;
            if (text.Length > EscapedShortTextLength)
            {
                // Long text without quotes to double goes to the builder as it is, so it is copied once, not twice.
                int special = IndexOfCsvSpecial(text, delimiter);
                if (special < 0 || text.IndexOf('"', special) < 0)
                {
                    if (special >= 0) destination[position++] = '"';
                    buffer.Append(destination.Slice(0, position));
                    buffer.Append(text);
                    position = 0;
                    if (special >= 0) destination[position++] = '"';
                    continue;
                }
            }

            position += WriteEscapedTextField(text, destination.Slice(position), delimiter);
        }

        newLine.AsSpan().CopyTo(destination.Slice(position));
        buffer.Append(destination.Slice(0, position + newLine.Length));
    }

    /// <summary>Writes one field under the default quoting rule into room for twice its length and two quotes.</summary>
    private static int WriteEscapedTextField(string text, Span<char> destination, char delimiter)
    {
        if (delimiter == ',' && text.Length <= EscapedShortTextLength)
        {
            if (text.Length <= ShortTextLength && TryCopyPlainText(text, destination, out _)) return text.Length;
            if (TryWriteEscapedShortText(text, destination, out int written)) return written;
        }

        if (IndexOfCsvSpecial(text, delimiter) < 0)
        {
            text.AsSpan().CopyTo(destination);
            return text.Length;
        }

        destination[0] = '"';
        int count = 1 + DoubleQuotes(text.AsSpan(), destination.Slice(1));
        destination[count] = '"';
        return count + 1;
    }

    /// <summary>
    /// Copies text with every quote doubled: eight units at a time while they hold no quote, one at a time where they do.
    /// <paramref name="destination"/> holds at least twice the text length. UTF-8 output takes ASCII text only.
    /// </summary>
    private static int DoubleQuotes<TChar>(ReadOnlySpan<char> text, Span<TChar> destination)
        where TChar : unmanaged
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(destination.Length, text.Length * 2L, nameof(destination));
        ref ushort source = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(text));
        ref TChar target = ref MemoryMarshal.GetReference(destination);
        int read = 0;
        int written = 0;
        if (Vector128.IsHardwareAccelerated)
        {
            Vector128<ushort> quote = Vector128.Create((ushort)'"');
            while (read <= text.Length - Vector128<ushort>.Count)
            {
                Vector128<ushort> units = Vector128.LoadUnsafe(ref source, (nuint)read);
                if (Vector128.EqualsAny(units, quote))
                {
                    written = DoubleQuotes(ref source, read, read + Vector128<ushort>.Count, ref target, written);
                }
                else
                {
                    if (typeof(TChar) == typeof(byte))
                    {
                        Unsafe.WriteUnaligned(ref Unsafe.As<TChar, byte>(ref Unsafe.Add(ref target, written)),
                            Vector128.Narrow(units, units).AsUInt64().ToScalar());
                    }
                    else
                    {
                        units.StoreUnsafe(ref Unsafe.As<TChar, ushort>(ref target), (nuint)written);
                    }

                    written += Vector128<ushort>.Count;
                }

                read += Vector128<ushort>.Count;
            }
        }

        return DoubleQuotes(ref source, read, text.Length, ref target, written);
    }

    /// <summary>
    /// Copies units one at a time, always writing a quote after each and keeping it only after a quote, so text dense
    /// with quotes costs no mispredicted branches. The spare quote stays within twice the units read.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int DoubleQuotes<TChar>(ref ushort source, int read, int end, ref TChar target, int written)
        where TChar : unmanaged
    {
        for (; read < end; read++)
        {
            char character = (char)Unsafe.Add(ref source, read);
            Unsafe.Add(ref target, written) = CsvShortestDouble.Unit<TChar>(character);
            Unsafe.Add(ref target, written + 1) = CsvShortestDouble.Unit<TChar>('"');
            written += character == '"' ? 2 : 1;
        }

        return written;
    }
}
#endif
