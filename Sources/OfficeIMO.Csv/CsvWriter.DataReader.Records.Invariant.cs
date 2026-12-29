#if NET8_0_OR_GREATER
using System.Buffers;
using System.Data;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvWriter
{
    /// <summary>
    /// Column layouts of <see cref="AppendInvariantRecord{TFields, TChar, TLayout}"/>. Each layout is its own
    /// value-type instantiation, so text-only, scalar-only and mixed rows get separate machine code and separate
    /// tiering profiles: writing one shape first does not decide how the others are compiled.
    /// </summary>
    internal interface IInvariantRecordLayout { }

    /// <summary>Every field is a string.</summary>
    internal struct TextRecordLayout : IInvariantRecordLayout { }

    /// <summary>No field is a string.</summary>
    internal struct ScalarRecordLayout : IInvariantRecordLayout { }

    /// <summary>Strings and scalars together.</summary>
    internal struct MixedRecordLayout : IInvariantRecordLayout { }

    internal enum InvariantRecordLayout : byte
    {
        None,
        Text,
        Scalar,
        Mixed
    }

    /// <summary>
    /// The layout of a record <see cref="AppendInvariantRecord{TFields, TChar, TLayout}"/> writes, or None when a
    /// field kind is not one it writes.
    /// </summary>
    internal static InvariantRecordLayout GetInvariantRecordLayout(DataReaderFieldKind[] fieldKinds)
    {
        bool text = false;
        bool scalar = false;
        foreach (DataReaderFieldKind kind in fieldKinds)
        {
            if (kind == DataReaderFieldKind.String)
            {
                text = true;
            }
            else if (kind is DataReaderFieldKind.Int32 or DataReaderFieldKind.Int64 or DataReaderFieldKind.Double
                or DataReaderFieldKind.Decimal or DataReaderFieldKind.Boolean or DataReaderFieldKind.DateTime
                or DataReaderFieldKind.DateTimeOffset)
            {
                scalar = true;
            }
            else
            {
                return InvariantRecordLayout.None;
            }
        }

        return text ? scalar ? InvariantRecordLayout.Mixed : InvariantRecordLayout.Text : InvariantRecordLayout.Scalar;
    }

    /// <summary>
    /// Date format, UTC conversion and null marker of <see cref="AppendInvariantRecord{TFields, TChar, TLayout}"/>,
    /// prepared once per write: the null marker is escaped up front, and encoded once for UTF-8 output.
    /// </summary>
    internal sealed class InvariantValueFormat
    {
        internal InvariantValueFormat(string? dateTimeFormat, bool useUtc, string? nullValue)
        {
            DateTimeFormat = string.IsNullOrEmpty(dateTimeFormat) ? null : dateTimeFormat;
            UseUtc = useUtc;
            FormatsDates = DateTimeFormat is not null || useUtc;
            CsvDateTemplate? template = DateTimeFormat is null ? null : CsvDateTemplate.Create(DateTimeFormat);
            // Plain ASCII dates go straight into the buffer; others are checked for quotes and encoded.
            DateTemplate = template is { IsPlainAscii: true, Length: <= InvariantFieldSpace - 1 } ? template : null;
            NullText = nullValue is null ? null : EscapeText(nullValue);
        }

        /// <summary>The custom date format, or null for the round-trip text.</summary>
        internal string? DateTimeFormat { get; }

        internal bool UseUtc { get; }

        /// <summary>Whether dates differ from their default round-trip text.</summary>
        internal bool FormatsDates { get; }

        /// <summary>The resolved numeric template of the date format when its text never needs quotes, otherwise null.</summary>
        internal CsvDateTemplate? DateTemplate { get; }

        /// <summary>The escaped null marker, or null when nulls stay empty.</summary>
        internal string? NullText { get; }

        private byte[]? _nullBytes;

        /// <summary>
        /// The escaped null marker in the destination's UTF-8 encoding, encoded at the first null field: a marker the
        /// encoding rejects fails only where the text path would write it.
        /// </summary>
        internal byte[] GetNullBytes(Encoding encoding) => _nullBytes ??= encoding.GetBytes(NullText!);

        /// <summary>The default quoting rule for comma output, as <see cref="AppendEscapedRecordText"/> applies it.</summary>
        private static string EscapeText(string text) =>
            NeedsQuotes(text.AsSpan(), ',') ? "\"" + text.Replace("\"", "\"\"") + "\"" : text;
    }

    /// <summary>
    /// Appends a record of strings, integers, doubles, decimals, booleans and dates for comma output in the
    /// invariant culture, as <see cref="AppendDataReaderRecord"/> writes it, in one pass with no per-field
    /// exception handling. <paramref name="format"/> carries the date format, UTC conversion and null marker,
    /// or is null without them. A reader that rejects a typed read throws out of here; the caller then rewinds
    /// the row and writes it through <see cref="AppendDataReaderRecord"/>.
    /// <typeparamref name="TLayout"/> matches <see cref="GetInvariantRecordLayout"/> of the field kinds.
    /// </summary>
    internal static void AppendInvariantRecord<TFields, TChar, TLayout>(
        RecordBuffer<TChar> output, ref TFields fields, DataReaderFieldKind[] fieldKinds, ReadOnlySpan<TChar> newLine, Encoding? encoding,
        InvariantValueFormat? format)
        where TFields : struct, IRecordFields
        where TChar : unmanaged
        where TLayout : struct, IInvariantRecordLayout
    {
        // Fields are written through a local span of the free buffer, committed when it runs short and at the end;
        // every check leaves room for a delimiter and the longest scalar.
        Span<TChar> free = output.GetSpan(InvariantFieldSpace);
        int position = 0;
        for (var i = 0; i < fieldKinds.Length; i++)
        {
            if (free.Length - position < InvariantFieldSpace)
            {
                output.Length += position;
                position = 0;
                free = output.GetSpan(InvariantFieldSpace);
            }

            if (i > 0)
            {
                free[position++] = CsvShortestDouble.Unit<TChar>(',');
            }

            if (fields.IsNull(i))
            {
                if (format?.NullText is not null)
                {
                    AppendNullText(output, ref free, ref position, format, encoding);
                }

                continue;
            }

            if (typeof(TLayout) == typeof(TextRecordLayout))
            {
                AppendInvariantText(output, ref free, ref position, fields.GetString(i), encoding, quotesExpected: true);
                continue;
            }

            Span<TChar> destination = free.Slice(position);
            switch (fieldKinds[i])
            {
                // Rows without strings leave this case out of their code.
                case DataReaderFieldKind.String when typeof(TLayout) != typeof(ScalarRecordLayout):
                    AppendInvariantText(output, ref free, ref position, fields.GetString(i), encoding, quotesExpected: false);
                    break;
                case DataReaderFieldKind.Int32:
                    position += FormatInt32(fields.GetInt32(i), destination);
                    break;
                case DataReaderFieldKind.Int64:
                    position += FormatInt64(fields.GetInt64(i), destination);
                    break;
                case DataReaderFieldKind.Double:
                    double number = fields.GetDouble(i);
                    int formatted = FormatDouble(number, destination);
                    position += formatted > 0 ? formatted : FormatRuntimeScalar(number, destination);
                    break;
                case DataReaderFieldKind.Decimal:
                    decimal amount = fields.GetDecimal(i);
                    position += TryFormatSmallDecimal(amount, destination, out int written) ? written : FormatRuntimeScalar(amount, destination);
                    break;
                case DataReaderFieldKind.Boolean:
                    string boolean = fields.GetBoolean(i) ? "True" : "False";
                    for (var unit = 0; unit < boolean.Length; unit++)
                    {
                        destination[unit] = CsvShortestDouble.Unit<TChar>(boolean[unit]);
                    }

                    position += boolean.Length;
                    break;
                case DataReaderFieldKind.DateTime:
                    DateTime date = fields.GetDateTime(i);
                    if (format is { FormatsDates: true })
                    {
                        AppendFormattedDate(output, ref free, ref position, date, format, encoding);
                    }
                    else
                    {
                        position += FormatRuntimeScalar(date, destination);
                    }

                    break;
                default:
                    DateTimeOffset offsetDate = fields.GetDateTimeOffset(i);
                    if (format is { FormatsDates: true })
                    {
                        AppendFormattedDate(output, ref free, ref position, offsetDate, format, encoding);
                    }
                    else
                    {
                        position += FormatRuntimeScalar(offsetDate, destination);
                    }

                    break;
            }
        }

        output.Length += position;
        output.Write(newLine);
    }

    /// <summary>Writes the escaped null marker at <paramref name="position"/>, renewing the span when it needs more room.</summary>
    private static void AppendNullText<TChar>(
        RecordBuffer<TChar> output, ref Span<TChar> free, ref int position, InvariantValueFormat format, Encoding? encoding)
        where TChar : unmanaged
    {
        ReadOnlySpan<TChar> text = typeof(TChar) == typeof(byte)
            ? MemoryMarshal.Cast<byte, TChar>(format.GetNullBytes(encoding!))
            : MemoryMarshal.Cast<char, TChar>(format.NullText.AsSpan());
        if (free.Length - position < text.Length)
        {
            output.Length += position;
            position = 0;
            free = output.GetSpan(Math.Max(text.Length, InvariantFieldSpace));
        }

        text.CopyTo(free.Slice(position));
        position += text.Length;
    }

    /// <summary>A date in UTC when asked, in the custom format or its round-trip text, as the formatted path writes it.</summary>
    private static void AppendFormattedDate<TChar>(
        RecordBuffer<TChar> output, ref Span<TChar> free, ref int position, DateTime value, InvariantValueFormat format, Encoding? encoding)
        where TChar : unmanaged
    {
        if (format.UseUtc)
        {
            value = value.ToUniversalTime();
        }

        if (format.DateTemplate is { } template)
        {
            // The field check left room for a delimiter and the longest template.
            position += template.Write(value, free.Slice(position));
            return;
        }

        Span<char> text = stackalloc char[64];
        if (TryFormatDate(value, text, out int length, format.DateTimeFormat, CultureInfo.InvariantCulture))
        {
            AppendFormattedText(output, ref free, ref position, text.Slice(0, length), encoding);
        }
        else
        {
            AppendFormattedText(output, ref free, ref position, FormatDateText(value, format.DateTimeFormat, CultureInfo.InvariantCulture), encoding);
        }
    }

    /// <inheritdoc cref="AppendFormattedDate{TChar}(RecordBuffer{TChar}, ref Span{TChar}, ref int, DateTime, InvariantValueFormat, Encoding?)"/>
    private static void AppendFormattedDate<TChar>(
        RecordBuffer<TChar> output, ref Span<TChar> free, ref int position, DateTimeOffset value, InvariantValueFormat format, Encoding? encoding)
        where TChar : unmanaged
    {
        if (format.UseUtc)
        {
            value = value.ToUniversalTime();
        }

        Span<char> text = stackalloc char[64];
        bool formatted = format.DateTimeFormat is null
            ? TryFormatRoundTrip(value, text, out int length)
            : value.TryFormat(text, out length, format.DateTimeFormat, CultureInfo.InvariantCulture);
        if (formatted)
        {
            AppendFormattedText(output, ref free, ref position, text.Slice(0, length), encoding);
        }
        else
        {
            AppendFormattedText(output, ref free, ref position, value.ToString(format.DateTimeFormat, CultureInfo.InvariantCulture), encoding);
        }
    }

    /// <summary>
    /// Writes formatted date text: ASCII text that needs no quotes straight into the span, anything else through the
    /// escaping writers, so a custom format with a comma, quote or non-ASCII literal is written as the text path writes it.
    /// </summary>
    private static void AppendFormattedText<TChar>(
        RecordBuffer<TChar> output, ref Span<TChar> free, ref int position, scoped ReadOnlySpan<char> text, Encoding? encoding)
        where TChar : unmanaged
    {
        Span<TChar> destination = free.Slice(position);
        if (text.Length <= destination.Length)
        {
            ref TChar target = ref MemoryMarshal.GetReference(destination);
            int index = 0;
            for (; index < text.Length; index++)
            {
                char character = text[index];
                if (character >= 128 || (character < 64 && (CommaQuoteMask >> character & 1) != 0))
                {
                    break;
                }

                Unsafe.Add(ref target, index) = CsvShortestDouble.Unit<TChar>(character);
            }

            if (index == text.Length)
            {
                position += text.Length;
                return;
            }
        }

        output.Length += position;
        position = 0;
        if (typeof(TChar) == typeof(byte))
        {
            AppendEscapedUtf8Text(Unsafe.As<RecordBuffer<byte>>(output), text, quoted: false, encoding!);
        }
        else
        {
            AppendEscapedRecordText(Unsafe.As<RecordBuffer<char>>(output), text, ',');
        }

        free = output.GetSpan(InvariantFieldSpace);
    }

    /// <summary>
    /// Writes one text field of <see cref="AppendInvariantRecord{TFields, TChar, TLayout}"/> at
    /// <paramref name="position"/> in <paramref name="free"/>, committing and renewing the span when it needs more
    /// room. Short text is escaped in one pass; <paramref name="quotesExpected"/> skips the plain copy that suits
    /// text that seldom needs quotes.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void AppendInvariantText<TChar>(
        RecordBuffer<TChar> output, ref Span<TChar> free, ref int position, string text, Encoding? encoding, bool quotesExpected)
        where TChar : unmanaged
    {
        if (text.Length <= EscapedShortTextLength)
        {
            int room = text.Length * 2 + 2;
            if (free.Length - position < room)
            {
                output.Length += position;
                position = 0;
                free = output.GetSpan(Math.Max(room, InvariantFieldSpace));
            }

            Span<TChar> destination = free.Slice(position);
            if (!quotesExpected && text.Length <= ShortTextLength && TryCopyPlainText(text, destination, out _))
            {
                position += text.Length;
                return;
            }

            if (TryWriteEscapedShortText(text, destination, out int written))
            {
                position += written;
                return;
            }
        }
        else if (TryCopyPlainText(text, free.Slice(position), out _))
        {
            position += text.Length;
            return;
        }

        output.Length += position;
        position = 0;
        if (typeof(TChar) == typeof(byte))
        {
            AppendEscapedUtf8Text(Unsafe.As<RecordBuffer<byte>>(output), text.AsSpan(), quoted: false, encoding!);
        }
        else
        {
            AppendEscapedRecordText(Unsafe.As<RecordBuffer<char>>(output), text.AsSpan(), ',');
        }

        free = output.GetSpan(InvariantFieldSpace);
    }

    /// <summary>Text up to this length is escaped in one pass into room for twice its length and two quotes.</summary>
    internal const int EscapedShortTextLength = 64;

    /// <summary>
    /// Escapes short text after a comma in one pass: copies it one unit along with its quotes doubled, then adds
    /// the enclosing quotes when it holds a comma, quote or line break, or moves it back when it does not.
    /// <paramref name="destination"/> holds at least twice the text length and two more units. False for
    /// non-ASCII text in UTF-8, which the caller encodes through its encoding.
    /// </summary>
    internal static bool TryWriteEscapedShortText<TChar>(string text, Span<TChar> destination, out int written)
        where TChar : unmanaged
    {
        if (Vector128.IsHardwareAccelerated && text.Length >= Vector128<ushort>.Count)
        {
            // Text without quote characters, the usual case, is checked and copied eight units at a time.
            if (TryWriteEscapedUnquotedText(text, destination, out written, out bool hasQuote))
            {
                return true;
            }

            if (!hasQuote)
            {
                // Non-ASCII text in UTF-8.
                return false;
            }

            if (destination.Length >= text.Length * 2 + 2)
            {
                destination[0] = CsvShortestDouble.Unit<TChar>('"');
                written = 1 + DoubleQuotes(text.AsSpan(), destination.Slice(1));
                destination[written++] = CsvShortestDouble.Unit<TChar>('"');
                return true;
            }
        }

        ref TChar target = ref MemoryMarshal.GetReference(destination);
        int position = 1;
        bool special = false;
        for (var index = 0; index < text.Length; index++)
        {
            char character = text[index];
            if (character < 64)
            {
                if ((CommaQuoteMask >> character & 1) != 0)
                {
                    special = true;
                    if (character == '"')
                    {
                        Unsafe.Add(ref target, position++) = CsvShortestDouble.Unit<TChar>('"');
                    }
                }
            }
            else if (typeof(TChar) == typeof(byte) && character >= 128)
            {
                written = 0;
                return false;
            }

            Unsafe.Add(ref target, position++) = CsvShortestDouble.Unit<TChar>(character);
        }

        if (special)
        {
            target = CsvShortestDouble.Unit<TChar>('"');
            Unsafe.Add(ref target, position++) = CsvShortestDouble.Unit<TChar>('"');
            written = position;
        }
        else
        {
            destination.Slice(1, position - 1).CopyTo(destination);
            written = position - 1;
        }

        return true;
    }

    /// <summary>
    /// The vector path of <see cref="TryWriteEscapedShortText{TChar}"/> for text of at least eight units: finds commas,
    /// quotes, line breaks and, in UTF-8, non-ASCII characters eight at a time (the last eight overlapping the ones
    /// before), then copies the text after an opening quote when it needs one. False with <paramref name="hasQuote"/>
    /// set leaves text holding a quote character to the one-pass loop, which doubles it; false without it is
    /// non-ASCII text in UTF-8, which the caller encodes.
    /// </summary>
    private static bool TryWriteEscapedUnquotedText<TChar>(string text, Span<TChar> destination, out int written, out bool hasQuote)
        where TChar : unmanaged
    {
        written = 0;
        hasQuote = false;
        int length = text.Length;
        if (destination.Length < length + 2)
        {
            // Left to the one-pass loop, which relies on the caller's room for the escaped text.
            hasQuote = true;
            return false;
        }

        ref ushort source = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(text.AsSpan()));
        nuint last = (nuint)(length - Vector128<ushort>.Count);
        Vector128<ushort> quotes = Vector128<ushort>.Zero;
        Vector128<ushort> specials = Vector128<ushort>.Zero;
        Vector128<ushort> nonAscii = Vector128<ushort>.Zero;
        for (nuint offset = 0; ; offset = Math.Min(offset + (nuint)Vector128<ushort>.Count, last))
        {
            Vector128<ushort> units = Vector128.LoadUnsafe(ref source, offset);
            quotes |= Vector128.Equals(units, Vector128.Create((ushort)'"'));
            specials |= Vector128.Equals(units, Vector128.Create((ushort)',')) | Vector128.Equals(units, Vector128.Create((ushort)'\n'))
                | Vector128.Equals(units, Vector128.Create((ushort)'\r'));
            if (typeof(TChar) == typeof(byte))
            {
                nonAscii |= Vector128.GreaterThan(units, Vector128.Create((ushort)127));
            }

            if (offset == last)
            {
                break;
            }
        }

        if (typeof(TChar) == typeof(byte) && nonAscii != Vector128<ushort>.Zero)
        {
            return false;
        }

        if (quotes != Vector128<ushort>.Zero)
        {
            hasQuote = true;
            return false;
        }

        int start = specials == Vector128<ushort>.Zero ? 0 : 1;
        ref TChar target = ref Unsafe.Add(ref MemoryMarshal.GetReference(destination), start);
        for (nuint offset = 0; ; offset = Math.Min(offset + (nuint)Vector128<ushort>.Count, last))
        {
            Vector128<ushort> units = Vector128.LoadUnsafe(ref source, offset);
            if (typeof(TChar) == typeof(byte))
            {
                Unsafe.WriteUnaligned(ref Unsafe.As<TChar, byte>(ref Unsafe.Add(ref target, offset)),
                    Vector128.Narrow(units, units).AsUInt64().ToScalar());
            }
            else
            {
                units.StoreUnsafe(ref Unsafe.As<TChar, ushort>(ref target), offset);
            }

            if (offset == last)
            {
                break;
            }
        }

        if (start == 0)
        {
            written = length;
            return true;
        }

        destination[0] = CsvShortestDouble.Unit<TChar>('"');
        destination[length + 1] = CsvShortestDouble.Unit<TChar>('"');
        written = length + 2;
        return true;
    }

    /// <summary>
    /// Copies text that needs no quotes after a comma when it fits: as is in UTF-16, and in UTF-8 when it is ASCII.
    /// False leaves the text to the escaping writers, with <paramref name="quoted"/> set when it is known to need quotes.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static bool TryCopyPlainText<TChar>(string text, Span<TChar> destination, out bool quoted)
        where TChar : unmanaged
    {
        quoted = false;
        if (text.Length > destination.Length)
        {
            return false;
        }

        if (text.Length <= ShortTextLength)
        {
            // Short text is copied and checked in one pass; the vectorized searches cost more to start than they save.
            if (Vector128.IsHardwareAccelerated && text.Length >= Vector64<ushort>.Count)
            {
                return TryCopyPlainBlocks(text, destination, out quoted);
            }

            ref TChar target = ref MemoryMarshal.GetReference(destination);
            for (var index = 0; index < text.Length; index++)
            {
                char character = text[index];
                if (character < 64)
                {
                    if ((CommaQuoteMask >> character & 1) != 0)
                    {
                        quoted = true;
                        return false;
                    }
                }
                else if (typeof(TChar) == typeof(byte) && character >= 128)
                {
                    return false;
                }

                Unsafe.Add(ref target, index) = CsvShortestDouble.Unit<TChar>(character);
            }

            return true;
        }

        if (NeedsQuotes(text.AsSpan(), ','))
        {
            quoted = true;
            return false;
        }

        if (typeof(TChar) == typeof(byte))
        {
            return Ascii.FromUtf16(text, MemoryMarshal.Cast<TChar, byte>(destination), out _) == OperationStatus.Done;
        }

        text.AsSpan().CopyTo(MemoryMarshal.Cast<TChar, char>(destination));
        return true;
    }

    /// <summary>
    /// <see cref="TryCopyPlainText{TChar}"/> for text of 4 to 16 units: two blocks, one from each end and overlapping in
    /// the middle, cover it without a loop. <paramref name="destination"/> holds at least the text's length.
    /// </summary>
    private static bool TryCopyPlainBlocks<TChar>(string text, Span<TChar> destination, out bool quoted)
        where TChar : unmanaged
    {
        ref ushort source = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(text.AsSpan()));
        ref TChar target = ref MemoryMarshal.GetReference(destination);
        bool wide = text.Length >= Vector128<ushort>.Count;
        nuint last = (nuint)(text.Length - (wide ? Vector128<ushort>.Count : Vector64<ushort>.Count));
        // The two halves of shorter text go through one vector.
        Vector128<ushort> head = wide ? Vector128.LoadUnsafe(ref source) : Vector128.Create(Vector64.LoadUnsafe(ref source), Vector64.LoadUnsafe(ref source, last));
        Vector128<ushort> tail = wide ? Vector128.LoadUnsafe(ref source, last) : head;
        quoted = (IsSpecial(head) | IsSpecial(tail)) != Vector128<ushort>.Zero;
        if (quoted)
        {
            return false;
        }

        if (typeof(TChar) == typeof(byte))
        {
            if (((head | tail) & Vector128.Create((ushort)0xFF80)) != Vector128<ushort>.Zero)
            {
                return false;
            }

            ref byte bytes = ref Unsafe.As<TChar, byte>(ref target);
            Vector128<byte> narrow = Vector128.Narrow(head, tail);
            if (wide)
            {
                narrow.GetLower().StoreUnsafe(ref bytes);
                narrow.GetUpper().StoreUnsafe(ref bytes, last);
            }
            else
            {
                Unsafe.WriteUnaligned(ref bytes, narrow.AsUInt32().ToScalar());
                Unsafe.WriteUnaligned(ref Unsafe.Add(ref bytes, last), narrow.AsUInt32().GetElement(1));
            }

            return true;
        }

        ref ushort units = ref Unsafe.As<TChar, ushort>(ref target);
        if (wide)
        {
            head.StoreUnsafe(ref units);
            tail.StoreUnsafe(ref units, last);
        }
        else
        {
            head.GetLower().StoreUnsafe(ref units);
            head.GetUpper().StoreUnsafe(ref units, last);
        }

        return true;

        static Vector128<ushort> IsSpecial(Vector128<ushort> block) =>
            Vector128.Equals(block, Vector128.Create((ushort)',')) | Vector128.Equals(block, Vector128.Create((ushort)'"'))
            | Vector128.Equals(block, Vector128.Create((ushort)'\r')) | Vector128.Equals(block, Vector128.Create((ushort)'\n'));
    }

    internal const int ShortTextLength = 16;

    /// <summary>Bit c is set for the characters below 64 that make text after a comma need quotes.</summary>
    private const ulong CommaQuoteMask = (1UL << ',') | (1UL << '"') | (1UL << '\r') | (1UL << '\n');

    /// <summary>
    /// Writes text in UTF-8 under the default quoting rule. ASCII text is narrowed between its quotes; other text goes
    /// through the destination's own encoding, so invalid UTF-16 gets the replacement or the exception it gives.
    /// </summary>
    private static void AppendEscapedUtf8Text(RecordBuffer<byte> output, ReadOnlySpan<char> text, bool quoted, Encoding encoding)
    {
        ReadOnlySpan<char> rest = text;
        if (!quoted && !NeedsQuotes(rest, ','))
        {
            AppendEncoded(output, rest, encoding);
            return;
        }

        output.Write((byte)'"');
        char[]? rented = null;
        try
        {
            while (rest.Length > 0)
            {
                int length = Math.Min(rest.Length, QuotedChunkLength);
                // A surrogate pair is encoded together.
                if (length < rest.Length && char.IsHighSurrogate(rest[length - 1])) length--;
                ReadOnlySpan<char> chunk = rest[..length];
                if (Ascii.IsValid(chunk))
                {
                    output.Length += DoubleQuotes(chunk, output.GetSpan(length * 2));
                }
                else
                {
                    rented ??= ArrayPool<char>.Shared.Rent(QuotedChunkLength * 2);
                    AppendEncoded(output, rented.AsSpan(0, DoubleQuotes(chunk, rented.AsSpan())), encoding);
                }

                rest = rest[length..];
            }
        }
        finally
        {
            if (rented != null) ArrayPool<char>.Shared.Return(rented);
        }

        output.Write((byte)'"');
    }

    /// <summary>Quoted text is escaped this many units at a time, so one long field does not double the buffer it needs.</summary>
    private const int QuotedChunkLength = 4096;

    private static void AppendEncoded(RecordBuffer<byte> output, ReadOnlySpan<char> text, Encoding encoding)
    {
        Span<byte> destination = output.GetSpan(encoding.GetMaxByteCount(text.Length));
        output.Length += encoding.GetBytes(text, destination);
    }

    /// <summary>Field reads for <see cref="AppendInvariantRecord{TFields, TChar, TLayout}"/>; <see cref="IsNull"/> comes first for each field.</summary>
    internal interface IRecordFields
    {
        bool IsNull(int ordinal);
        string GetString(int ordinal);
        int GetInt32(int ordinal);
        long GetInt64(int ordinal);
        double GetDouble(int ordinal);
        decimal GetDecimal(int ordinal);
        bool GetBoolean(int ordinal);
        DateTime GetDateTime(int ordinal);
        DateTimeOffset GetDateTimeOffset(int ordinal);
    }

    /// <summary>Typed reads, after a null check.</summary>
    internal readonly struct TypedRecordFields(IDataRecord reader) : IRecordFields
    {
        public bool IsNull(int ordinal) => reader.IsDBNull(ordinal);
        public string GetString(int ordinal) => reader.GetString(ordinal);
        public int GetInt32(int ordinal) => reader.GetInt32(ordinal);
        public long GetInt64(int ordinal) => reader.GetInt64(ordinal);
        public double GetDouble(int ordinal) => reader.GetDouble(ordinal);
        public decimal GetDecimal(int ordinal) => reader.GetDecimal(ordinal);
        public bool GetBoolean(int ordinal) => reader.GetBoolean(ordinal);
        public DateTime GetDateTime(int ordinal) => reader.GetDateTime(ordinal);

        // IDataRecord has no typed read for offsets; the boxed value is what the per-field path writes.
        public DateTimeOffset GetDateTimeOffset(int ordinal) => (DateTimeOffset)reader.GetValue(ordinal);
    }

    /// <summary>
    /// One boxed read per field for a data table reader, which looks the row up on every call; a table column
    /// holds only its declared type or DBNull, and any other value fails the cast.
    /// </summary>
    internal struct BoxedRecordFields(IDataRecord reader) : IRecordFields
    {
        private object? _value;

        public bool IsNull(int ordinal) => (_value = reader.GetValue(ordinal)) is DBNull;
        public readonly string GetString(int ordinal) => (string)_value!;
        public readonly int GetInt32(int ordinal) => (int)_value!;
        public readonly long GetInt64(int ordinal) => (long)_value!;
        public readonly double GetDouble(int ordinal) => (double)_value!;
        public readonly decimal GetDecimal(int ordinal) => (decimal)_value!;
        public readonly bool GetBoolean(int ordinal) => (bool)_value!;
        public readonly DateTime GetDateTime(int ordinal) => (DateTime)_value!;
        public readonly DateTimeOffset GetDateTimeOffset(int ordinal) => (DateTimeOffset)_value!;
    }

    /// <summary>Room a field of <see cref="AppendInvariantRecord{TFields, TChar, TLayout}"/> may need: a delimiter and any invariant scalar.</summary>
    private const int InvariantFieldSpace = 66;

    /// <summary>The invariant text of a scalar, dates as their round-trip text, which never needs quotes after a comma.</summary>
    private static int FormatRuntimeScalar<T, TChar>(T value, Span<TChar> destination)
        where T : ISpanFormattable, IUtf8SpanFormattable
        where TChar : unmanaged
    {
        int written;
        bool formatted = IsRoundTripDate<T>()
            ? TryFormatRoundTripDate(value, destination, out written)
            : typeof(TChar) == typeof(byte)
            ? value.TryFormat(MemoryMarshal.Cast<TChar, byte>(destination), out written, default, CultureInfo.InvariantCulture)
            : value.TryFormat(MemoryMarshal.Cast<TChar, char>(destination), out written, default, CultureInfo.InvariantCulture);
        if (!formatted)
        {
            throw new NotSupportedException("The value does not fit the record buffer.");
        }

        return written;
    }
}
#endif
