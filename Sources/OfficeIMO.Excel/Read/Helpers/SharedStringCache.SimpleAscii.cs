using System.Buffers;
using System.Text;

namespace OfficeIMO.Excel {
    internal sealed partial class SharedStringCache {
#if NET8_0_OR_GREATER
        private const int SimpleAsciiScanChunkBytes = 16 * 1024;
        private static readonly SearchValues<byte> SimpleAsciiTextSpecialBytes = SearchValues.Create(
            new byte[] { 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15,
                16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31,
                0x7f, (byte)'<', (byte)'_', (byte)']' });
#endif

        /// <summary>
        /// Validates the complete plain ASCII SpreadsheetML shape before retaining text offsets.
        /// Markup, escaping, Unicode, or different attribute layouts use the full XML path.
        /// </summary>
        private bool TryIndexSimpleAsciiItems(OpenXmlPooledPartStream stream, out IndexedAsciiItems? items) {
            items = null;
            byte[] bytes = stream.BorrowBuffer(out int length);
            if (!TryReadSimpleAsciiHeader(bytes, length, out int position, out int declaredUniqueCount,
                    out int declaredCount, out int prefixStart, out int prefixLength)) {
                return false;
            }

            // Reject common full-XML cases before allocating any item strings.
            // A late Unicode value or entity otherwise discards the ASCII prefix
            // and allocates it again when the XML reader reparses the whole part.
#if NET8_0_OR_GREATER
            for (int index = position; index < length;) {
                _cancellationToken.ThrowIfCancellationRequested();
                int chunkLength = Math.Min(SimpleAsciiScanChunkBytes, length - index);
                ReadOnlySpan<byte> content = bytes.AsSpan(index, chunkLength);
                if (!Ascii.IsValid(content) || content.IndexOf((byte)'&') >= 0) return false;
                index += chunkLength;
            }
#else
            for (int index = position; index < length; index++) {
                if (bytes[index] >= 0x80 || bytes[index] == (byte)'&') return false;
            }
#endif

            var parsed = IndexedAsciiEntryPool.Rent(Math.Min(declaredUniqueCount,
                Math.Min(_maxSharedStringItems, length / 7)));
            bool transferred = false;
            byte[]? richText = null;
            int richLength = 0;
            RunMarkup runMarkup = default;
            try {
                long totalCharacters = 0;
                // Most items hold one plain text, whose markup around the text is the same in every item.
                ReadOnlySpan<byte> prefix = bytes.AsSpan(prefixStart, prefixLength);
                Span<byte> itemStart = stackalloc byte[Math.Min(prefixLength, MaximumPlainItemPrefix) * 2 + 7];
                Span<byte> itemEnd = stackalloc byte[Math.Min(prefixLength, MaximumPlainItemPrefix) * 2 + 9];
                bool matchPlainItems = prefixLength <= MaximumPlainItemPrefix;
                if (matchPlainItems) {
                    WriteQualifiedTags(itemStart, "<"u8, prefix, "si>"u8, "t>"u8);
                    WriteQualifiedTags(itemEnd, "</"u8, prefix, "t>"u8, "si>"u8);
                }
                while (true) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (matchPlainItems && bytes.AsSpan(position, length - position).StartsWith(itemStart)) {
                        EnsureCanAddSharedString(parsed.Count);
                        position += itemStart.Length;
                        if (!TryScanItemTextContent(bytes, length, ref position, preservesWhitespace: false,
                                out int plainStart, out int plainLength)
                            || !bytes.AsSpan(position, length - position).StartsWith(itemEnd)) return false;
                        position += itemEnd.Length;
                        ValidateSharedStringLength(plainLength, ref totalCharacters);
                        parsed.Add(new AsciiTextEntry(plainStart, plainLength));
                        continue;
                    }
                    if (ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "sst>")) break;
                    if (!ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "si>")) return false;
                    EnsureCanAddSharedString(parsed.Count);
                    AsciiTextEntry entry;
                    if (ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "t")) {
                        if (!TryScanItemText(bytes, length, ref position, prefixStart, prefixLength, out int textStart, out int textLength)) {
                            return false;
                        }
                        entry = new AsciiTextEntry(textStart, textLength);
                    } else if (!TryScanRichItemRuns(bytes, length, ref position, prefixStart, prefixLength, ref richText, ref richLength,
                                   ref runMarkup, out entry)) {
                        return false;
                    }
                    if (!ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "si>")) return false;

                    ValidateSharedStringLength(entry.Length, ref totalCharacters);
                    parsed.Add(entry);
                }

                SkipWhitespace(bytes, length, ref position);
                if (position != length) {
                    return false;
                }

                _cancellationToken.ThrowIfCancellationRequested();
                items = new IndexedAsciiItems(stream, bytes, parsed, richText,
                    keepText: parsed.Count < MinimumSingleUseItems || declaredCount == 0 || declaredCount - parsed.Count > parsed.Count / 4);
                transferred = true;
                return true;
            } finally {
                if (!transferred) {
                    IndexedAsciiEntryPool.Return(parsed, retain: false);
                    if (richText != null) ArrayPool<byte>.Shared.Return(richText);
                }
            }
        }

        // A table of at least this many items is decoded on each use when its declared count shows few repeated strings.
        private const int MinimumSingleUseItems = 4096;

        // Longer prefixes are read item by item without the combined markup.
        private const int MaximumPlainItemPrefix = 16;

        private static void WriteQualifiedTags(Span<byte> target, ReadOnlySpan<byte> lead, ReadOnlySpan<byte> prefix,
            ReadOnlySpan<byte> first, ReadOnlySpan<byte> second) {
            int length = 0;
            Append(target, ref length, lead);
            Append(target, ref length, prefix);
            Append(target, ref length, first);
            Append(target, ref length, lead);
            Append(target, ref length, prefix);
            Append(target, ref length, second);

            static void Append(Span<byte> target, ref int length, ReadOnlySpan<byte> value) {
                value.CopyTo(target.Slice(length));
                length += value.Length;
            }
        }

        /// <summary>
        /// Reads the rest of a <c>t</c> element whose start tag name has been consumed: the plain or
        /// whitespace-preserving start tag, ordinary ASCII text and the end tag.
        /// </summary>
        private bool TryScanItemText(byte[] bytes, int length, ref int position, int prefixStart, int prefixLength,
            out int textStart, out int textLength) {
            textStart = textLength = 0;
            bool preservesWhitespace = false;
            if (!Consume(bytes, length, ref position, ">")) {
                if (!Consume(bytes, length, ref position, " xml:space=\"preserve\">")) return false;
                preservesWhitespace = true;
            }

            return TryScanItemTextContent(bytes, length, ref position, preservesWhitespace, out textStart, out textLength)
                && ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "t>");
        }

        /// <summary>Reads ordinary ASCII text up to the next tag.</summary>
        private bool TryScanItemTextContent(byte[] bytes, int length, ref int position, bool preservesWhitespace,
            out int textStart, out int textLength) {
            textLength = 0;
            textStart = position;
#if NET8_0_OR_GREATER
            if (!TryScanSimpleAsciiText(bytes, length, ref position, preservesWhitespace, out bool onlyWhitespace)) {
                return false;
            }
#else
            while (position < length && bytes[position] != (byte)'<') {
                if ((position & 16383) == 0) _cancellationToken.ThrowIfCancellationRequested();
                byte value = bytes[position];
                if (value < 0x20 || value > 0x7E || value == (byte)'&'
                    || value == (byte)']' && position + 2 < length
                        && bytes[position + 1] == (byte)']'
                        && bytes[position + 2] == (byte)'>') {
                    return false;
                }
                // Leave SpreadsheetML escaped text to the full XML loader.
                if (value == (byte)'_' && position + 1 < length
                    && bytes[position + 1] is (byte)'x' or (byte)'X') return false;
                position++;
            }
#endif

            textLength = position - textStart;
            if (!preservesWhitespace && textLength > 0) {
#if !NET8_0_OR_GREATER
                bool onlyWhitespace = true;
                for (int index = textStart; index < position; index++) {
                    if (bytes[index] != (byte)' ') {
                        onlyWhitespace = false;
                        break;
                    }
                }
#endif
                if (onlyWhitespace) return false;
            }
            return true;
        }

        /// <summary>
        /// Reads the formatted runs of a rich-text item: one or more <c>r</c> elements, each with an optional
        /// <c>rPr</c> of empty property elements and one <c>t</c>. The item's text is the runs' text joined;
        /// a single run keeps pointing into the part, and several are copied together into <paramref name="richText"/>.
        /// Phonetic runs and other shapes return false so the full XML loader reads them.
        /// Runs mostly repeat a few formats, so markup accepted between a run's start and its text is kept in
        /// <paramref name="runMarkup"/> and skipped by a comparison when it comes again.
        /// </summary>
        private bool TryScanRichItemRuns(byte[] bytes, int length, ref int position, int prefixStart, int prefixLength,
            ref byte[]? richText, ref int richLength, ref RunMarkup runMarkup, out AsciiTextEntry entry) {
            entry = default;
            int firstStart = -1;
            int itemLength = 0;
            int copiedStart = -1;
            while (true) {
                int markupStart = position;
                if (!runMarkup.TryConsume(bytes, length, ref position)) {
                    if (!ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "r>")) break;
                    if (ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "rPr>")) {
                        while (!ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "rPr>")) {
                            if (!TrySkipEmptyPropertyElement(bytes, length, ref position, prefixStart, prefixLength)) return false;
                        }
                    }
                    if (!ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "t")) return false;
                    runMarkup.Add(markupStart, position - markupStart);
                }
                if (!TryScanItemText(bytes, length, ref position, prefixStart, prefixLength, out int textStart, out int textLength)
                    || !ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "r>")) {
                    return false;
                }
                // Stop at the item limit before copying more runs, as the XML reader does.
                EnsureItemCharacterBudget(itemLength, textLength, _maxSharedStringItemCharacters);
                if (firstStart < 0) {
                    firstStart = textStart;
                } else {
                    if (copiedStart < 0) {
                        copiedStart = richLength;
                        AppendRichText(ref richText, ref richLength, bytes, firstStart, itemLength);
                    }
                    AppendRichText(ref richText, ref richLength, bytes, textStart, textLength);
                }
                itemLength += textLength;
            }
            if (firstStart < 0) return false;
            entry = copiedStart < 0 ? new AsciiTextEntry(firstStart, itemLength) : new AsciiTextEntry(~copiedStart, itemLength);
            return true;
        }

        /// <summary>The start markup of the last few run formats, as ranges of the part's bytes.</summary>
        private struct RunMarkup {
            private const int Capacity = 8;
            private (int Start, int Length)[]? _known;
            private int _added;

            internal readonly bool TryConsume(byte[] bytes, int length, ref int position) {
                int count = Math.Min(_added, Capacity);
                for (int index = 0; index < count; index++) {
                    if (ConsumeBytes(bytes, length, ref position, _known![index].Start, _known[index].Length)) return true;
                }
                return false;
            }

            internal void Add(int start, int length) => (_known ??= new (int, int)[Capacity])[_added++ % Capacity] = (start, length);
        }

        private static void AppendRichText(ref byte[]? richText, ref int richLength, byte[] source, int start, int count) {
            if (richText == null || count > richText.Length - richLength) {
                byte[] larger = ArrayPool<byte>.Shared.Rent(Math.Max(4096, checked(Math.Max(richText?.Length ?? 0, richLength + count) * 2)));
                if (richText != null) {
                    Buffer.BlockCopy(richText, 0, larger, 0, richLength);
                    ArrayPool<byte>.Shared.Return(richText);
                }
                richText = larger;
            }
            Buffer.BlockCopy(source, start, richText, richLength, count);
            richLength += count;
        }

        /// <summary>
        /// Skips one empty run-property element such as <c>&lt;x:sz val="11" /&gt;</c>, attribute by attribute.
        /// Attributes must be separated by whitespace and named once, as XML requires; any other layout returns false.
        /// </summary>
        private static bool TrySkipEmptyPropertyElement(byte[] bytes, int length, ref int position, int prefixStart, int prefixLength) {
            if (!Consume(bytes, length, ref position, "<") || !ConsumeBytes(bytes, length, ref position, prefixStart, prefixLength)
                || position >= length || !IsAsciiNameStart(bytes[position])) return false;
            while (position < length && IsAsciiNameCharacter(bytes[position])) position++;
            int firstName = -1, firstNameLength = 0;
            bool hasSecondName = false;
            while (true) {
                int beforeWhitespace = position;
                SkipWhitespace(bytes, length, ref position);
                if (Consume(bytes, length, ref position, "/>")) return true;
                if (position == beforeWhitespace || position >= length || !IsAsciiNameStart(bytes[position])) return false;
                int nameStart = position;
                // Run-property attributes have no prefix; a prefixed name needs its declaration checked by the XML reader.
                while (position < length && IsAsciiNameCharacter(bytes[position])) position++;
                int nameLength = position - nameStart;
                // Run properties carry at most two attributes; more, or a repeated name, goes to the XML reader.
                if (hasSecondName) return false;
                if (firstName < 0) {
                    firstName = nameStart;
                    firstNameLength = nameLength;
                } else if (nameLength == firstNameLength
                    && bytes.AsSpan(nameStart, nameLength).SequenceEqual(bytes.AsSpan(firstName, firstNameLength))) {
                    return false;
                } else {
                    hasSecondName = true;
                }
                if (!Consume(bytes, length, ref position, "=") || position >= length) return false;
                byte quote = bytes[position];
                if (quote is not ((byte)'"' or (byte)'\'')) return false;
                int close = Array.IndexOf(bytes, quote, position + 1, length - position - 1);
                if (close < 0) return false;
                // Printable ASCII only: markup and control characters in a value are left to the XML reader.
                for (int index = position + 1; index < close; index++) {
                    if (bytes[index] is < 0x20 or > 0x7E or (byte)'<') return false;
                }
                position = close + 1;
            }
        }

#if NET8_0_OR_GREATER
        /// <summary>Skips ordinary text in bounded chunks without changing the scanner's XML fallback rules.</summary>
        private bool TryScanSimpleAsciiText(
            byte[] bytes,
            int length,
            ref int position,
            bool preservesWhitespace,
            out bool onlyWhitespace) {
            // Text that does not begin with a space needs no further look for one.
            onlyWhitespace = position >= length || bytes[position] is (byte)' ' or (byte)'<';
            int chunkEnd = position + Math.Min(SimpleAsciiScanChunkBytes, length - position);
            while (position < length) {
                if (position == chunkEnd) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    chunkEnd = position + Math.Min(SimpleAsciiScanChunkBytes, length - position);
                }
                ReadOnlySpan<byte> chunk = bytes.AsSpan(position, chunkEnd - position);
                int special = chunk.IndexOfAny(SimpleAsciiTextSpecialBytes);
                int textLength = special < 0 ? chunk.Length : special;
                if (!preservesWhitespace && onlyWhitespace
                    && chunk.Slice(0, textLength).IndexOfAnyExcept((byte)' ') >= 0) {
                    onlyWhitespace = false;
                }
                position += textLength;
                if (special < 0) continue;

                byte value = bytes[position];
                if (value == (byte)'<') return true;
                if (value == (byte)'_') {
                    if (position + 1 < length && bytes[position + 1] is (byte)'x' or (byte)'X') return false;
                } else if (value == (byte)']') {
                    if (position + 2 < length && bytes[position + 1] == (byte)']' && bytes[position + 2] == (byte)'>') return false;
                } else {
                    return false;
                }

                onlyWhitespace = false;
                position++;
            }
            return true;
        }
#endif

        /// <summary>Limits large-part buffering to the simple table header handled by this scanner.</summary>
        internal static bool CanIndexSimpleAsciiPrefix(byte[] bytes, int length) =>
            TryReadSimpleAsciiHeader(bytes, length, out _, out _, out _, out _, out _);

        /// <summary>
        /// Accepts the declarations Excel and OfficeIMO write: an unprefixed table bound by
        /// the default namespace, or one prefix bound on the root and used by every element.
        /// </summary>
        private static bool TryReadSimpleAsciiHeader(
            byte[] bytes,
            int length,
            out int position,
            out int declaredUniqueCount,
            out int declaredCount,
            out int prefixStart,
            out int prefixLength) {
            position = 0;
            declaredUniqueCount = declaredCount = 0;
            prefixStart = prefixLength = 0;
            if (!Consume(bytes, length, ref position, "<?xml version=\"1.0\" encoding=\"")
                || !ConsumeIgnoreCase(bytes, length, ref position, "utf-8")
                || !Consume(bytes, length, ref position, "\"")) return false;
            Consume(bytes, length, ref position, " standalone=\"yes\"");
            if (!Consume(bytes, length, ref position, "?>")) return false;
            SkipWhitespace(bytes, length, ref position);
            if (!Consume(bytes, length, ref position, "<")) return false;

            if (!Consume(bytes, length, ref position, "sst ")) {
                prefixStart = position;
                if (position >= length || !IsAsciiNameStart(bytes[position])) return false;
                while (position < length && IsAsciiNameCharacter(bytes[position])) position++;
                if (!Consume(bytes, length, ref position, ":")) return false;
                prefixLength = position - prefixStart;
                if (!Consume(bytes, length, ref position, "sst xmlns:")
                    || !ConsumeBytes(bytes, length, ref position, prefixStart, prefixLength - 1)
                    || !Consume(bytes, length, ref position, "=\"")) return false;
            } else if (!Consume(bytes, length, ref position, "xmlns=\"")) {
                return false;
            }

            if (!Consume(bytes, length, ref position, "http://schemas.openxmlformats.org/spreadsheetml/2006/main\"")) return false;
            if (Consume(bytes, length, ref position, " count=\"")
                && (!ReadUnsignedDecimal(bytes, length, ref position, out declaredCount) || !Consume(bytes, length, ref position, "\""))) return false;
            if (Consume(bytes, length, ref position, " uniqueCount=\"")
                && (!ReadUnsignedDecimal(bytes, length, ref position, out declaredUniqueCount) || !Consume(bytes, length, ref position, "\""))) return false;
            if (!Consume(bytes, length, ref position, ">")) return false;
            if (declaredUniqueCount == 0) declaredUniqueCount = CountItemTags(bytes, length, position, prefixStart, prefixLength);
            return true;
        }

        /// <summary>
        /// Sizes the index of a table without a uniqueCount, so it is neither grown nor oversized.
        /// A miscount only changes the initial capacity; the scan still validates every item.
        /// </summary>
        private static int CountItemTags(byte[] bytes, int length, int position, int prefixStart, int prefixLength) {
            Span<byte> tag = stackalloc byte[prefixLength + 4];
            tag[0] = (byte)'<';
            bytes.AsSpan(prefixStart, prefixLength).CopyTo(tag.Slice(1));
            tag[prefixLength + 1] = (byte)'s';
            tag[prefixLength + 2] = (byte)'i';
            tag[prefixLength + 3] = (byte)'>';
            ReadOnlySpan<byte> remaining = bytes.AsSpan(position, length - position);
            int count = 0;
            for (int found; (found = remaining.IndexOf(tag)) >= 0; remaining = remaining.Slice(found + tag.Length)) {
                count++;
            }
            return count;
        }

        private static bool ConsumeQualified(byte[] bytes, int length, ref int position, string lead, int prefixStart, int prefixLength, string localName) {
            int start = position;
            if (Consume(bytes, length, ref position, lead)
                && ConsumeBytes(bytes, length, ref position, prefixStart, prefixLength)
                && Consume(bytes, length, ref position, localName)) return true;
            position = start;
            return false;
        }

        private static bool ConsumeBytes(byte[] bytes, int length, ref int position, int start, int count) {
            if (count > length - position || !bytes.AsSpan(position, count).SequenceEqual(bytes.AsSpan(start, count))) return false;
            position += count;
            return true;
        }

        private static bool ConsumeIgnoreCase(byte[] bytes, int length, ref int position, string value) {
            if (value.Length > length - position) return false;
            for (int index = 0; index < value.Length; index++) {
                int current = bytes[position + index];
                if (current is >= 'A' and <= 'Z') current += 'a' - 'A';
                if (current != value[index]) return false;
            }
            position += value.Length;
            return true;
        }

        private static bool IsAsciiNameStart(byte value) =>
            value is >= (byte)'A' and <= (byte)'Z' or >= (byte)'a' and <= (byte)'z' or (byte)'_';

        private static bool IsAsciiNameCharacter(byte value) =>
            IsAsciiNameStart(value) || value is >= (byte)'0' and <= (byte)'9' or (byte)'.' or (byte)'-';

        private static bool Consume(byte[] bytes, int length, ref int position, string value) {
            if (value.Length > length - position) return false;
#if NET8_0_OR_GREATER
            if (!Ascii.Equals(bytes.AsSpan(position, value.Length), value.AsSpan())) return false;
#else
            for (int index = 0; index < value.Length; index++) {
                if (bytes[position + index] != (byte)value[index]) return false;
            }
#endif
            position += value.Length;
            return true;
        }

        private static bool ReadUnsignedDecimal(byte[] bytes, int length, ref int position, out int value) {
            value = 0;
            int start = position;
            while (position < length && bytes[position] >= (byte)'0' && bytes[position] <= (byte)'9') {
                int digit = bytes[position++] - (byte)'0';
                if (value > (int.MaxValue - digit) / 10) return false;
                value = value * 10 + digit;
            }
            return position > start;
        }

        private static void SkipWhitespace(byte[] bytes, int length, ref int position) {
            while (position < length && bytes[position] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') {
                position++;
            }
        }
    }
}
