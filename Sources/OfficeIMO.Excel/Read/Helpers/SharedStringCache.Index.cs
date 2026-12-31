using System.Buffers;
using System.Text;

namespace OfficeIMO.Excel {
    internal sealed partial class SharedStringCache {
        private const int ScanChunkBytes = 16 * 1024;
#if NET8_0_OR_GREATER
        private static readonly SearchValues<byte> TextSpecialBytes = SearchValues.Create(
            new byte[] { 0, 1, 2, 3, 4, 5, 6, 7, 8, 11, 12, 13, 14, 15,
                16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31,
                (byte)'<', (byte)'&', (byte)'_', (byte)']' });
#endif

        /// <summary>
        /// Validates the complete table in the layout producers write before retaining text offsets.
        /// Other markup, invalid characters and exceeded limits return false, so the XML reader decides and reports them.
        /// </summary>
        private bool TryIndexItems(OpenXmlPooledPartStream stream, OverlappedScan? overlapped, out IndexedItems? items) {
            items = null;
            byte[] bytes = stream.BorrowBuffer(out int length);
            if (overlapped?.Holds(bytes) == true) return overlapped.TryFinish(stream, length, out items);
            if (!TryReadTableHeader(bytes, length, out TableHeader header)) return false;
            if (header.UniqueCount == 0) header.UniqueCount = CountItemTags(bytes, length, header);

            var scan = new TableScan(header.Position, length, isLast: true);
            try {
                if (!TryScan(bytes, header, scan, Math.Min(header.UniqueCount, Math.Min(_maxSharedStringItems, length / 7)))) return false;
                items = CreateIndexedItems(stream, bytes, header, new[] { scan });
                return items != null;
            } finally {
                scan.Return();
            }
        }

        /// <summary>One range of the table's items and what a scan found there.</summary>
        private sealed class TableScan {
            internal TableScan(int start, int end, bool isLast) {
                Start = start;
                End = end;
                IsLast = isLast;
            }

            internal int Start { get; }
            /// <summary>Exclusive. The range ends after an item, or after the table when it is the last one.</summary>
            internal int End { get; }
            internal bool IsLast { get; }
            internal TextEntry[] Entries = Array.Empty<TextEntry>();
            internal int Count;
            internal ComposedText Composed;
            internal long TotalBytes;
            internal bool Ascii;

            internal void Return() {
                if (Entries.Length != 0) ArrayPool<TextEntry>.Shared.Return(Entries);
                Entries = Array.Empty<TextEntry>();
                Composed.Return();
            }
        }

        /// <summary>
        /// Joins the ranges, in order, into the index that owns the part's bytes. Returns null when they exceed a limit
        /// together, which the XML reader reports.
        /// </summary>
        private IndexedItems? CreateIndexedItems(OpenXmlPooledPartStream stream, byte[] bytes, TableHeader header, IReadOnlyList<TableScan> scans) {
            long count = 0, totalBytes = 0;
            bool ascii = true;
            foreach (TableScan scan in scans) {
                count += scan.Count;
                totalBytes += scan.TotalBytes;
                ascii &= scan.Ascii;
            }
            if (count > _maxSharedStringItems || totalBytes > _maxSharedStringCharacters) return null;

            _cancellationToken.ThrowIfCancellationRequested();
            List<TextEntry> parsed = IndexEntryPool.Rent((int)count);
            var composed = default(ComposedText);
            foreach (TableScan scan in scans) {
                // Empty rich text refers to the composed text without adding to it, so a buffer counts even when nothing was written.
                if (scan.Composed.Bytes != null) {
                    int offset = composed.Length;
                    if (composed.Bytes == null) {
                        composed = scan.Composed;
                        scan.Composed = default;
                    } else {
                        composed.Append(scan.Composed.Bytes!, 0, scan.Composed.Length);
                        for (int index = 0; index < scan.Count; index++) {
                            TextEntry entry = scan.Entries[index];
                            if (entry.Offset < 0) scan.Entries[index] = new TextEntry(~(~entry.Offset + offset), entry.Length);
                        }
                    }
                }
                parsed.AddRange(new ArraySegment<TextEntry>(scan.Entries, 0, scan.Count));
            }
            return new IndexedItems(stream, bytes, parsed, composed.Bytes, ascii,
                keepText: count < MinimumSingleUseItems || header.Count == 0 || header.Count - count > count / 4);
        }

        /// <summary>Validates and indexes one range. False leaves the whole table to the XML reader.</summary>
        private bool TryScan(byte[] bytes, TableHeader header, TableScan scan, int capacity) {
            int prefixStart = header.PrefixStart, prefixLength = header.PrefixLength;
            if (!HasValidUtf8Text(bytes, scan.Start, scan.End, out scan.Ascii)) return false;
            scan.Entries = ArrayPool<TextEntry>.Shared.Rent(Math.Max(capacity, 16));
            // Most items hold one plain text, whose markup around the text is the same in every item.
            ReadOnlySpan<byte> prefix = bytes.AsSpan(prefixStart, prefixLength);
            Span<byte> itemStart = stackalloc byte[Math.Min(prefixLength, MaximumPlainItemPrefix) * 2 + 7];
            Span<byte> itemEnd = stackalloc byte[Math.Min(prefixLength, MaximumPlainItemPrefix) * 2 + 9];
            bool matchPlainItems = prefixLength <= MaximumPlainItemPrefix;
            if (matchPlainItems) {
                WriteQualifiedTags(itemStart, "<"u8, prefix, "si>"u8, "t>"u8);
                WriteQualifiedTags(itemEnd, "</"u8, prefix, "t>"u8, "si>"u8);
            }
            return TryScanItems(bytes, header, scan, matchPlainItems, itemStart, itemEnd);
        }

        // Apart from the stack buffers above: together they would make the JIT optimize the method on first use.
        private bool TryScanItems(byte[] bytes, TableHeader header, TableScan scan, bool matchPlainItems,
            ReadOnlySpan<byte> itemStart, ReadOnlySpan<byte> itemEnd) {
            int position = scan.Start, length = scan.End;
            int prefixStart = header.PrefixStart, prefixLength = header.PrefixLength;
            RunMarkup runMarkup = default;
            while (scan.IsLast || position < length) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (matchPlainItems && bytes.AsSpan(position, length - position).StartsWith(itemStart)) {
                    int itemPosition = position;
                    position += itemStart.Length;
                    if (!TryScanText(bytes, length, ref position, preservesWhitespace: false, out ScannedText plain)) return false;
                    if (bytes.AsSpan(position, length - position).StartsWith(itemEnd)) {
                        position += itemEnd.Length;
                        if (!TryCreateEntry(bytes, plain, ref scan.Composed, out TextEntry plainEntry)
                            || !TryAddItem(scan, plainEntry)) return false;
                        continue;
                    }
                    // Something follows the text, such as phonetic properties.
                    position = itemPosition;
                }
                if (scan.IsLast && ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "sst>")) {
                    SkipWhitespace(bytes, length, ref position);
                    return position == length;
                }
                if (!ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "si>")) return false;
                TextEntry entry;
                if (ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "t")) {
                    if (!TryScanItemText(bytes, length, ref position, prefixStart, prefixLength, out ScannedText text)
                        || !TryCreateEntry(bytes, text, ref scan.Composed, out entry)) {
                        return false;
                    }
                } else if (!TryScanRichItemRuns(bytes, length, ref position, prefixStart, prefixLength, ref scan.Composed,
                               ref runMarkup, out entry)) {
                    return false;
                }
                while (!ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "si>")) {
                    if (!TrySkipPhonetics(bytes, length, ref position, prefixStart, prefixLength)) return false;
                }
                if (!TryAddItem(scan, entry)) return false;
            }
            return true;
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

        /// <summary>Counts bytes, which are never fewer than the characters, so an exceeded limit is left to the XML reader.</summary>
        private bool TryAddItem(TableScan scan, TextEntry entry) {
            scan.TotalBytes += entry.Length;
            if (scan.Count >= _maxSharedStringItems || entry.Length > _maxSharedStringItemCharacters
                || scan.TotalBytes > _maxSharedStringCharacters) return false;
            if (scan.Count == scan.Entries.Length) {
                TextEntry[] larger = ArrayPool<TextEntry>.Shared.Rent(scan.Count * 2);
                Array.Copy(scan.Entries, larger, scan.Count);
                ArrayPool<TextEntry>.Shared.Return(scan.Entries);
                scan.Entries = larger;
            }
            scan.Entries[scan.Count++] = entry;
            return true;
        }

        /// <summary>Whether everything after the header is valid UTF-8 without the two characters XML forbids there.</summary>
        private bool HasValidUtf8Text(byte[] bytes, int position, int length, out bool ascii) {
            ascii = true;
            while (position < length) {
                _cancellationToken.ThrowIfCancellationRequested();
                int end = position + Math.Min(ScanChunkBytes, length - position);
                // Keep a character whole; a run of continuation bytes longer than one character is invalid.
                for (int extra = 0; end < length && (bytes[end] & 0xC0) == 0x80; end++) {
                    if (++extra > 3) return false;
                }
                ReadOnlySpan<byte> chunk = bytes.AsSpan(position, end - position);
                if (!IsAscii(chunk)) {
                    ascii = false;
                    if (!IsValidUtf8(bytes, position, end - position)
                        || chunk.IndexOf(new byte[] { 0xEF, 0xBF, 0xBE }) >= 0 || chunk.IndexOf(new byte[] { 0xEF, 0xBF, 0xBF }) >= 0) return false;
                }
                position = end;
            }
            return true;
        }

        private static bool IsAscii(ReadOnlySpan<byte> bytes) {
#if NET8_0_OR_GREATER
            return Ascii.IsValid(bytes);
#else
            foreach (byte value in bytes) {
                if (value >= 0x80) return false;
            }
            return true;
#endif
        }

        private static bool IsValidUtf8(byte[] bytes, int start, int count) {
#if NET8_0_OR_GREATER
            return System.Text.Unicode.Utf8.IsValid(bytes.AsSpan(start, count));
#else
            try {
                _ = StrictUtf8.GetCharCount(bytes, start, count);
                return true;
            } catch (DecoderFallbackException) {
                return false;
            }
#endif
        }

        /// <summary>A text element's content as written. Escaped text still holds references, line ends or <c>_xHHHH_</c> to decode.</summary>
        private readonly struct ScannedText {
            internal ScannedText(int start, int length, bool escaped, bool preservesWhitespace) {
                Start = start;
                Length = length;
                Escaped = escaped;
                PreservesWhitespace = preservesWhitespace;
            }

            internal int Start { get; }
            internal int Length { get; }
            internal bool Escaped { get; }
            internal bool PreservesWhitespace { get; }
        }

        private static bool TryCreateEntry(byte[] bytes, ScannedText text, ref ComposedText composed, out TextEntry entry) {
            if (!text.Escaped) {
                entry = new TextEntry(text.Start, text.Length);
                return true;
            }
            int start = composed.Length;
            bool decoded = composed.TryAppendDecoded(bytes, text);
            entry = new TextEntry(~start, composed.Length - start);
            return decoded;
        }

        /// <summary>
        /// Reads the rest of a <c>t</c> element whose start tag name has been consumed: the empty, plain or
        /// whitespace-preserving start tag, the text and the end tag.
        /// </summary>
        private bool TryScanItemText(byte[] bytes, int length, ref int position, int prefixStart, int prefixLength, out ScannedText text) {
            text = default;
            if (Consume(bytes, length, ref position, "/>")) return true;
            bool preservesWhitespace = false;
            if (!Consume(bytes, length, ref position, ">")) {
                if (!Consume(bytes, length, ref position, " xml:space=\"preserve\">")) return false;
                preservesWhitespace = true;
            }

            return TryScanText(bytes, length, ref position, preservesWhitespace, out text)
                && ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "t>");
        }

        /// <summary>
        /// Reads text up to the next tag. Text of only whitespace that isn't marked as preserved is left to the
        /// XML reader, which drops it or keeps it depending on the caller.
        /// </summary>
        private bool TryScanText(byte[] bytes, int length, ref int position, bool preservesWhitespace, out ScannedText text) {
            text = default;
            int start = position;
            bool escaped = false;
            while (true) {
#if NET8_0_OR_GREATER
                int special = bytes.AsSpan(position, Math.Min(ScanChunkBytes, length - position)).IndexOfAny(TextSpecialBytes);
                if (special < 0) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    position += Math.Min(ScanChunkBytes, length - position);
                    if (position >= length) return false;
                    continue;
                }
                position += special;
#else
                while (position < length && !IsTextSpecialByte(bytes[position])) {
                    if ((position++ & (ScanChunkBytes - 1)) == 0) _cancellationToken.ThrowIfCancellationRequested();
                }
                if (position >= length) return false;
#endif
                byte value = bytes[position];
                if (value == (byte)'<') break;
                if (value is (byte)'&' or (byte)'\r') {
                    escaped = true;
                } else if (value == (byte)'_') {
                    escaped |= position + 1 < length && bytes[position + 1] == (byte)'x';
                } else if (value != (byte)']' || position + 2 < length && bytes[position + 1] == (byte)']' && bytes[position + 2] == (byte)'>') {
                    return false;
                }
                position++;
            }

            text = new ScannedText(start, position - start, escaped, preservesWhitespace);
            return preservesWhitespace || position == start || !IsWhitespace(bytes.AsSpan(start, position - start));
        }

#if !NET8_0_OR_GREATER
        private static readonly UTF8Encoding StrictUtf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);

        private static bool IsTextSpecialByte(byte value) => value < 0x20
            ? value is not ((byte)'\t' or (byte)'\n')
            : value is (byte)'<' or (byte)'&' or (byte)'_' or (byte)']';
#endif

        private static bool IsWhitespace(ReadOnlySpan<byte> text) {
            foreach (byte value in text) {
                if (value is not ((byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')) return false;
            }
            return true;
        }

        /// <summary>
        /// Reads the formatted runs of a rich-text item: one or more <c>r</c> elements, each with an optional
        /// <c>rPr</c> of empty property elements and one <c>t</c>. The item's text is the runs' text joined;
        /// a single run keeps pointing into the part, and several are copied together into <paramref name="composed"/>.
        /// Other shapes return false so the full XML loader reads them.
        /// Runs mostly repeat a few formats, so markup accepted between a run's start and its text is kept in
        /// <paramref name="runMarkup"/> and skipped by a comparison when it comes again.
        /// </summary>
        private bool TryScanRichItemRuns(byte[] bytes, int length, ref int position, int prefixStart, int prefixLength,
            ref ComposedText composed, ref RunMarkup runMarkup, out TextEntry entry) {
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
                if (!TryScanItemText(bytes, length, ref position, prefixStart, prefixLength, out ScannedText text)
                    || !ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "r>")) {
                    return false;
                }
                if (firstStart < 0 && !text.Escaped) {
                    firstStart = text.Start;
                    itemLength = text.Length;
                } else {
                    if (copiedStart < 0) {
                        copiedStart = composed.Length;
                        if (firstStart >= 0) composed.Append(bytes, firstStart, itemLength);
                        firstStart = text.Start;
                    }
                    if (!text.Escaped) composed.Append(bytes, text.Start, text.Length);
                    else if (!composed.TryAppendDecoded(bytes, text)) return false;
                    itemLength = composed.Length - copiedStart;
                }
                // Stop at the item limit before copying more runs, as the XML reader does.
                if (itemLength > _maxSharedStringItemCharacters) return false;
            }
            if (firstStart < 0) return false;
            entry = copiedStart < 0 ? new TextEntry(firstStart, itemLength) : new TextEntry(~copiedStart, itemLength);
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

        /// <summary>Text built from several runs or decoded from escapes, collected in one rented buffer.</summary>
        private struct ComposedText {
            internal byte[]? Bytes { get; private set; }
            internal int Length { get; private set; }

            internal void Append(byte[] source, int start, int count) {
                Reserve(count);
                Buffer.BlockCopy(source, start, Bytes!, Length, count);
                Length += count;
            }

            /// <summary>
            /// Appends the text with its predefined and numeric references resolved, its line ends normalized and its
            /// <c>_xHHHH_</c> escapes decoded. Anything the XML reader would reject or treat differently returns false.
            /// </summary>
            internal bool TryAppendDecoded(byte[] source, ScannedText text) {
                // Every escape is longer than the character it stands for.
                Reserve(text.Length);
                ReadOnlySpan<byte> input = source.AsSpan(text.Start, text.Length);
                Span<byte> output = Bytes.AsSpan(Length, text.Length);
                int written = 0;
                while (true) {
                    int next = input.IndexOfAny((byte)'&', (byte)'\r');
                    int plain = next < 0 ? input.Length : next;
                    input.Slice(0, plain).CopyTo(output.Slice(written));
                    written += plain;
                    if (next < 0) break;
                    input = input.Slice(next);
                    if (input[0] == (byte)'\r') {
                        output[written++] = (byte)'\n';
                        input = input.Slice(input.Length > 1 && input[1] == (byte)'\n' ? 2 : 1);
                    } else {
                        if (!TryReadReference(input, out int character, out int consumed)) return false;
                        written += WriteUtf8(character, output.Slice(written));
                        input = input.Slice(consumed);
                    }
                }

                output = output.Slice(0, written);
                if (!text.PreservesWhitespace && IsWhitespace(output)) return false;
                if (Utilities.ExcelSanitizer.HasXStringEscape(output)) {
                    string value = Utilities.ExcelSanitizer.DecodeXString(Encoding.UTF8.GetString(Bytes!, Length, written));
                    if (!IsWellFormed(value)) return false;
                    written = Encoding.UTF8.GetBytes(value, 0, value.Length, Bytes!, Length);
                }
                Length += written;
                return true;
            }

            internal void Return() {
                if (Bytes != null) ArrayPool<byte>.Shared.Return(Bytes);
                Bytes = null;
            }

            private void Reserve(int count) {
                if (Bytes != null && count <= Bytes.Length - Length) return;
                byte[] larger = ArrayPool<byte>.Shared.Rent(Math.Max(4096, checked(Math.Max(Bytes?.Length ?? 0, Length + count) * 2)));
                if (Bytes != null) {
                    Buffer.BlockCopy(Bytes, 0, larger, 0, Length);
                    ArrayPool<byte>.Shared.Return(Bytes);
                }
                Bytes = larger;
            }
        }

        // UTF-8 can't hold half of a surrogate pair, which an escape may still name.
        private static bool IsWellFormed(string value) {
            for (int index = 0; index < value.Length; index++) {
                if (!char.IsSurrogate(value[index])) continue;
                if (index + 1 >= value.Length || !char.IsSurrogatePair(value[index], value[index + 1])) return false;
                index++;
            }
            return true;
        }

        /// <summary>Reads one of the five predefined entities or a numeric reference to a character XML allows.</summary>
        private static bool TryReadReference(ReadOnlySpan<byte> text, out int character, out int consumed) {
            character = consumed = 0;
            if (text.StartsWith("&amp;"u8)) { character = '&'; consumed = 5; return true; }
            if (text.StartsWith("&lt;"u8)) { character = '<'; consumed = 4; return true; }
            if (text.StartsWith("&gt;"u8)) { character = '>'; consumed = 4; return true; }
            if (text.StartsWith("&quot;"u8)) { character = '"'; consumed = 6; return true; }
            if (text.StartsWith("&apos;"u8)) { character = '\''; consumed = 6; return true; }
            if (!text.StartsWith("&#"u8)) return false;
            bool hexadecimal = text.Length > 2 && text[2] == (byte)'x';
            int start = hexadecimal ? 3 : 2;
            for (int index = start; index < text.Length; index++) {
                int value = text[index];
                if (value == ';') {
                    consumed = index + 1;
                    return index > start && (character is '\t' or '\n' or '\r' or >= 0x20 and < 0xD800 or >= 0xE000 and < 0xFFFE or >= 0x10000);
                }
                int digit = value is >= '0' and <= '9' ? value - '0'
                    : !hexadecimal ? -1
                    : value is >= 'a' and <= 'f' ? value - 'a' + 10
                    : value is >= 'A' and <= 'F' ? value - 'A' + 10 : -1;
                if (digit < 0) return false;
                character = character * (hexadecimal ? 16 : 10) + digit;
                if (character > 0x10FFFF) return false;
            }
            return false;
        }

        private static int WriteUtf8(int character, Span<byte> output) {
            if (character < 0x80) {
                output[0] = (byte)character;
                return 1;
            }
            int count = character < 0x800 ? 2 : character < 0x10000 ? 3 : 4;
            for (int index = count - 1; index > 0; index--) {
                output[index] = (byte)(0x80 | character & 0x3F);
                character >>= 6;
            }
            output[0] = (byte)((count == 2 ? 0xC0 : count == 3 ? 0xE0 : 0xF0) | character);
            return count;
        }

        /// <summary>
        /// Skips what may follow an item's text without being part of it: phonetic properties, or a phonetic run
        /// with its guide text.
        /// </summary>
        private bool TrySkipPhonetics(byte[] bytes, int length, ref int position, int prefixStart, int prefixLength) {
            int properties = position;
            if (ConsumeQualified(bytes, length, ref properties, "<", prefixStart, prefixLength, "phoneticPr")) {
                return TrySkipEmptyPropertyElement(bytes, length, ref position, prefixStart, prefixLength);
            }
            return ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "rPh ")
                && Consume(bytes, length, ref position, "sb=\"")
                && ReadUnsignedDecimal(bytes, length, ref position, out _)
                && Consume(bytes, length, ref position, "\" eb=\"")
                && ReadUnsignedDecimal(bytes, length, ref position, out _)
                && Consume(bytes, length, ref position, "\">")
                && ConsumeQualified(bytes, length, ref position, "<", prefixStart, prefixLength, "t")
                && TryScanItemText(bytes, length, ref position, prefixStart, prefixLength, out ScannedText guide)
                && !guide.Escaped
                && ConsumeQualified(bytes, length, ref position, "</", prefixStart, prefixLength, "rPh>");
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
                // Markup, references and control characters in a value are left to the XML reader.
                for (int index = position + 1; index < close; index++) {
                    if (bytes[index] is < 0x20 or (byte)'<' or (byte)'&') return false;
                }
                position = close + 1;
            }
        }

        /// <summary>Limits large-part buffering to the simple table header handled by this scanner.</summary>
        internal static bool CanIndexPrefix(byte[] bytes, int length) =>
            TryReadTableHeader(bytes, length, out _);

        /// <summary>
        /// Accepts an unprefixed table bound by the default namespace, or one prefix bound on the root and used by
        /// every element, with its counts before or after that binding. Other attributes go to the XML reader.
        /// </summary>
        private static bool TryReadTableHeader(byte[] bytes, int length, out TableHeader header) {
            header = default;
            int position = 0, declaredUniqueCount = 0, declaredCount = 0;
            if (length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) position = 3;
            if (!Consume(bytes, length, ref position, "<?xml version=\"1.0\" encoding=\"")
                || !ConsumeIgnoreCase(bytes, length, ref position, "utf-8")
                || !Consume(bytes, length, ref position, "\"")) return false;
            Consume(bytes, length, ref position, " standalone=\"yes\"");
            if (!Consume(bytes, length, ref position, "?>")) return false;
            SkipWhitespace(bytes, length, ref position);
            if (!Consume(bytes, length, ref position, "<")) return false;

            int prefixStart = position, prefixLength = 0;
            if (!Consume(bytes, length, ref position, "sst ")) {
                if (position >= length || !IsAsciiNameStart(bytes[position])) return false;
                while (position < length && IsAsciiNameCharacter(bytes[position])) position++;
                if (!Consume(bytes, length, ref position, ":")) return false;
                prefixLength = position - prefixStart;
                // Names starting with "xml" are reserved; the XML reader reports a table that binds one.
                if (prefixLength > 3 && bytes[prefixStart] == 'x' && bytes[prefixStart + 1] == 'm' && bytes[prefixStart + 2] == 'l') return false;
                if (!Consume(bytes, length, ref position, "sst ")) return false;
            }

            bool hasNamespace = false, hasCount = false, hasUniqueCount = false;
            do {
                if (!hasCount && Consume(bytes, length, ref position, "count=\"")) {
                    hasCount = true;
                    if (!ReadUnsignedDecimal(bytes, length, ref position, out declaredCount)) return false;
                } else if (!hasUniqueCount && Consume(bytes, length, ref position, "uniqueCount=\"")) {
                    hasUniqueCount = true;
                    if (!ReadUnsignedDecimal(bytes, length, ref position, out declaredUniqueCount)) return false;
                } else {
                    if (hasNamespace || !Consume(bytes, length, ref position, "xmlns")
                        || prefixLength > 0 && (!Consume(bytes, length, ref position, ":")
                            || !ConsumeBytes(bytes, length, ref position, prefixStart, prefixLength - 1))
                        || !Consume(bytes, length, ref position, "=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main")) return false;
                    hasNamespace = true;
                }
                if (!Consume(bytes, length, ref position, "\"")) return false;
            } while (Consume(bytes, length, ref position, " "));
            if (!hasNamespace || !Consume(bytes, length, ref position, ">")) return false;
            header = new TableHeader {
                Position = position,
                UniqueCount = declaredUniqueCount,
                Count = declaredCount,
                PrefixStart = prefixStart,
                PrefixLength = prefixLength
            };
            return true;
        }

        private struct TableHeader {
            /// <summary>Where the first item starts.</summary>
            internal int Position;
            /// <summary>The declared counts, or zero when they are left out.</summary>
            internal int UniqueCount, Count;
            internal int PrefixStart, PrefixLength;
        }

        /// <summary>
        /// Sizes the index of a table without a uniqueCount, so it is neither grown nor oversized.
        /// A miscount only changes the initial capacity; the scan still validates every item.
        /// </summary>
        private static int CountItemTags(byte[] bytes, int length, TableHeader header) {
            int position = header.Position, prefixStart = header.PrefixStart, prefixLength = header.PrefixLength;
            Span<byte> tag = stackalloc byte[prefixLength + 4];
            tag[0] = (byte)'<';
            bytes.AsSpan(prefixStart, prefixLength).CopyTo(tag.Slice(1));
            tag[prefixLength + 1] = (byte)'s';
            tag[prefixLength + 2] = (byte)'i';
            tag[prefixLength + 3] = (byte)'>';
            return CountTags(bytes.AsSpan(position, length - position), tag);
        }

        private static int CountTags(ReadOnlySpan<byte> remaining, ReadOnlySpan<byte> tag) {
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
