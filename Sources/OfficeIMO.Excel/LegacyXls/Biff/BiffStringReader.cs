using System.Buffers;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffStringReader {
        private static readonly Encoding CompressedUnicodeEncoding = Encoding.GetEncoding(28591);

        internal static string ReadShortUnicodeString(byte[] bytes, ref int offset) {
            if (offset >= bytes.Length) throw new InvalidDataException("Unexpected end of BIFF short string.");
            int charCount = bytes[offset++];
            return ReadUnicodeStringBody(bytes, ref offset, charCount);
        }

        internal static string ReadShortByteString(byte[] bytes, ref int offset) {
            if (offset >= bytes.Length) throw new InvalidDataException("Unexpected end of BIFF short byte string.");
            int charCount = bytes[offset++];
            return ReadByteStringBody(bytes, ref offset, charCount);
        }

        internal static string ReadShortByteString(byte[] bytes, ref int offset, Encoding encoding) {
            ArgumentNullException.ThrowIfNull(encoding);
            if (offset >= bytes.Length) throw new InvalidDataException("Unexpected end of BIFF short byte string.");
            int charCount = bytes[offset++];
            return ReadByteStringBody(bytes, ref offset, charCount, encoding);
        }

        internal static string ReadByteString(byte[] bytes, ref int offset) {
            return ReadByteString(new ArraySegment<byte>(bytes), ref offset);
        }

        /// <summary>
        /// Reads a two-byte-length 8-bit string from a record slice without copying the
        /// record. <paramref name="offset"/> is relative to the slice.
        /// </summary>
        internal static string ReadByteString(ArraySegment<byte> record, ref int offset) {
            ReadOnlySpan<byte> bytes = record.AsSpan();
            int charCount = BiffRecordReader.ReadUInt16(bytes, offset);
            offset += 2;
            if (offset + charCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF byte string characters.");
            }

            string value = CompressedUnicodeEncoding.GetString(record.Array!, record.Offset + offset, charCount);
            offset += charCount;
            return value;
        }

        internal static string ReadUnicodeString(byte[] bytes, ref int offset) {
            return ReadUnicodeString(new ArraySegment<byte>(bytes), ref offset);
        }

        /// <summary>
        /// Reads the text of an XLUnicodeString from a record slice without copying the
        /// record. Formatting runs and extension data are bounds-checked and skipped.
        /// <paramref name="offset"/> is relative to the slice.
        /// </summary>
        internal static string ReadUnicodeString(ArraySegment<byte> record, ref int offset) {
            ReadOnlySpan<byte> bytes = record.AsSpan();
            int charCount = BiffRecordReader.ReadUInt16(bytes, offset);
            offset += 2;
            if (offset >= bytes.Length) throw new InvalidDataException("Unexpected end of BIFF string options.");
            byte options = bytes[offset++];
            bool isUtf16 = (options & 0x01) != 0;
            ushort richTextRuns = 0;
            uint extendedSize = 0;

            if ((options & 0x08) != 0) {
                richTextRuns = BiffRecordReader.ReadUInt16(bytes, offset);
                offset += 2;
            }

            if ((options & 0x04) != 0) {
                extendedSize = BiffRecordReader.ReadUInt32(bytes, offset);
                offset += 4;
            }

            int byteCount = checked(charCount * (isUtf16 ? 2 : 1));
            if (offset + byteCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string characters.");
            }

            string value = DecodeCharacters(record.Array!, record.Offset + offset, byteCount, isUtf16);
            offset += byteCount;

            int formattingBytes = checked(richTextRuns * 4);
            if (offset + formattingBytes > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string formatting data.");
            }

            offset += formattingBytes;
            if (offset + extendedSize > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string extension data.");
            }

            offset += checked((int)extendedSize);
            return value;
        }

        private static string DecodeCharacters(byte[] bytes, int offset, int byteCount, bool isUtf16) {
            if (isUtf16) return Encoding.Unicode.GetString(bytes, offset, byteCount);
            return CompressedUnicodeEncoding.GetString(bytes, offset, byteCount);
        }

        internal static BiffStringValue ReadUnicodeStringValue(byte[] bytes, ref int offset) {
            int charCount = BiffRecordReader.ReadUInt16(bytes, offset);
            offset += 2;
            return ReadUnicodeStringValueBody(bytes, ref offset, charCount);
        }

        internal static string ReadUnicodeString(IReadOnlyList<byte[]> payloads) {
            if (payloads.Count == 0) {
                throw new InvalidDataException("The BIFF string has no payload data.");
            }

            var reader = new BiffStringSegmentReader(payloads);
            return ReadSegmentedUnicodeString(reader);
        }

        internal static string ReadUnicodeStringNoCch(byte[] bytes, ref int offset, int charCount) {
            return ReadUnicodeStringBody(bytes, ref offset, charCount);
        }

        internal static string ReadWideString(byte[] bytes, ref int offset) {
            if (offset + 2 > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF wide string length.");
            }

            int charCount = BiffRecordReader.ReadUInt16(bytes, offset);
            offset += 2;
            int byteCount = checked(charCount * 2);
            if (offset + byteCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF wide string characters.");
            }

            string value = Encoding.Unicode.GetString(bytes, offset, byteCount);
            offset += byteCount;
            return value;
        }

        internal static List<string> ReadSharedStrings(byte[] payload, List<XlsImportDiagnostic> diagnostics, int recordOffset) {
            return ReadSharedStrings(new[] { payload }, diagnostics, recordOffset);
        }

        internal static List<string> ReadSharedStrings(IReadOnlyList<byte[]> payloads, List<XlsImportDiagnostic> diagnostics, int recordOffset) {
            return ReadSharedStringValues(payloads, diagnostics, recordOffset)
                .Select(value => value.Text)
                .ToList();
        }

        /// <summary>
        /// Reads only shared-string text for forward-only tabular consumers. Rich-text run
        /// metadata is skipped in place so the fast path does not allocate one metadata object
        /// and formatting buffer for every string.
        /// </summary>
        internal static List<string> ReadSharedStringTexts(
            IReadOnlyList<byte[]> payloads,
            List<XlsImportDiagnostic> diagnostics,
            int recordOffset,
            int maxItems,
            int maxItemCharacters,
            long maxCharacters) {
            var strings = new List<string>();
            if (payloads.Count == 0 || payloads[0].Length < 8) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-sst-short",
                    "The shared string table record is too short.",
                    recordOffset: recordOffset,
                    recordType: (ushort)BiffRecordType.Sst));
                return strings;
            }

            var reader = new BiffStringSegmentReader(payloads);
            _ = reader.ReadUInt32Raw();
            uint uniqueCount = reader.ReadUInt32Raw();
            if (uniqueCount > maxItems) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSharedStringItems", maxItems, message: $"XLS shared-string count {uniqueCount} exceeds the configured limit of {maxItems}.");
            }
            strings.Capacity = checked((int)uniqueCount);
            long totalCharacters = 0;
            for (uint index = 0; index < uniqueCount && reader.HasData; index++) {
                int characterCount;
                try {
                    characterCount = reader.ReadUInt16Raw();
                } catch (InvalidDataException ex) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-sst-string-invalid",
                        FormattableString.Invariant($"Shared string index {index} could not be read. {ex.Message}"),
                        recordOffset: recordOffset,
                        recordType: (ushort)BiffRecordType.Sst));
                    break;
                }
                if (characterCount > maxItemCharacters) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSharedStringItemCharacters", maxItemCharacters, message: $"Shared string index {index} declares {characterCount} characters, exceeding the configured limit of {maxItemCharacters}.");
                }
                totalCharacters = checked(totalCharacters + characterCount);
                if (totalCharacters > maxCharacters) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSharedStringCharacters", maxCharacters, message: $"XLS shared strings contain more than the configured {maxCharacters} characters.");
                }
                try {
                    strings.Add(ReadSegmentedUnicodeTextBody(reader, characterCount));
                } catch (InvalidDataException ex) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-sst-string-invalid",
                        FormattableString.Invariant($"Shared string index {index} could not be read. {ex.Message}"),
                        recordOffset: recordOffset,
                        recordType: (ushort)BiffRecordType.Sst));
                    break;
                }
            }
            if ((uint)strings.Count != uniqueCount && diagnostics.Count == 0) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-sst-string-invalid",
                    FormattableString.Invariant(
                        $"The shared string table ended after {strings.Count} of {uniqueCount} declared unique strings."),
                    recordOffset: recordOffset,
                    recordType: (ushort)BiffRecordType.Sst));
            }
            return strings;
        }

        internal static List<BiffStringValue> ReadSharedStringValues(IReadOnlyList<byte[]> payloads, List<XlsImportDiagnostic> diagnostics, int recordOffset, ICollection<(int SegmentIndex, int Offset)>? locations = null, System.Threading.CancellationToken cancellationToken = default) {
            var strings = new List<BiffStringValue>();
            if (payloads.Count == 0 || payloads[0].Length < 8) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-sst-short",
                    "The shared string table record is too short.",
                    recordOffset: recordOffset,
                    recordType: (ushort)BiffRecordType.Sst));
                return new List<BiffStringValue>();
            }

            var reader = new BiffStringSegmentReader(payloads);
            _ = reader.ReadUInt32Raw();
            uint uniqueCount = reader.ReadUInt32Raw();
            for (uint i = 0; i < uniqueCount && reader.HasData; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                try {
                    var location = reader.Position;
                    strings.Add(ReadSegmentedUnicodeStringValue(reader));
                    locations?.Add(location);
                } catch (InvalidDataException ex) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-sst-string-invalid",
                        FormattableString.Invariant($"Shared string index {i} could not be read. {ex.Message}"),
                        recordOffset: recordOffset,
                        recordType: (ushort)BiffRecordType.Sst));
                    break;
                }
            }

            return strings;
        }

        private static string ReadSegmentedUnicodeString(BiffStringSegmentReader reader) {
            int charCount = reader.ReadUInt16Raw();
            return ReadSegmentedUnicodeTextBody(reader, charCount);
        }

        private static BiffStringValue ReadSegmentedUnicodeStringValue(BiffStringSegmentReader reader) {
            int charCount = reader.ReadUInt16Raw();
            return ReadSegmentedUnicodeStringValueBody(reader, charCount);
        }

        private static string ReadUnicodeStringBody(byte[] bytes, ref int offset, int charCount) {
            if (offset >= bytes.Length) throw new InvalidDataException("Unexpected end of BIFF string options.");
            byte options = bytes[offset++];
            bool isUtf16 = (options & 0x01) != 0;
            bool hasExtended = (options & 0x04) != 0;
            bool hasRichText = (options & 0x08) != 0;
            ushort richTextRuns = 0;
            uint extendedSize = 0;

            if (hasRichText) {
                richTextRuns = BiffRecordReader.ReadUInt16(bytes, offset);
                offset += 2;
            }

            if (hasExtended) {
                extendedSize = BiffRecordReader.ReadUInt32(bytes, offset);
                offset += 4;
            }

            int byteCount = checked(charCount * (isUtf16 ? 2 : 1));
            if (offset + byteCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string characters.");
            }

            string value = isUtf16
                ? Encoding.Unicode.GetString(bytes, offset, byteCount)
                : ReadCompressedUnicode(bytes, offset, byteCount);
            offset += byteCount;

            int formattingBytes = checked(richTextRuns * 4);
            int extraBytes = checked(formattingBytes + (int)extendedSize);
            if (offset + extraBytes > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string formatting data.");
            }

            offset += extraBytes;
            return value;
        }

        private static string ReadByteStringBody(byte[] bytes, ref int offset, int charCount) {
            if (charCount < 0) {
                throw new InvalidDataException("The BIFF byte string has an invalid length.");
            }

            if (offset + charCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF byte string characters.");
            }

            string value = ReadCompressedUnicode(bytes, offset, charCount);
            offset += charCount;
            return value;
        }

        private static string ReadByteStringBody(byte[] bytes, ref int offset, int charCount, Encoding encoding) {
            if (charCount < 0) {
                throw new InvalidDataException("The BIFF byte string has an invalid length.");
            }

            if (offset + charCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF byte string characters.");
            }

            string value;
            try {
                value = encoding.GetString(bytes, offset, charCount);
            } catch (DecoderFallbackException ex) {
                throw new InvalidDataException(
                    $"The BIFF byte string is not valid for workbook code page {encoding.CodePage}.",
                    ex);
            }
            offset += charCount;
            return value;
        }

        private static BiffStringValue ReadUnicodeStringValueBody(byte[] bytes, ref int offset, int charCount) {
            if (offset >= bytes.Length) throw new InvalidDataException("Unexpected end of BIFF string options.");
            byte options = bytes[offset++];
            bool isUtf16 = (options & 0x01) != 0;
            bool hasExtended = (options & 0x04) != 0;
            bool hasRichText = (options & 0x08) != 0;
            ushort richTextRuns = 0;
            uint extendedSize = 0;

            if (hasRichText) {
                richTextRuns = BiffRecordReader.ReadUInt16(bytes, offset);
                offset += 2;
            }

            if (hasExtended) {
                extendedSize = BiffRecordReader.ReadUInt32(bytes, offset);
                offset += 4;
            }

            int byteCount = checked(charCount * (isUtf16 ? 2 : 1));
            if (offset + byteCount > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string characters.");
            }

            string value = isUtf16
                ? Encoding.Unicode.GetString(bytes, offset, byteCount)
                : ReadCompressedUnicode(bytes, offset, byteCount);
            offset += byteCount;

            int formattingBytes = checked(richTextRuns * 4);
            if (offset + formattingBytes > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string formatting data.");
            }

            IReadOnlyList<LegacyXlsTextFormattingRun> formattingRuns = ParseFormattingRuns(bytes, offset, richTextRuns);
            offset += formattingBytes;

            if (offset + extendedSize > bytes.Length) {
                throw new InvalidDataException("Unexpected end of BIFF string extension data.");
            }

            offset += checked((int)extendedSize);
            return new BiffStringValue(value, formattingRuns);
        }

        private static BiffStringValue ReadSegmentedUnicodeStringValueBody(BiffStringSegmentReader reader, int charCount) {
            byte options = reader.ReadByteRaw();
            bool isUtf16 = (options & 0x01) != 0;
            bool hasExtended = (options & 0x04) != 0;
            bool hasRichText = (options & 0x08) != 0;
            ushort richTextRuns = 0;
            uint extendedSize = 0;

            if (hasRichText) {
                richTextRuns = reader.ReadUInt16Raw();
            }

            if (hasExtended) {
                extendedSize = reader.ReadUInt32Raw();
            }

            string value = reader.ReadStringCharacters(charCount, isUtf16);
            int formattingBytes = checked(richTextRuns * 4);
            byte[] formattingRunBytes = reader.ReadStringVariableBytes(formattingBytes);
            IReadOnlyList<LegacyXlsTextFormattingRun> formattingRuns = ParseFormattingRuns(formattingRunBytes, 0, richTextRuns);
            reader.SkipStringVariableBytes(checked((int)extendedSize));
            return new BiffStringValue(value, formattingRuns);
        }

        private static string ReadSegmentedUnicodeTextBody(BiffStringSegmentReader reader, int charCount) {
            byte options = reader.ReadByteRaw();
            bool isUtf16 = (options & 0x01) != 0;
            bool hasExtended = (options & 0x04) != 0;
            bool hasRichText = (options & 0x08) != 0;
            ushort richTextRuns = hasRichText ? reader.ReadUInt16Raw() : (ushort)0;
            uint extendedSize = hasExtended ? reader.ReadUInt32Raw() : 0U;
            string value = reader.ReadStringCharacters(charCount, isUtf16);
            if (richTextRuns > 0) reader.SkipStringVariableBytes(checked(richTextRuns * 4));
            if (extendedSize > 0) reader.SkipStringVariableBytes(checked((int)extendedSize));
            return value;
        }

        private static IReadOnlyList<LegacyXlsTextFormattingRun> ParseFormattingRuns(byte[] bytes, int offset, ushort count) {
            if (count == 0) {
                return Array.Empty<LegacyXlsTextFormattingRun>();
            }

            var runs = new List<LegacyXlsTextFormattingRun>(count);
            for (int i = 0; i < count; i++) {
                int runOffset = offset + (i * 4);
                runs.Add(new LegacyXlsTextFormattingRun(
                    BiffRecordReader.ReadUInt16(bytes, runOffset),
                    BiffRecordReader.ReadUInt16(bytes, runOffset + 2)));
            }

            return runs;
        }

        // Compressed BIFF characters are the low bytes of UTF-16 code units, which is
        // exactly ISO-8859-1. The encoding widens directly into the result string.
        private static string ReadCompressedUnicode(byte[] bytes, int offset, int byteCount) {
            return CompressedUnicodeEncoding.GetString(bytes, offset, byteCount);
        }

        internal sealed class BiffStringValue {
            internal BiffStringValue(string text, IReadOnlyList<LegacyXlsTextFormattingRun>? formattingRuns = null) {
                Text = text ?? string.Empty;
                FormattingRuns = formattingRuns ?? Array.Empty<LegacyXlsTextFormattingRun>();
            }

            internal string Text { get; }

            internal IReadOnlyList<LegacyXlsTextFormattingRun> FormattingRuns { get; }
        }

        private sealed class BiffStringSegmentReader {
            private readonly IReadOnlyList<byte[]> _segments;
            private int _segmentIndex;
            private int _offset;

            internal BiffStringSegmentReader(IReadOnlyList<byte[]> segments) {
                _segments = segments ?? throw new ArgumentNullException(nameof(segments));
            }

            internal bool HasData {
                get {
                    AdvancePastEmptySegments();
                    return _segmentIndex < _segments.Count && _offset < _segments[_segmentIndex].Length;
                }
            }

            internal (int SegmentIndex, int Offset) Position { get { AdvancePastEmptySegments(); return (_segmentIndex, _offset); } }

            internal byte ReadByteRaw() {
                AdvancePastEmptySegments();
                if (_segmentIndex >= _segments.Count || _offset >= _segments[_segmentIndex].Length) {
                    throw new InvalidDataException("Unexpected end of BIFF string data.");
                }

                return _segments[_segmentIndex][_offset++];
            }

            internal ushort ReadUInt16Raw() {
                int low = ReadByteRaw();
                int high = ReadByteRaw();
                return (ushort)(low | (high << 8));
            }

            internal uint ReadUInt32Raw() {
                uint b0 = ReadByteRaw();
                uint b1 = ReadByteRaw();
                uint b2 = ReadByteRaw();
                uint b3 = ReadByteRaw();
                return b0 | (b1 << 8) | (b2 << 16) | (b3 << 24);
            }

            internal string ReadStringCharacters(int charCount, bool isUtf16) {
                if (charCount < 0) {
                    throw new InvalidDataException("The BIFF string character count is invalid.");
                }

                if (charCount == 0) return string.Empty;
                bool currentUtf16 = isUtf16;
                EnsureStringVariableDataAvailable(ref currentUtf16);
                byte[] firstSegment = _segments[_segmentIndex];
                int bytesPerCharacter = currentUtf16 ? 2 : 1;
                if (charCount <= (firstSegment.Length - _offset) / bytesPerCharacter) {
                    int byteCount = charCount * bytesPerCharacter;
                    string text = (currentUtf16 ? Encoding.Unicode : CompressedUnicodeEncoding)
                        .GetString(firstSegment, _offset, byteCount);
                    _offset += byteCount;
                    return text;
                }

                // Only strings crossing a CONTINUE boundary need incremental assembly. Each
                // segment decodes independently, as before, into one pooled buffer.
                char[] characters = ArrayPool<char>.Shared.Rent(charCount);
                try {
                    int written = 0;
                    while (written < charCount) {
                        EnsureStringVariableDataAvailable(ref currentUtf16);
                        byte[] segment = _segments[_segmentIndex];
                        int availableBytes = segment.Length - _offset;
                        int remaining = charCount - written;
                        if (currentUtf16) {
                            int availableChars = availableBytes / 2;
                            if (availableChars <= 0) {
                                throw new InvalidDataException("A continued BIFF Unicode string split a double-byte character.");
                            }

                            int take = Math.Min(remaining, availableChars);
                            int byteCount = checked(take * 2);
                            written += Encoding.Unicode.GetChars(segment, _offset, byteCount, characters, written);
                            _offset += byteCount;
                        } else {
                            int take = Math.Min(remaining, availableBytes);
                            written += CompressedUnicodeEncoding.GetChars(segment, _offset, take, characters, written);
                            _offset += take;
                        }
                    }

                    return new string(characters, 0, written);
                } finally {
                    ArrayPool<char>.Shared.Return(characters);
                }
            }

            internal void SkipStringVariableBytes(int byteCount) {
                if (byteCount < 0) {
                    throw new InvalidDataException("The BIFF string variable data length is invalid.");
                }

                int remaining = byteCount;
                while (remaining > 0) {
                    EnsureRawDataAvailable();
                    byte[] segment = _segments[_segmentIndex];
                    int take = Math.Min(remaining, segment.Length - _offset);
                    _offset += take;
                    remaining -= take;
                }
            }

            internal byte[] ReadStringVariableBytes(int byteCount) {
                if (byteCount < 0) {
                    throw new InvalidDataException("The BIFF string variable data length is invalid.");
                }

                byte[] bytes = new byte[byteCount];
                int remaining = byteCount;
                int destinationOffset = 0;
                while (remaining > 0) {
                    EnsureRawDataAvailable();
                    byte[] segment = _segments[_segmentIndex];
                    int take = Math.Min(remaining, segment.Length - _offset);
                    Buffer.BlockCopy(segment, _offset, bytes, destinationOffset, take);
                    _offset += take;
                    destinationOffset += take;
                    remaining -= take;
                }

                return bytes;
            }

            private void EnsureStringVariableDataAvailable(ref bool isUtf16) {
                if (_segmentIndex >= _segments.Count) {
                    throw new InvalidDataException("Unexpected end of BIFF string variable data.");
                }

                if (_offset < _segments[_segmentIndex].Length) {
                    return;
                }

                _segmentIndex++;
                _offset = 0;
                if (_segmentIndex >= _segments.Count || _segments[_segmentIndex].Length == 0) {
                    throw new InvalidDataException("A BIFF string continuation is missing its character option byte.");
                }

                byte continueOptions = _segments[_segmentIndex][_offset++];
                isUtf16 = (continueOptions & 0x01) != 0;
            }

            private void EnsureRawDataAvailable() {
                if (_segmentIndex >= _segments.Count) {
                    throw new InvalidDataException("Unexpected end of BIFF string variable data.");
                }

                if (_offset < _segments[_segmentIndex].Length) {
                    return;
                }

                _segmentIndex++;
                _offset = 0;
                if (_segmentIndex >= _segments.Count || _segments[_segmentIndex].Length == 0) {
                    throw new InvalidDataException("Unexpected end of BIFF string variable data.");
                }
            }

            private void AdvancePastEmptySegments() {
                while (_segmentIndex < _segments.Count
                    && _offset >= _segments[_segmentIndex].Length
                    && _segmentIndex + 1 < _segments.Count) {
                    _segmentIndex++;
                    _offset = 0;
                }
            }
        }
    }
}
