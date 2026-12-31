using System.Text;
#if NET8_0_OR_GREATER
using System.Buffers;
#endif

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelUtf8RangeRowSource {
            private const int MaximumFastXmlDepth = 64;
            private const int MaximumFastXmlAttributes = 32;
            private const string XmlNamespace = "http://www.w3.org/XML/1998/namespace";
            private const string XmlnsNamespace = "http://www.w3.org/2000/xmlns/";
            private static readonly UTF8Encoding StrictUtf8 = new(
                encoderShouldEmitUTF8Identifier: false,
                throwOnInvalidBytes: true);
#if NET8_0_OR_GREATER
            private static readonly SearchValues<byte> CanonicalXmlSpecialBytes = SearchValues.Create(
                new byte[] { 0, 1, 2, 3, 4, 5, 6, 7, 8, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, (byte)'&', (byte)']', 0xef });
#endif

            /// <summary>
            /// Proves full well-formedness for the common SpreadsheetML shapes: no element prefix, or one prefix that the
            /// root binds and every element uses. Richer XML constructs fall back to XmlReader validation rather than weakening it.
            /// </summary>
            // The JIT compiles a method that combines stackalloc with loops fully optimized on its first
            // call, which costs several milliseconds on a cold read. These wrappers allocate the scratch
            // space and leave the loops to methods that start at the quick tier.
            private bool IsCanonicalWorksheetXmlFullyValidated(CancellationToken ct) {
                Span<int> nameStarts = stackalloc int[MaximumFastXmlDepth];
                Span<int> nameLengths = stackalloc int[MaximumFastXmlDepth];
                Span<int> namespacePrefixStarts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> namespacePrefixLengths = stackalloc int[MaximumFastXmlAttributes];
                Span<int> namespaceUriStarts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> namespaceUriLengths = stackalloc int[MaximumFastXmlAttributes];
                return IsCanonicalWorksheetXmlFullyValidated(ct, nameStarts, nameLengths,
                    namespacePrefixStarts, namespacePrefixLengths, namespaceUriStarts, namespaceUriLengths);
            }

            private bool IsCanonicalWorksheetXmlFullyValidated(CancellationToken ct,
                Span<int> nameStarts, Span<int> nameLengths,
                Span<int> namespacePrefixStarts, Span<int> namespacePrefixLengths,
                Span<int> namespaceUriStarts, Span<int> namespaceUriLengths) {
                ct.ThrowIfCancellationRequested();
                if (!_sheetDataSupportsFastValidation) {
                    return false;
                }
#if NET8_0_OR_GREATER
                bool prefixed = _worksheetPrefixLength != 0;
                if (prefixed && (_windowedPart || !IsIndexedBodyProven(ct))) {
                    return false;
                }
                if (!IsCanonicalTextValid(_length, ct)) {
                    return false;
                }
                ct.ThrowIfCancellationRequested();
#else
                const bool prefixed = false;
                if (_worksheetPrefixLength != 0 || !IsCanonicalTextValidDownLevel(ct)) {
                    return false;
                }
#endif

                int depth = 0;
                int namespacePrefixCount = 0;
                int position = SkipUtf8PreambleAndWhitespace(0);
                bool rootSeen = false;
                bool rootClosed = false;
                ct.ThrowIfCancellationRequested();
                if (!prefixed && !HasOnlyRootDefaultNamespace()) {
                    return false;
                }
                ct.ThrowIfCancellationRequested();

                while (position < _length) {
                    ct.ThrowIfCancellationRequested();
                    if (_sheetDataContentStart >= 0
                        && position == _sheetDataContentStart
                        && _sheetDataEndTagStart >= position) {
                        position = _sheetDataEndTagStart;
                    }
                    int relative = _buffer!.AsSpan(position, _length - position).IndexOf((byte)'<');
                    if (relative < 0) {
                        return rootClosed && ContainsOnlyAsciiWhitespace(position, _length);
                    }
                    int tagStart = position + relative;
                    if ((rootClosed || !rootSeen)
                        && !ContainsOnlyAsciiWhitespace(position, tagStart)) {
                        return false;
                    }
                    if (tagStart + 1 >= _length) {
                        return false;
                    }

                    byte marker = _buffer![tagStart + 1];
                    if (marker == (byte)'?') {
                        if (rootSeen || !TrySkipCanonicalXmlDeclaration(tagStart, out position)) {
                            return false;
                        }
                        continue;
                    }
                    if (marker == (byte)'!'
                        || !TryParseTag(tagStart, _length, out Utf8Tag tag)
                        || prefixed && !IsIndexedTag(tag)
                        || !IsValidUnprefixedXmlName(prefixed ? tag.LocalNameStart : tag.NameStart, tag.NameEnd)) {
                        return false;
                    }

                    if (!ValidateCanonicalTagAttributes(
                            tag,
                            out bool declaresDefaultNamespace,
                            out bool declaresSpreadsheetNamespace,
                            out _)) {
                        return false;
                    }
                    bool isRootStartTag = !rootSeen && !tag.IsEnd;
                    if (!ValidateCanonicalNamespaceUsage(
                            tag,
                            isRootStartTag,
                            namespacePrefixStarts,
                            namespacePrefixLengths,
                            namespaceUriStarts,
                            namespaceUriLengths,
                            ref namespacePrefixCount)) {
                        return false;
                    }

                    int nameLength = tag.NameEnd - tag.NameStart;
                    if (tag.IsEnd) {
                        if (tag.IsEmpty
                            || declaresDefaultNamespace
                            || depth == 0
                            || !ByteRangesEqual(
                                nameStarts[depth - 1],
                                nameLengths[depth - 1],
                                tag.NameStart,
                                nameLength)) {
                            return false;
                        }
                        depth--;
                        if (depth == 0) {
                            rootClosed = true;
                        }
                    } else {
                        if (!rootSeen) {
                            if (!LocalNameEquals(tag, "worksheet")
                                || (prefixed
                                    ? declaresDefaultNamespace && !declaresSpreadsheetNamespace
                                        || !BindsWorksheetPrefix(namespacePrefixCount, namespacePrefixStarts, namespacePrefixLengths,
                                            namespaceUriStarts, namespaceUriLengths)
                                    : !declaresSpreadsheetNamespace)) {
                                return false;
                            }
                            rootSeen = true;
                        } else if (rootClosed || declaresDefaultNamespace
                                   // The namespace check refuses these anywhere but directly under the root.
                                   || prefixed && depth != 1 && (LocalNameEquals(tag, "sheetData") || LocalNameEquals(tag, "dimension"))) {
                            return false;
                        }

                        if (!tag.IsEmpty) {
                            if (depth == MaximumFastXmlDepth) {
                                return false;
                            }
                            nameStarts[depth] = tag.NameStart;
                            nameLengths[depth] = nameLength;
                            depth++;
                        } else if (depth == 0) {
                            rootClosed = true;
                        }
                    }

                    position = tag.End + 1;
                }

                return rootSeen && rootClosed && depth == 0;
            }

            /// <summary>Whether the root declares the element prefix as SpreadsheetML; no other element may declare one.</summary>
            private bool BindsWorksheetPrefix(int count, Span<int> prefixStarts, Span<int> prefixLengths, Span<int> uriStarts, Span<int> uriLengths) {
                for (int index = 0; index < count; index++) {
                    if (ByteRangesEqual(prefixStarts[index], prefixLengths[index], _worksheetPrefixStart, _worksheetPrefixLength - 1)) {
                        return AsciiEquals(uriStarts[index], uriLengths[index], SpreadsheetNamespace)
                            || AsciiEquals(uriStarts[index], uriLengths[index], StrictSpreadsheetNamespace);
                    }
                }
                return false;
            }

            private bool TrySkipCanonicalXmlDeclaration(int start, out int nextPosition) {
                nextPosition = start;
                int preambleLength = _length >= 3
                    && _buffer![0] == 0xEF
                    && _buffer[1] == 0xBB
                    && _buffer[2] == 0xBF
                        ? 3
                        : 0;
                if (start != preambleLength
                    || start + 5 >= _length
                    || !AsciiEquals(start + 2, 3, "xml")
                    || !IsAsciiWhitespace(_buffer![start + 5])) {
                    return false;
                }

                int instructionEnd = IndexOfSequence(start + 5, _length, (byte)'?', (byte)'>');
                if (instructionEnd < 0) {
                    return false;
                }

                int position = start + 5;
                bool sawVersion = false;
                bool sawEncoding = false;
                bool sawStandalone = false;
                while (position < instructionEnd) {
                    int whitespaceStart = position;
                    while (position < instructionEnd && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (position == instructionEnd) {
                        break;
                    }
                    if (position == whitespaceStart) {
                        return false;
                    }

                    int nameStart = position;
                    while (position < instructionEnd && IsAsciiXmlNameCharacter(_buffer[position])) {
                        position++;
                    }
                    int nameLength = position - nameStart;
                    while (position < instructionEnd && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (nameLength == 0 || position >= instructionEnd || _buffer[position++] != (byte)'=') {
                        return false;
                    }
                    while (position < instructionEnd && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (position >= instructionEnd || _buffer[position] is not ((byte)'\"') and not ((byte)'\'')) {
                        return false;
                    }

                    byte quote = _buffer[position++];
                    int valueStart = position;
                    while (position < instructionEnd && _buffer[position] != quote) {
                        position++;
                    }
                    if (position >= instructionEnd) {
                        return false;
                    }
                    int valueLength = position - valueStart;
                    position++;

                    if (!sawVersion && AsciiEquals(nameStart, nameLength, "version")) {
                        if (!AsciiEquals(valueStart, valueLength, "1.0")) {
                            return false;
                        }
                        sawVersion = true;
                    } else if (sawVersion
                               && !sawEncoding
                               && !sawStandalone
                               && AsciiEquals(nameStart, nameLength, "encoding")) {
                        if (!AsciiEqualsIgnoreCase(valueStart, valueLength, "utf-8")
                            // XmlReader refuses this spelling, and it decides about prefixed sheets.
                            && (_worksheetPrefixLength != 0 || !AsciiEqualsIgnoreCase(valueStart, valueLength, "utf8"))) {
                            return false;
                        }
                        sawEncoding = true;
                    } else if (sawVersion
                               && !sawStandalone
                               && AsciiEquals(nameStart, nameLength, "standalone")) {
                        if (!AsciiEquals(valueStart, valueLength, "yes")
                            && !AsciiEquals(valueStart, valueLength, "no")) {
                            return false;
                        }
                        sawStandalone = true;
                    } else {
                        return false;
                    }
                }

                if (!sawVersion) {
                    return false;
                }
                nextPosition = instructionEnd + 2;
                return true;
            }

            private bool HasOnlyRootDefaultNamespace() {
                int searchStart = 0;
                int defaultNamespaceCount = 0;
                // Qualified row and cell tags cannot declare a default namespace.
                // Text validation still covers the complete body; only this redundant
                // declaration search shares the structural validator's proven interval.
                bool skipBody = _sheetDataSupportsFastValidation
                    && _sheetDataContentStart >= 0
                    && _sheetDataEndTagStart >= _sheetDataContentStart
                    && _sheetDataEndTagStart <= _length;
                while (searchStart < _length) {
                    if (skipBody && searchStart >= _sheetDataContentStart && searchStart < _sheetDataEndTagStart)
                        searchStart = _sheetDataEndTagStart;
                    int searchEnd = skipBody && searchStart < _sheetDataContentStart
                        ? _sheetDataContentStart : _length;
#if NET8_0_OR_GREATER
                    int relative = _buffer!.AsSpan(searchStart, searchEnd - searchStart).IndexOf("xmlns"u8);
#else
                    int relative = _buffer!.AsSpan(searchStart, searchEnd - searchStart).IndexOf((byte)'x');
#endif
                    if (relative < 0) {
                        if (searchEnd < _length) {
                            searchStart = _sheetDataEndTagStart;
                            continue;
                        }
                        return defaultNamespaceCount == 1;
                    }
                    int match = searchStart + relative;
#if !NET8_0_OR_GREATER
                    if (match + 5 > _length
                        || _buffer![match + 1] != (byte)'m'
                        || _buffer[match + 2] != (byte)'l'
                        || _buffer[match + 3] != (byte)'n'
                        || _buffer[match + 4] != (byte)'s') {
                        searchStart = match + 1;
                        continue;
                    }
#endif
                    int position = match + 5;
                    while (position < _length && IsAsciiWhitespace(_buffer![position])) {
                        position++;
                    }
                    if (position < _length && _buffer![position] == (byte)'=') {
                        defaultNamespaceCount++;
                        if (defaultNamespaceCount > 1) {
                            return false;
                        }
                    }
                    searchStart = position + 1;
                }
                return defaultNamespaceCount == 1;
            }

            private int SkipUtf8PreambleAndWhitespace(int position) {
                if (_length >= 3
                    && _buffer![0] == 0xEF
                    && _buffer[1] == 0xBB
                    && _buffer[2] == 0xBF) {
                    position = 3;
                }
                while (position < _length && IsAsciiWhitespace(_buffer![position])) {
                    position++;
                }
                return position;
            }

            private bool ValidateCanonicalTagAttributes(
                Utf8Tag tag,
                out bool declaresDefaultNamespace,
                out bool declaresSpreadsheetNamespace,
                out bool hasPrefixedAttributes) {
                Span<int> starts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> lengths = stackalloc int[MaximumFastXmlAttributes];
                return ValidateCanonicalTagAttributes(tag, starts, lengths,
                    out declaresDefaultNamespace, out declaresSpreadsheetNamespace, out hasPrefixedAttributes);
            }

            private bool ValidateCanonicalTagAttributes(
                Utf8Tag tag,
                Span<int> starts,
                Span<int> lengths,
                out bool declaresDefaultNamespace,
                out bool declaresSpreadsheetNamespace,
                out bool hasPrefixedAttributes) {
                declaresDefaultNamespace = false;
                declaresSpreadsheetNamespace = false;
                hasPrefixedAttributes = false;
                int count = 0;
                int position = tag.NameEnd;
                while (position < tag.End) {
                    int whitespaceStart = position;
                    while (position < tag.End && IsAsciiWhitespace(_buffer![position])) {
                        position++;
                    }
                    if (position >= tag.End) {
                        return true;
                    }
                    if (_buffer![position] == (byte)'/') {
                        position++;
                        return !tag.IsEnd && position == tag.End;
                    }
                    if (position == whitespaceStart
                        || tag.IsEnd
                        || count == MaximumFastXmlAttributes) {
                        return false;
                    }

                    int nameStart = position;
                    while (position < tag.End && !IsAttributeNameTerminator(_buffer[position])) {
                        position++;
                    }
                    int nameLength = position - nameStart;
                    if (!IsValidXmlAttributeName(nameStart, position)) {
                        return false;
                    }
                    for (int index = nameStart; index < position; index++) {
                        if (_buffer![index] == (byte)':') {
                            hasPrefixedAttributes = true;
#if NET8_0_OR_GREATER
                            // Indexed attributes use root namespace bindings. Keep
                            // their full traversal when the enclosing XML is richer.
                            if (!_indexedBodyHasPrefixedAttributes
                                && _sheetDataContentStart >= 0 && tag.Start >= _sheetDataContentStart
                                && (_sheetDataEndTagStart < 0 || tag.Start < _sheetDataEndTagStart)) {
                                _indexedBodyHasPrefixedAttributes = true;
                            }
#endif
                            break;
                        }
                    }
                    for (int index = 0; index < count; index++) {
                        if (ByteRangesEqual(starts[index], lengths[index], nameStart, nameLength)) {
                            return false;
                        }
                    }
                    starts[count] = nameStart;
                    lengths[count] = nameLength;
                    count++;

                    while (position < tag.End && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (position >= tag.End || _buffer[position++] != (byte)'=') {
                        return false;
                    }
                    while (position < tag.End && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (position >= tag.End || _buffer[position] is not ((byte)'\"') and not ((byte)'\'')) {
                        return false;
                    }
                    byte quote = _buffer[position++];
                    int valueStart = position;
                    while (position < tag.End && _buffer[position] != quote) {
                        // Attribute and namespace comparisons below use raw bytes.
                        // Keep entity normalization with XmlReader for these values.
                        if (_buffer[position] is (byte)'<' or (byte)'&') {
                            return false;
                        }
                        position++;
                    }
                    if (position >= tag.End) {
                        return false;
                    }
                    int valueLength = position - valueStart;
                    position++;

                    if (AsciiEquals(nameStart, nameLength, "xmlns")) {
                        declaresDefaultNamespace = true;
                        declaresSpreadsheetNamespace =
                            AsciiEquals(valueStart, valueLength, SpreadsheetNamespace)
                            || AsciiEquals(valueStart, valueLength, StrictSpreadsheetNamespace);
                    }
                }
                return true;
            }

            private bool ValidateCanonicalNamespaceUsage(
                Utf8Tag tag,
                bool isRootStartTag,
                Span<int> namespacePrefixStarts,
                Span<int> namespacePrefixLengths,
                Span<int> namespaceUriStarts,
                Span<int> namespaceUriLengths,
                ref int namespacePrefixCount) {
                Span<int> usedPrefixStarts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> usedPrefixLengths = stackalloc int[MaximumFastXmlAttributes];
                Span<int> usedLocalStarts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> usedLocalLengths = stackalloc int[MaximumFastXmlAttributes];
                Span<int> usedNamespaceIndexes = stackalloc int[MaximumFastXmlAttributes];
                return ValidateCanonicalNamespaceUsage(tag, isRootStartTag, namespacePrefixStarts, namespacePrefixLengths,
                    namespaceUriStarts, namespaceUriLengths, ref namespacePrefixCount,
                    usedPrefixStarts, usedPrefixLengths, usedLocalStarts, usedLocalLengths, usedNamespaceIndexes);
            }

            private bool ValidateCanonicalNamespaceUsage(
                Utf8Tag tag,
                bool isRootStartTag,
                Span<int> namespacePrefixStarts,
                Span<int> namespacePrefixLengths,
                Span<int> namespaceUriStarts,
                Span<int> namespaceUriLengths,
                ref int namespacePrefixCount,
                Span<int> usedPrefixStarts,
                Span<int> usedPrefixLengths,
                Span<int> usedLocalStarts,
                Span<int> usedLocalLengths,
                Span<int> usedNamespaceIndexes) {
                int usedPrefixCount = 0;
                int position = tag.NameEnd;
                while (position < tag.End) {
                    while (position < tag.End && IsAsciiWhitespace(_buffer![position])) {
                        position++;
                    }
                    if (position >= tag.End || _buffer![position] == (byte)'/') {
                        break;
                    }

                    int nameStart = position;
                    int colon = -1;
                    while (position < tag.End && !IsAttributeNameTerminator(_buffer[position])) {
                        if (_buffer[position] == (byte)':') {
                            if (colon >= 0) {
                                return false;
                            }
                            colon = position;
                        }
                        position++;
                    }
                    int nameLength = position - nameStart;
                    while (position < tag.End && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (position >= tag.End || _buffer[position++] != (byte)'=') {
                        return false;
                    }
                    while (position < tag.End && IsAsciiWhitespace(_buffer[position])) {
                        position++;
                    }
                    if (position >= tag.End || _buffer[position] is not ((byte)'\"') and not ((byte)'\'')) {
                        return false;
                    }
                    byte quote = _buffer[position++];
                    int valueStart = position;
                    while (position < tag.End && _buffer[position] != quote) {
                        position++;
                    }
                    if (position >= tag.End) {
                        return false;
                    }
                    int valueLength = position - valueStart;
                    position++;

                    if (colon < 0) {
                        continue;
                    }

                    int prefixLength = colon - nameStart;
                    int localStart = colon + 1;
                    int localLength = nameStart + nameLength - localStart;
                    if (AsciiEquals(nameStart, prefixLength, "xmlns")) {
                        if (!isRootStartTag
                            || localLength == 0
                            || valueLength == 0
                            || AsciiEquals(localStart, localLength, "xml")
                            || AsciiEquals(localStart, localLength, "xmlns")
                            || AsciiEquals(valueStart, valueLength, XmlNamespace)
                            || AsciiEquals(valueStart, valueLength, XmlnsNamespace)
                            || namespacePrefixCount == namespacePrefixStarts.Length) {
                            return false;
                        }
                        // URI comparisons use original bytes. Leave XML attribute
                        // whitespace normalization to the authoritative reader.
                        for (int valueIndex = valueStart; valueIndex < valueStart + valueLength; valueIndex++) {
                            if (IsAsciiWhitespace(_buffer![valueIndex])) {
                                return false;
                            }
                        }
                        namespacePrefixStarts[namespacePrefixCount] = localStart;
                        namespacePrefixLengths[namespacePrefixCount] = localLength;
                        namespaceUriStarts[namespacePrefixCount] = valueStart;
                        namespaceUriLengths[namespacePrefixCount] = valueLength;
                        namespacePrefixCount++;
                        continue;
                    }

                    if (AsciiEquals(nameStart, prefixLength, "xml")) {
                        if (AsciiEquals(localStart, localLength, "space")
                            && !AsciiEquals(valueStart, valueLength, "default")
                            && !AsciiEquals(valueStart, valueLength, "preserve")) {
                            return false;
                        }
                        continue;
                    }
                    if (usedPrefixCount == usedPrefixStarts.Length) {
                        return false;
                    }
                    usedPrefixStarts[usedPrefixCount] = nameStart;
                    usedPrefixLengths[usedPrefixCount] = prefixLength;
                    usedLocalStarts[usedPrefixCount] = localStart;
                    usedLocalLengths[usedPrefixCount] = localLength;
                    usedPrefixCount++;
                }

                for (int usedIndex = 0; usedIndex < usedPrefixCount; usedIndex++) {
                    int boundNamespaceIndex = -1;
                    for (int namespaceIndex = 0; namespaceIndex < namespacePrefixCount; namespaceIndex++) {
                        if (ByteRangesEqual(
                                usedPrefixStarts[usedIndex],
                                usedPrefixLengths[usedIndex],
                                namespacePrefixStarts[namespaceIndex],
                                namespacePrefixLengths[namespaceIndex])) {
                            boundNamespaceIndex = namespaceIndex;
                            break;
                        }
                    }
                    if (boundNamespaceIndex < 0) {
                        return false;
                    }
                    for (int priorIndex = 0; priorIndex < usedIndex; priorIndex++) {
                        int priorNamespaceIndex = usedNamespaceIndexes[priorIndex];
                        if (ByteRangesEqual(
                                usedLocalStarts[usedIndex],
                                usedLocalLengths[usedIndex],
                                usedLocalStarts[priorIndex],
                                usedLocalLengths[priorIndex])
                            && ByteRangesEqual(
                                namespaceUriStarts[boundNamespaceIndex],
                                namespaceUriLengths[boundNamespaceIndex],
                                namespaceUriStarts[priorNamespaceIndex],
                                namespaceUriLengths[priorNamespaceIndex])) {
                            return false;
                        }
                    }
                    usedNamespaceIndexes[usedIndex] = boundNamespaceIndex;
                }
                return true;
            }

            private bool IsValidUnprefixedXmlName(int start, int end) {
                if (start >= end || !IsAsciiXmlNameStart(_buffer![start])) {
                    return false;
                }
                for (int index = start + 1; index < end; index++) {
                    byte value = _buffer![index];
                    if (value == (byte)':' || !IsAsciiXmlNameCharacter(value)) {
                        return false;
                    }
                }
                return true;
            }

            private bool IsValidXmlAttributeName(int start, int end) {
                if (start >= end || !IsAsciiXmlNameStart(_buffer![start])) {
                    return false;
                }
                bool sawColon = false;
                for (int index = start + 1; index < end; index++) {
                    byte value = _buffer![index];
                    if (value == (byte)':') {
                        if (sawColon
                            || index + 1 >= end
                            || !IsAsciiXmlNameStart(_buffer[index + 1])) {
                            return false;
                        }
                        sawColon = true;
                    } else if (!IsAsciiXmlNameCharacter(value)) {
                        return false;
                    }
                }
                return true;
            }

            private static bool IsAsciiXmlNameStart(byte value) =>
                value is >= (byte)'A' and <= (byte)'Z'
                or >= (byte)'a' and <= (byte)'z'
                or (byte)'_';

            private static bool IsAsciiXmlNameCharacter(byte value) =>
                IsAsciiXmlNameStart(value)
                || value is >= (byte)'0' and <= (byte)'9'
                or (byte)'.'
                or (byte)'-';

            private bool ByteRangesEqual(int firstStart, int firstLength, int secondStart, int secondLength) =>
                firstLength == secondLength
                && _buffer!.AsSpan(firstStart, firstLength).SequenceEqual(
                    _buffer.AsSpan(secondStart, secondLength));

            private bool ContainsOnlyAsciiWhitespace(int start, int end) {
                for (int index = start; index < end; index++) {
                    if (!IsAsciiWhitespace(_buffer![index])) {
                        return false;
                    }
                }
                return true;
            }
        }
    }
}
