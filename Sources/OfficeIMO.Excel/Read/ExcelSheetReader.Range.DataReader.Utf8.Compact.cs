namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelUtf8RangeRowSource {
            private bool TryCaptureRepeatedRowShape(Utf8Tag tag, int expectedRowIndex) {
                int cursor = tag.Start;
                if (!TryReadRepeatedRowPrefix(ref cursor, out int rowIndex)
                    || rowIndex != expectedRowIndex) {
                    return false;
                }

                int suffixLength = tag.End - cursor + 1;
                if (suffixLength <= 0) {
                    return false;
                }

                _repeatedRowSuffixStart = cursor;
                _repeatedRowSuffixLength = suffixLength;
                _repeatedRowIsEmpty = tag.IsEmpty;
                return true;
            }

            private bool TryReadRepeatedRowStartTag(
                ref int position,
                out Utf8Tag tag,
                out int rowIndex) {
                tag = default;
                rowIndex = 0;
                int start = position;
                int cursor = position;
                if (_repeatedRowSuffixStart < 0
                    || !TryReadRepeatedRowPrefix(ref cursor, out rowIndex)
                    || cursor > _length - _repeatedRowSuffixLength
                    || !_buffer!.AsSpan(cursor, _repeatedRowSuffixLength).SequenceEqual(
                        _buffer.AsSpan(_repeatedRowSuffixStart, _repeatedRowSuffixLength))) {
                    rowIndex = 0;
                    return false;
                }

                int end = cursor + _repeatedRowSuffixLength - 1;
                int prefix = _worksheetPrefixLength;
                tag = new Utf8Tag(
                    start,
                    end,
                    start + 1,
                    start + 4 + prefix,
                    start + 1 + prefix,
                    isEnd: false,
                    _repeatedRowIsEmpty);
                position = end + 1;
                return true;
            }

            private bool TryReadRepeatedRowPrefix(ref int cursor, out int rowIndex) {
                rowIndex = 0;
                int prefix = _worksheetPrefixLength;
                int name = cursor + 1 + prefix;
                if (cursor > _length - 9 - prefix
                    || _buffer![cursor] != (byte)'<'
                    || prefix != 0 && !_buffer.AsSpan(cursor + 1, prefix).SequenceEqual(
                        _buffer.AsSpan(_worksheetPrefixStart, prefix))
                    || _buffer[name] != (byte)'r'
                    || _buffer[name + 1] != (byte)'o'
                    || _buffer[name + 2] != (byte)'w'
                    || _buffer[name + 3] != (byte)' '
                    || _buffer[name + 4] != (byte)'r'
                    || _buffer[name + 5] != (byte)'='
                    || _buffer[name + 6] != (byte)'\"') {
                    return false;
                }

                cursor = name + 7;
                int referenceStart = cursor;
                while (cursor < _length && _buffer[cursor] is >= (byte)'0' and <= (byte)'9') {
                    cursor++;
                }
                int referenceLength = cursor - referenceStart;
                if (referenceLength == 0) {
                    return false;
                }

                rowIndex = ParsePositiveInt(_buffer, referenceStart, referenceLength);
                return rowIndex > 0;
            }

            private bool TryReadCompactCellStartTag(
                ref int position,
                ref int nextColumn,
                out Utf8Tag tag,
                out int columnIndex,
                out Utf8CellKind kind,
                out int styleIndex) {
                if (TryReadCanonicalCellStartTag(
                        ref position,
                        ref nextColumn,
                        out tag,
                        out columnIndex,
                        out kind,
                        out styleIndex)) {
                    return true;
                }

                tag = default;
                columnIndex = 0;
                kind = Utf8CellKind.Number;
                styleIndex = -1;
                int cursor = position;
                int nameLength = 1 + _worksheetPrefixLength;
                if (cursor > _length - nameLength - 2
                    || _buffer![cursor] != (byte)'<'
                    || _buffer[cursor + nameLength] != (byte)'c'
                    || !IsTagNameTerminator(_buffer[cursor + nameLength + 1])
                    || _worksheetPrefixLength != 0
                        && !_buffer.AsSpan(cursor + 1, _worksheetPrefixLength).SequenceEqual(
                            _buffer.AsSpan(_worksheetPrefixStart, _worksheetPrefixLength))) {
                    return false;
                }

                int start = cursor;
                cursor += nameLength + 1;
                int referenceStart = 0;
                int referenceLength = 0;
                int typeStart = 0;
                int typeLength = 0;
                bool hasReference = false;
                bool hasType = false;
                bool hasStyle = false;
                bool isEmpty = false;
                while (cursor < _length) {
                    int whitespaceStart = cursor;
                    while (cursor < _length && IsAsciiWhitespace(_buffer[cursor])) {
                        cursor++;
                    }
                    if (cursor >= _length) {
                        return false;
                    }
                    if (_buffer[cursor] == (byte)'>') {
                        break;
                    }
                    if (_buffer[cursor] == (byte)'/') {
                        cursor++;
                        if (cursor >= _length || _buffer[cursor] != (byte)'>') {
                            return false;
                        }
                        isEmpty = true;
                        break;
                    }
                    if (cursor == whitespaceStart) {
                        return false;
                    }

                    int attributeStart = cursor;
                    while (cursor < _length && !IsAttributeNameTerminator(_buffer[cursor])) {
                        cursor++;
                    }
                    int attributeLength = cursor - attributeStart;
                    if (attributeLength == 0) {
                        return false;
                    }
                    while (cursor < _length && IsAsciiWhitespace(_buffer[cursor])) {
                        cursor++;
                    }
                    if (cursor >= _length || _buffer[cursor++] != (byte)'=') {
                        return false;
                    }
                    while (cursor < _length && IsAsciiWhitespace(_buffer[cursor])) {
                        cursor++;
                    }
                    if (cursor >= _length || _buffer[cursor] is not ((byte)'\"') and not ((byte)'\'')) {
                        return false;
                    }
                    byte quote = _buffer[cursor++];
                    int valueStart = cursor;
                    while (cursor < _length && _buffer[cursor] != quote) {
                        if (_buffer[cursor] == (byte)'<') {
                            return false;
                        }
                        cursor++;
                    }
                    if (cursor >= _length) {
                        return false;
                    }
                    int valueLength = cursor - valueStart;
                    cursor++;

                    if (AsciiEquals(attributeStart, attributeLength, "r")) {
                        if (hasReference) {
                            return false;
                        }
                        hasReference = true;
                        referenceStart = valueStart;
                        referenceLength = valueLength;
                    } else if (AsciiEquals(attributeStart, attributeLength, "t")) {
                        if (hasType) {
                            return false;
                        }
                        hasType = true;
                        typeStart = valueStart;
                        typeLength = valueLength;
                    } else if (AsciiEquals(attributeStart, attributeLength, "s")) {
                        if (hasStyle) {
                            return false;
                        }
                        hasStyle = true;
                        if (!TryParseNonNegativeInt(_buffer, valueStart, valueLength, out styleIndex)) {
                            if (valueLength != 0) return false;
                            // Excel repairs an empty style to the default style; keep the cell unstyled.
                            ReportEmptyCellStyle(hasReference, referenceStart, referenceLength);
                            styleIndex = -1;
                        }
                    } else if (AsciiEquals(attributeStart, attributeLength, "xml:space")) {
                        // Some writers put xml:space on the cell. The general parser ignores it and
                        // keeps the full XML check for the sheet; this path does the same.
                        _sheetDataSupportsFastValidation = false;
                    } else {
                        return false;
                    }
                }

                if (cursor >= _length || _buffer[cursor] != (byte)'>') {
                    return false;
                }
                if (hasReference) {
                    columnIndex = ParseColumnIndex(_buffer, referenceStart, referenceLength);
                    if (columnIndex <= 0
                        && !TryResolveUnparsedCellColumn(referenceStart, referenceLength, nextColumn, out columnIndex)) {
                        return false;
                    }
                } else {
                    columnIndex = nextColumn;
                }
                if (hasType && !TryParseCellKind(typeStart, typeLength, out kind)) {
                    return false;
                }

                tag = new Utf8Tag(start, cursor, start + 1, start + nameLength + 1,
                    start + nameLength, isEnd: false, isEmpty);
                nextColumn = columnIndex + 1;
                position = cursor + 1;
                return true;
            }

            private bool TryIndexCanonicalDenseRow(
                ref int position,
                int rowIndex,
                int rowOffset,
                CancellationToken ct) {
                int nextColumn = 1;
                int previousColumn = 0;
                int cellsUntilCancellationCheck = 0;
#if NET8_0_OR_GREATER
                bool dateStylesEnabled = TreatDatesForIndex;
                Utf8ExplicitCellTagCacheEntry[]? tagCache = GetExplicitCellTagCache();
#endif
                while (position < _length) {
                    SkipWhitespaceInsideRow(ref position);
                    if (position <= _length - 6
                        && _buffer![position + 1] == (byte)'/'
                        && TryConsumeCompactRowEnd(ref position)) {
                        UpdateUsedBounds(rowIndex, previousColumn);
                        return true;
                    }

                    if (cellsUntilCancellationCheck-- == 0) {
                        ct.ThrowIfCancellationRequested();
                        cellsUntilCancellationCheck = 256;
                    }

#if NET8_0_OR_GREATER
                    int tagStart = position;
#endif
                    // Compact tags also accept r, s and t in any order, as several producers
                    // write them; anything richer keeps the general row parser.
                    int columnIndex = 0;
                    Utf8CellKind kind = Utf8CellKind.Number;
                    int styleIndex = -1;
                    bool isEmpty = false;
                    byte encodedKind = 0;
                    bool repeatedTag = false;
                    bool restyledTag = false;
#if NET8_0_OR_GREATER
                    if (tagCache != null && (uint)(nextColumn - _firstColumn) < (uint)_fieldCount) {
                        ref Utf8ExplicitCellTagCacheEntry cached = ref tagCache[nextColumn - _firstColumn];
                        if (cached.DateStylesEnabled == dateStylesEnabled && TryReadCachedCellStartTag(ref position, in cached)) {
                            repeatedTag = true;
                            columnIndex = nextColumn++;
                            kind = cached.Kind;
                            styleIndex = cached.StyleIndex;
                            isEmpty = cached.IsEmpty;
                            encodedKind = cached.EncodedKind;
                        } else if (TryReadRestyledCellStartTag(ref position, in cached, out int restyled)) {
                            restyledTag = true;
                            columnIndex = nextColumn++;
                            kind = cached.Kind;
                            styleIndex = restyled;
                            isEmpty = cached.IsEmpty;
                        }
                    }
#endif
                    if (!repeatedTag && !restyledTag) {
                        if (!TryReadCompactCellStartTag(
                                ref position,
                                ref nextColumn,
                                out Utf8Tag tag,
                                out columnIndex,
                                out kind,
                                out styleIndex)
                            || columnIndex <= previousColumn) {
                            return false;
                        }
                        isEmpty = tag.IsEmpty;
                    }
#if NET8_0_OR_GREATER
                    int tagEnd = position;
#endif

                    if (previousColumn == 0
                        && (_minimumCellColumn == int.MaxValue || columnIndex < _minimumCellColumn)) {
                        _minimumCellColumn = columnIndex;
                    }
                    previousColumn = columnIndex;
                    int ordinal = columnIndex - _firstColumn;
                    if ((uint)ordinal >= (uint)_fieldCount) {
                        return false;
                    }

                    int cellIndex = rowOffset + ordinal;
                    if (UsesSparseRows) ResetSparseCell(cellIndex);
                    bool sharedFormulaFollower = false;
                    bool hasCachedValue = false;
                    int valueStart = -1;
                    int valueLength = -1;
                    if (!isEmpty) {
                        int contentPosition = position;
                        if (!TryIndexCompactValueCell(
                                ref position,
                                cellIndex,
                                kind,
                                out hasCachedValue,
                                out valueStart,
                                out valueLength)
                            && !TryIndexCompactFormulaCell(
                                ref position,
                                cellIndex,
                                kind,
                                out hasCachedValue,
                                out valueStart,
                                out valueLength)) {
                            // Other element content uses the same cell indexer, and the same full
                            // XML check, as the general row parser.
                            _sheetDataSupportsFastValidation = false;
                            position = contentPosition;
                            if (!TryIndexCell(
                                    ref position,
                                    cellIndex,
                                    kind,
                                    out sharedFormulaFollower,
                                    out hasCachedValue,
                                    out valueStart,
                                    out valueLength)) {
                                return false;
                            }
                        }
                    }

                    // A cached tag already proved its style; shared-string indexes belong to each value.
                    if (!repeatedTag || kind == Utf8CellKind.SharedString || sharedFormulaFollower) {
                        int sharedStringIndex = ValidateIndexedCell(
                            rowIndex,
                            columnIndex,
                            kind,
                            styleIndex,
                            sharedFormulaFollower,
                            hasCachedValue,
                            valueStart,
                            valueLength);
                        if (sharedStringIndex >= 0) {
                            _valueStarts![cellIndex] = sharedStringIndex;
                            _valueLengths![cellIndex] = SharedStringIndexValueLength;
                        }
                    }
                    if (!repeatedTag) {
                        encodedKind = EncodeCellKind(kind, styleIndex);
#if NET8_0_OR_GREATER
                        if (tagCache != null && !restyledTag) {
                            CacheExplicitCellTag(ref tagCache[ordinal], tagStart, tagEnd, kind, styleIndex,
                                isEmpty, encodedKind, dateStylesEnabled);
                        }
#endif
                    }
                    _cellKinds![cellIndex] = encodedKind;
                }

                return false;
            }

            private bool TryReadCanonicalCellStartTag(
                ref int position,
                ref int nextColumn,
                out Utf8Tag tag,
                out int columnIndex,
                out Utf8CellKind kind,
                out int styleIndex) {
                tag = default;
                columnIndex = 0;
                kind = Utf8CellKind.Number;
                styleIndex = -1;

                int start = position;
                int cursor = start;
                if (TryReadCanonicalImplicitCellStartTag(
                        ref position,
                        ref nextColumn,
                        out tag,
                        out columnIndex,
                        out kind,
                        out styleIndex)) {
                    return true;
                }
                if (cursor > _length - 7
                    || _buffer![cursor] != (byte)'<'
                    || _buffer[cursor + 1] != (byte)'c'
                    || _buffer[cursor + 2] != (byte)' '
                    || _buffer[cursor + 3] != (byte)'r'
                    || _buffer[cursor + 4] != (byte)'='
                    || _buffer[cursor + 5] != (byte)'\"') {
                    return false;
                }

                cursor += 6;
                int parsedColumn = 0;
                int letterCount = 0;
                while (cursor < _length) {
                    byte current = _buffer[cursor];
                    int letter = current >= (byte)'A' && current <= (byte)'Z'
                        ? current - (byte)'A' + 1
                        : current >= (byte)'a' && current <= (byte)'z'
                            ? current - (byte)'a' + 1
                            : 0;
                    if (letter == 0) {
                        break;
                    }
                    if (parsedColumn > (int.MaxValue - letter) / 26) {
                        return false;
                    }
                    parsedColumn = (parsedColumn * 26) + letter;
                    letterCount++;
                    cursor++;
                }

                if (letterCount == 0 || cursor >= _length || _buffer[cursor] is < (byte)'0' or > (byte)'9') {
                    return false;
                }
                do {
                    cursor++;
                } while (cursor < _length && _buffer[cursor] is >= (byte)'0' and <= (byte)'9');
                if (cursor >= _length || _buffer[cursor++] != (byte)'\"') {
                    return false;
                }
                if (cursor >= _length) {
                    return false;
                }

                // Excel writes r, then s, then t; other attribute orders use the general tag parser.
                if (cursor <= _length - 6
                    && _buffer[cursor] == (byte)' '
                    && _buffer[cursor + 1] == (byte)'s'
                    && _buffer[cursor + 2] == (byte)'='
                    && _buffer[cursor + 3] == (byte)'\"') {
                    cursor += 4;
                    int styleStart = cursor;
                    while (cursor < _length && _buffer[cursor] is >= (byte)'0' and <= (byte)'9') {
                        cursor++;
                    }
                    if (cursor == styleStart
                        || cursor >= _length
                        || _buffer[cursor] != (byte)'\"'
                        || !TryParseNonNegativeInt(_buffer, styleStart, cursor - styleStart, out styleIndex)) {
                        return false;
                    }
                    cursor++;
                }
                if (cursor <= _length - 6
                    && _buffer[cursor] == (byte)' '
                    && _buffer[cursor + 1] == (byte)'t'
                    && _buffer[cursor + 2] == (byte)'='
                    && _buffer[cursor + 3] == (byte)'\"') {
                    cursor += 4;
                    int typeStart = cursor;
                    while (cursor < _length && _buffer[cursor] is >= (byte)'a' and <= (byte)'z' or >= (byte)'A' and <= (byte)'Z') {
                        cursor++;
                    }
                    if (cursor >= _length
                        || _buffer[cursor] != (byte)'\"'
                        || !TryParseCellKind(typeStart, cursor - typeStart, out kind)) {
                        return false;
                    }
                    cursor++;
                }

                bool isEmpty = false;
                if (cursor >= _length) {
                    return false;
                }
                if (_buffer[cursor] == (byte)'>') {
                    // The start tag ends here.
                } else if (_buffer[cursor] == (byte)'/'
                           && cursor + 1 < _length
                           && _buffer[cursor + 1] == (byte)'>') {
                    isEmpty = true;
                    cursor++;
                } else {
                    return false;
                }

                // A literal unqualified cell may still be indexed in a prefixed
                // worksheet, but its namespace and matching close need full XML proof.
                if (_worksheetPrefixLength != 0) _sheetDataSupportsFastValidation = false;
                columnIndex = parsedColumn;
                tag = new Utf8Tag(start, cursor, start + 1, start + 2, start + 1, isEnd: false, isEmpty);
                nextColumn = parsedColumn + 1;
                position = cursor + 1;
                return true;
            }

            private bool TryIndexCompactValueCell(
                ref int position,
                int cellIndex,
                Utf8CellKind kind,
                out bool hasCachedValue,
                out int valueStart,
                out int valueLength) {
                if (_prefixedCellTags != null) {
                    return TryIndexPrefixedCompactValueCell(
                        _prefixedCellTags, ref position, cellIndex, kind, out hasCachedValue, out valueStart, out valueLength);
                }
                hasCachedValue = false;
                valueStart = -1;
                valueLength = -1;
                if (_worksheetPrefixLength != 0) return false;
                int cursor = position;
                if (kind == Utf8CellKind.InlineString || !MatchesUtf8(cursor, "<v>"u8)) {
                    if (MatchesUtf8(cursor, "</c>"u8)) {
                        position = cursor + 4;
                        return true;
                    }
                    return kind == Utf8CellKind.InlineString && TryIndexCanonicalInlineStringCell(
                        ref position, cellIndex, out valueStart, out valueLength);
                }

                int contentStart = cursor + 3;
                int relativeEnd = _buffer!.AsSpan(contentStart, _length - contentStart).IndexOf((byte)'<');
                if (relativeEnd < 0) {
                    return false;
                }
                int valueEnd = contentStart + relativeEnd;
                if (!MatchesUtf8(valueEnd, "</v></c>"u8)) {
                    return false;
                }

                valueStart = contentStart;
                valueLength = valueEnd - contentStart;
                hasCachedValue = true;
                if (cellIndex >= 0) {
                    _valueStarts![cellIndex] = valueStart;
                    _valueLengths![cellIndex] = valueLength;
                }
                position = valueEnd + 8;
                return true;
            }

            /// <summary>
            /// Skips indentation between cells. The general row parser disables the fast sheet-data
            /// proof for such rows, so this path does the same and the full XML check still runs.
            /// </summary>
            private void SkipWhitespaceInsideRow(ref int position) {
                int cursor = position;
                while (cursor < _length && IsAsciiWhitespace(_buffer![cursor])) cursor++;
                if (cursor == position) return;
                _sheetDataSupportsFastValidation = false;
                position = cursor;
            }

            /// <summary>Recognizes an attribute-free row start tag in the worksheet's element prefix.</summary>
            private bool IsAttributeFreeRowTag(int position) =>
                _worksheetPrefixLength == 0 ? MatchesUtf8(position, "<row>"u8) : MatchesPrefixedCompactTag(position, "<row>"u8);

            /// <summary>Skips indentation between rows, which the general parser also ignores.</summary>
            private void SkipWhitespaceBetweenRows(ref int position) {
                int cursor = position;
                while (cursor < _length && IsAsciiWhitespace(_buffer![cursor])) cursor++;
                if (cursor < _length && _buffer![cursor] == (byte)'<') position = cursor;
            }

#if NET8_0_OR_GREATER
            // Static UTF-8 literals allow fixed-width comparisons of the canonical
            // tags while retaining the bounds checks needed for truncated documents.
            private bool MatchesUtf8(int start, ReadOnlySpan<byte> value) =>
                start >= 0
                && start <= _length - value.Length
                && _buffer!.AsSpan(start, value.Length).SequenceEqual(value);
#endif
        }
    }
}
