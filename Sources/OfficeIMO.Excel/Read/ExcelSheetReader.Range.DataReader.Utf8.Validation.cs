using System.Xml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelUtf8RangeRowSource {
            private bool ValidateBufferedWorksheetXml(CancellationToken ct) {
                using var stream = CreateWorksheetXmlValidationStream(ct);
                try {
                    return ValidateWorksheetXmlStream(stream, ct);
                } catch (XmlException) when (_windowedPart ? stream is MemoryStream : stream.Length != _length) {
                    // Preserve original source line and column information for callers.
                    using Stream original = _windowedPart
                        ? OpenWindowedValidationStream(ct)
                        : new MemoryStream(_buffer!, 0, _length, writable: false, publiclyVisible: false);
                    return ValidateWorksheetXmlStream(original, ct);
                }
            }

            private bool ValidateWorksheetXmlStream(Stream stream, CancellationToken ct) {
                using XmlReader reader = OpenWorksheetXmlReader(stream);
                var namespaces = new IndexedWorksheetNamespaceValidator(_worksheetPrefixLength != 0);
                int nodesUntilCancellationCheck = 1024;
                ct.ThrowIfCancellationRequested();
                while (reader.Read()) {
                    if (--nodesUntilCancellationCheck == 0) {
                        ct.ThrowIfCancellationRequested();
                        nodesUntilCancellationCheck = 1024;
                    }
                    IndexedXmlNamespaceStatus status = namespaces.Observe(reader);
                    if (status == IndexedXmlNamespaceStatus.NeedsGeneralProjection) return false;
                    if (status == IndexedXmlNamespaceStatus.UnexpectedNamespace)
                        ThrowUnexpectedIndexedElementNamespace(reader.LocalName);
                }
                ct.ThrowIfCancellationRequested();
                return true;
            }

            private void ThrowUnexpectedIndexedElementNamespace(string localName) {
                throw new InvalidDataException(
                    $"Worksheet '{_owner._sheetName}' element '{localName}' must use a SpreadsheetML namespace.");
            }

            private bool TryIndexCell(
                ref int position,
                int cellIndex,
                Utf8CellKind kind,
                out bool sharedFormulaFollower,
                out bool hasCachedValue,
                out int valueStart,
                out int valueLength) {
                sharedFormulaFollower = false;
                hasCachedValue = false;
                valueStart = -1;
                valueLength = -1;
                while (TryReadNextTag(ref position, _length, out Utf8Tag tag)) {
                    if (tag.IsEnd && IsIndexedTag(tag) && LocalNameEquals(tag, "c")) {
                        return true;
                    }

                    if (!tag.IsEnd && IsIndexedTag(tag) && kind == Utf8CellKind.InlineString && LocalNameEquals(tag, "is")) {
                        return TryIndexSimpleInlineStringCell(ref position, tag, cellIndex);
                    }

                    bool selfBound = !tag.IsEnd && !IsIndexedTag(tag) && IsSelfBoundSpreadsheetTag(tag);
                    if (tag.IsEnd || (!IsIndexedTag(tag) && !selfBound) || (!LocalNameEquals(tag, "v") && !LocalNameEquals(tag, "f"))) {
                        return false;
                    }

                    if (tag.IsEmpty) {
                        if (cellIndex >= 0) {
                            if (LocalNameEquals(tag, "v")) {
                                _valueStarts![cellIndex] = tag.End;
                                _valueLengths![cellIndex] = 0;
                            } else {
                                EnsureFormulaMetadata();
                                _formulaStarts![cellIndex] = tag.End;
                                _formulaLengths![cellIndex] = 0;
                            }
                        }
                        if (LocalNameEquals(tag, "v")) {
                            hasCachedValue = true;
                            valueStart = tag.End;
                            valueLength = 0;
                        } else if (IsSharedFormulaTag(tag)) {
                            sharedFormulaFollower = true;
                        }
                        continue;
                    }

                    if (!TryReadNextTag(ref position, _length, out Utf8Tag endTag)
                        || !endTag.IsEnd
                        || (selfBound
                            ? !ByteRangesEqual(tag.NameStart, tag.NameEnd - tag.NameStart, endTag.NameStart, endTag.NameEnd - endTag.NameStart)
                            : !IsIndexedTag(endTag))
                        || !LocalNamesEqual(tag, endTag)
                        || ContainsByte(tag.End + 1, endTag.Start, (byte)'<')) {
                        return false;
                    }

                    int contentStart = tag.End + 1;
                    int contentLength = Math.Max(0, endTag.Start - contentStart);
                    if (cellIndex >= 0) {
                        if (LocalNameEquals(tag, "v")) {
                            _valueStarts![cellIndex] = contentStart;
                            _valueLengths![cellIndex] = contentLength;
                        } else {
                            EnsureFormulaMetadata();
                            _formulaStarts![cellIndex] = contentStart;
                            _formulaLengths![cellIndex] = contentLength;
                        }
                    }
                    if (LocalNameEquals(tag, "v")) {
                        hasCachedValue = true;
                        valueStart = contentStart;
                        valueLength = contentLength;
                    } else if (IsSharedFormulaTag(tag)
                               && !ContainsNonWhitespace(contentStart, endTag.Start)) {
                        sharedFormulaFollower = true;
                    }
                }

                return false;
            }

            private bool IsSharedFormulaTag(Utf8Tag tag) {
                if (!LocalNameEquals(tag, "f")
                    || !TryGetAttribute(tag, "t", out bool hasType, out int typeStart, out int typeLength)
                    || !hasType) {
                    return false;
                }

                if (AsciiEqualsIgnoreCase(typeStart, typeLength, "shared")) {
                    return true;
                }

                return ContainsByte(typeStart, typeStart + typeLength, (byte)'&')
                    && string.Equals(
                        DecodeXmlText(typeStart, typeLength),
                        "shared",
                        StringComparison.OrdinalIgnoreCase);
            }

            // The table does not change once it is loaded.
            private int _sharedStringCount = -1;

            private int ValidateIndexedCell(
                int rowIndex,
                int columnIndex,
                Utf8CellKind kind,
                int styleIndex,
                bool sharedFormulaFollower,
                bool hasCachedValue,
                int valueStart,
                int valueLength) {
                int validatedSharedStringIndex = -1;
                if (_isParallelIndexHelper
                    && (styleIndex >= 0 && !_owner.StylesLoaded || kind == Utf8CellKind.SharedString && !_owner._sst.IsLoaded)) {
                    // The sequential indexer resumes at this row and loads the part on its own thread.
                    throw new ParallelIndexRowDeferredException();
                }
                if (styleIndex >= 0 && kind == Utf8CellKind.SharedString && valueLength >= 0 && !_owner.StylesLoaded) _owner.LoadStylesBesideSharedStrings();
                if (styleIndex >= 0 && (uint)styleIndex >= (uint)_owner.Styles.CellFormatCount) {
                    string reference = ExcelA1.CellReference(rowIndex, columnIndex);
                    throw new InvalidDataException(
                        $"Worksheet '{_owner._sheetName}' cell {reference} references a missing cell style.");
                }

                // A shared-string cell without a value element holds no value.
                if (kind == Utf8CellKind.SharedString && valueLength >= 0) {
                    ReadOnlySpan<byte> value = _buffer!.AsSpan(valueStart, valueLength);
                    int sharedStringCount = _sharedStringCount;
                    if (sharedStringCount < 0) _sharedStringCount = sharedStringCount = _owner._sst.Count;
                    bool parsed = TryParseInt32(value, out int index);
                    if (!parsed) {
                        parsed = TryParseSharedStringIndex(
                            DecodeString(valueStart, valueLength),
                            out index);
                    }
                    if (!parsed || (uint)index >= (uint)sharedStringCount) {
                        string reference = ExcelA1.CellReference(rowIndex, columnIndex);
                        throw new InvalidDataException(
                            $"Worksheet '{_owner._sheetName}' cell {reference} references a missing shared string.");
                    }

                    validatedSharedStringIndex = index;
                }

                if (sharedFormulaFollower
                    && (!UseCachedFormulaResultForIndex || !hasCachedValue)) {
                    string reference = ExcelA1.CellReference(rowIndex, columnIndex);
                    throw new NotSupportedException(
                        $"Data-reader projection cannot safely expand the shared-formula follower " +
                        $"'{_owner._sheetName}'!{reference}. Read the workbook through ExcelDocument when resolved " +
                        "shared-formula text is required.");
                }

                return validatedSharedStringIndex;
            }
        }
    }
}
