using System.Globalization;
using OfficeIMO.SharedSource.IO;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Writes strongly typed values into the current package-native worksheet row.
        /// </summary>
        /// <remarks>
        /// XLS and XLSB store numeric cells as IEEE-754 doubles. Large integers and high-precision
        /// decimals may lose digits; write a string when every digit must be retained.
        /// </remarks>
        public sealed partial class ExcelTabularRowWriter {
            private readonly TextWriter _writer;
            private readonly ExcelTabularRowSink? _native;
            private readonly PooledUtf8TextWriter? _bufferedWriter;
            private readonly bool _includeCellReferences;
            private readonly string[] _cellReferencePrefixes;
            private readonly string?[]? _styleAttributes;
            private readonly bool[]? _valueStyleColumns;
            private readonly bool _useCellValueNumberFormats;
            private readonly Func<DateTimeOffset, DateTime> _dateTimeOffsetWriteStrategy;
            private readonly ExcelDateSystem _dateSystem;
            private readonly DirectDataSetWorkbookWriter.DirectSharedStringTable? _sharedStrings;
            private int _rowIndex;
            private int _columnIndex;
            private string _rowReference = string.Empty;

            private ExcelTabularRowWriter(
                TextWriter writer,
                int startRowIndex,
                bool includeCellReferences,
                string[] cellReferencePrefixes,
                string?[]? styleAttributes,
                bool[]? valueStyleColumns,
                bool useCellValueNumberFormats,
                Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy,
                ExcelDateSystem dateSystem,
                DirectDataSetWorkbookWriter.DirectSharedStringTable? sharedStrings,
                ExcelTabularStylePlan? declaredStyles, ExcelTabularRowSink? native = null) {
                _writer = writer;
                _native = native;
                _bufferedWriter = writer as PooledUtf8TextWriter;
#if NET8_0_OR_GREATER
                _utf8 = native == null ? _bufferedWriter : null;
#endif
                _rowIndex = startRowIndex;
                _includeCellReferences = includeCellReferences;
                _cellReferencePrefixes = cellReferencePrefixes;
                _styleAttributes = styleAttributes;
                _valueStyleColumns = valueStyleColumns;
                _useCellValueNumberFormats = useCellValueNumberFormats;
                _dateTimeOffsetWriteStrategy = dateTimeOffsetWriteStrategy;
                _dateSystem = dateSystem;
                _sharedStrings = sharedStrings;
                _declaredStyles = declaredStyles;
            }

            internal static ExcelTabularRowWriter Create(
                TextWriter writer,
                int startRowIndex,
                bool includeCellReferences,
                string[] cellReferencePrefixes,
                string?[]? styleAttributes,
                bool[]? valueStyleColumns,
                bool useCellValueNumberFormats,
                Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy,
                ExcelDateSystem dateSystem,
                object? sharedStrings,
                ExcelTabularStylePlan? declaredStyles = null) {
                return new ExcelTabularRowWriter(
                    writer,
                    startRowIndex,
                    includeCellReferences,
                    cellReferencePrefixes,
                    styleAttributes,
                    valueStyleColumns,
                    useCellValueNumberFormats,
                    dateTimeOffsetWriteStrategy,
                    dateSystem,
                    (DirectDataSetWorkbookWriter.DirectSharedStringTable?)sharedStrings,
                    declaredStyles);
            }

            internal static ExcelTabularRowWriter Create(ExcelTabularRowSink sink, int columnCount, bool includeHeaderRow,
                bool useCellValueNumberFormats, ExcelDateSystem dateSystem, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy) =>
                new(TextWriter.Null, includeHeaderRow ? 2 : 1, false, new string[columnCount], null, null,
                    useCellValueNumberFormats, dateTimeOffsetWriteStrategy, dateSystem, null, null, sink);

            internal void BeginRow() {
                _columnIndex = 0;
                _rowActive = true;
                _rowOpened = false;
                _rowStyle = _declaredStyles?.DefaultRowStyle;
                _nextCellStyle = null;
                if (!_includeCellReferences) return;
#if NET8_0_OR_GREATER
                if (_utf8 != null) {
                    _rowIndex.TryFormat(_rowDigits, out _rowDigitCount, default, CultureInfo.InvariantCulture);
                    return;
                }
#endif
                _rowReference = InvariantNumberText.Get(_rowIndex);
            }

            internal void ReleaseRow() => _rowActive = false;

            internal void EndRow() {
                if (_columnIndex != _cellReferencePrefixes.Length) {
                    throw new InvalidOperationException(
                        "The row writer produced " + _columnIndex.ToString(CultureInfo.InvariantCulture)
                        + " cells for " + _cellReferencePrefixes.Length.ToString(CultureInfo.InvariantCulture) + " headers.");
                }

                if (_native != null) _native.EndRow();
#if NET8_0_OR_GREATER
                else if (_utf8 != null) _utf8.WriteUtf8("</row>"u8);
#endif
                else _writer.Write("</row>");
                _rowActive = false;
                _rowIndex++;
            }

            /// <summary>Writes a text cell.</summary>
            /// <exception cref="ArgumentException">The text exceeds Excel's limit; the row keeps its position and any selected cell style.</exception>
            public ExcelTabularRowWriter Write(string? value) {
                // Reject before the cell starts so a caller that handles the error can continue the row.
                if (value != null) CoerceValueHelper.ValidateSharedStringLength(value, nameof(value));
#if NET8_0_OR_GREATER
                if (_utf8 != null && TryWriteUtf8Text(value)) return this;
#endif
                BeginCell();
                if (_native != null) _native.WriteText(value ?? string.Empty);
                else if (value == null) _writer.Write(" t=\"str\"><v/></c>");
                else DirectDataSetWorkbookWriter.WriteStringCellValue(_writer, value, _sharedStrings);
                return this;
            }

            /// <summary>Writes a Boolean cell.</summary>
            public ExcelTabularRowWriter Write(bool value) {
#if NET8_0_OR_GREATER
                if (_utf8 != null) {
                    WriteUtf8Cell(null, value ? " t=\"b\"><v>1</v></c>"u8 : " t=\"b\"><v>0</v></c>"u8);
                    return this;
                }
#endif
                BeginCell();
                if (_native != null) _native.WriteBoolean(value);
                else _writer.Write(value ? " t=\"b\"><v>1</v></c>" : " t=\"b\"><v>0</v></c>");
                return this;
            }

            /// <summary>Writes a date and time cell.</summary>
            public ExcelTabularRowWriter Write(DateTime value) {
#if NET8_0_OR_GREATER
                if (_utf8 != null) {
                    WriteUtf8DateTime(value);
                    return this;
                }
#endif
                BeginCell(DirectDataSetWorkbookWriter.GetDateStyleAttribute(_useCellValueNumberFormats));
                if (_native != null) _native.WriteNumber(ExcelDateSystemConverter.ToSerial(value, _dateSystem));
                else DirectDataSetWorkbookWriter.WriteDateTimeSerialCell(_writer, value, _dateSystem);
                return this;
            }

            /// <summary>Writes a date, time, and offset cell.</summary>
            public ExcelTabularRowWriter Write(DateTimeOffset value) {
                BeginCell(DirectDataSetWorkbookWriter.GetDateStyleAttribute(_useCellValueNumberFormats));
                if (_native == null) DirectDataSetWorkbookWriter.WriteDateTimeOffsetCellValue(_writer, value, _dateTimeOffsetWriteStrategy, _dateSystem);
                else if (DirectDataSetWorkbookWriter.TryGetDateTimeOffsetValue(value, _dateTimeOffsetWriteStrategy, out DateTime converted))
                    _native.WriteNumber(ExcelDateSystemConverter.ToSerial(converted, _dateSystem));
                else _native.WriteText(CoerceValueHelper.FormatDateTimeOffsetText(value));
                return this;
            }

            /// <summary>Writes a duration cell.</summary>
            public ExcelTabularRowWriter Write(TimeSpan value) { BeginCell(DirectDataSetWorkbookWriter.GetTimeStyleAttribute(_useCellValueNumberFormats)); if (_native != null) _native.WriteNumber(ExcelDateSystemConverter.ToSerial(value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, ExcelDateSystemConverter.ToSerial(value)); return this; }
            /// <summary>Writes a double-precision numeric cell.</summary>
            public ExcelTabularRowWriter Write(double value) {
#if NET8_0_OR_GREATER
                if (_utf8 != null) { WriteUtf8Number(value); return this; }
#endif
                BeginCell(); if (_native != null) _native.WriteNumber((double)(value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, value); return this; }
            /// <summary>Writes a single-precision numeric cell.</summary>
            public ExcelTabularRowWriter Write(float value) { BeginCell(); if (_native != null) _native.WriteNumber((double)(value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, value); return this; }
            /// <summary>Writes a decimal cell.</summary>
            public ExcelTabularRowWriter Write(decimal value) {
#if NET8_0_OR_GREATER
                if (_utf8 != null && ExcelExactNumber.FitsNumberCell(value)) { WriteUtf8Number(value); return this; }
#endif
                BeginCell(); if (_native != null) WriteNativeNumber(value); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, value); return this; }
            /// <summary>Writes a signed 8-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(sbyte value) { BeginCell(); if (_native != null) _native.WriteNumber((double)((int)value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, (int)value); return this; }
            /// <summary>Writes an unsigned 8-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(byte value) { BeginCell(); if (_native != null) _native.WriteNumber((double)((int)value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, (int)value); return this; }
            /// <summary>Writes a signed 16-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(short value) { BeginCell(); if (_native != null) _native.WriteNumber((double)((int)value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, (int)value); return this; }
            /// <summary>Writes an unsigned 16-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(ushort value) { BeginCell(); if (_native != null) _native.WriteNumber((double)((int)value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, (int)value); return this; }
            /// <summary>Writes a signed 32-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(int value) {
#if NET8_0_OR_GREATER
                if (_utf8 != null) { WriteUtf8Number(value); return this; }
#endif
                BeginCell(); if (_native != null) _native.WriteNumber((double)(value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, value); return this; }
            /// <summary>Writes an unsigned 32-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(uint value) { BeginCell(); if (_native != null) _native.WriteNumber((double)((long)value)); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, (long)value); return this; }
            /// <summary>Writes a signed 64-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(long value) {
#if NET8_0_OR_GREATER
                if (_utf8 != null && ExcelExactNumber.FitsNumberCell(value)) { WriteUtf8Number(value); return this; }
#endif
                BeginCell(); if (_native != null) WriteNativeNumber(value); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, value); return this; }
            /// <summary>Writes an unsigned 64-bit integer cell.</summary>
            public ExcelTabularRowWriter Write(ulong value) { BeginCell(); if (_native != null) WriteNativeNumber(value); else DirectDataSetWorkbookWriter.WriteRawValueCell(_writer, value); return this; }

            /// <summary>Writes a cell using the runtime value type. An <see cref="ExcelCellData"/> writes its formula, or else its value.</summary>
            public ExcelTabularRowWriter Write(object? value) {
                if (value is ExcelCellData cell) return cell.HasFormula && cell.Formula != null ? WriteFormula(cell.Formula) : Write(cell.Value);
                if (_native != null) return WriteNativeValue(value);
                if (value is string text) return Write(text);
                if (value is byte[] bytes) return Write(System.Convert.ToBase64String(bytes));
                if (value != null && value != DBNull.Value && DirectDataSetWorkbookWriter.WritesTextFallback(value)) {
                    // Other types are written as their text; check its length before the cell starts.
                    string fallback = value.ToString() ?? string.Empty;
                    CoerceValueHelper.ValidateSharedStringLength(fallback, nameof(value));
                    BeginCell();
                    DirectDataSetWorkbookWriter.WriteInlineStringCell(_writer, fallback);
                    return this;
                }

                BeginCell(value, useRuntimeStyle: true);
                DirectDataSetWorkbookWriter.WriteCellValue(_writer, value, _dateTimeOffsetWriteStrategy, _dateSystem, _sharedStrings);
                return this;
            }

            private const int MaximumFormulaLength = 8192;

            /// <summary>Writes a formula cell, such as <c>=B2*C2</c>. Excel calculates it when the workbook opens.</summary>
            /// <remarks>
            /// The cell has no result until then, as with a formula set on <see cref="ExcelCell"/> and not calculated. Formulas that
            /// spill over other cells or read another workbook need an <see cref="ExcelDocument"/>. In XLSB and XLS a formula can refer
            /// to a worksheet written later, and disposing the writer fails if that worksheet never comes. When one of those formats
            /// can't store a formula, <see cref="OfficeLossPolicy.Report"/> in <see cref="ExcelWriterOptions"/> or its save options
            /// writes a blank cell and lists it in the report.
            /// </remarks>
            /// <exception cref="ArgumentException">The formula is empty or longer than Excel allows; the row keeps its position.</exception>
            /// <exception cref="NotSupportedException">The formula spills or reads another workbook; the row keeps its position.</exception>
            /// <exception cref="OfficeConversionException">XLSB or XLS can't store the formula; the row keeps its position.</exception>
            public ExcelTabularRowWriter WriteFormula(string formula) {
                ArgumentException.ThrowIfNullOrWhiteSpace(formula);
                if (ExcelDocument.UsesAnotherWorkbook(formula)) {
                    throw new NotSupportedException("A row writer has no links to other workbooks. Set the formula on a cell of an ExcelDocument.");
                }
                if (ExcelFormulaSpills.IsDynamicArrayFormula(formula)) {
                    throw new NotSupportedException("A row writer cannot write a formula whose result may spill over other cells, as with UNIQUE(A1:A9)*2. Set the formula on a cell of an ExcelDocument.");
                }

                // The sanitizer shortens a longer formula instead of refusing it.
                ReadOnlySpan<char> expression = formula.AsSpan().Trim();
                if (expression[0] == '=') expression = expression.Slice(1);
                if (expression.Length > MaximumFormulaLength) {
                    throw new ArgumentException($"The formula is longer than the {MaximumFormulaLength} characters Excel allows.", nameof(formula));
                }
                string stored = Utilities.ExcelSanitizer.SanitizeFormula(formula, qualifyArrayFunctions: true,
                    definedName: static _ => null);
                if (string.IsNullOrWhiteSpace(stored)) throw new ArgumentException("The formula is empty.", nameof(formula));
                if (_native != null) {
                    EnsureActiveRow();
                    if (_columnIndex >= _cellReferencePrefixes.Length) ThrowTooManyCells();
                    byte[]? encoded = _native.EncodeFormula(stored, _rowIndex, _columnIndex + 1);
                    if (encoded == null) return WriteBlank();
                    BeginCell();
                    _native.WriteFormula(encoded);
                    return this;
                }
                BeginCell();
                DirectDataSetWorkbookWriter.WriteFormulaCellValue(_writer, stored);
                return this;
            }

            private void BeginCell(object? value = null, bool useRuntimeStyle = false) {
                BeginCellCore(useRuntimeStyle ? DirectDataSetWorkbookWriter.CreateStyleAttributeForValue(value, _useCellValueNumberFormats) : null);
            }

            private void BeginCell(string styleAttribute) {
                BeginCellCore(styleAttribute);
            }

            private void BeginCellCore(string? runtimeStyleAttribute) {
                EnsureActiveRow();
                if (_columnIndex >= _cellReferencePrefixes.Length) {
                    ThrowTooManyCells();
                }

                int columnIndex = _columnIndex++;
                OpenRow();
                if (_native != null) {
                    _native.BeginCell(columnIndex, runtimeStyleAttribute == null ? 0U : runtimeStyleAttribute switch {
                        " s=\"1\"" => 1U, " s=\"2\"" => 2U, " s=\"3\"" => 3U, " s=\"4\"" => 4U, _ => 0U
                    });
                    return;
                }
                WriteXmlCellStart(columnIndex, runtimeStyleAttribute);
            }

            private void WriteXmlCellStart(int columnIndex, string? runtimeStyleAttribute) {
                if (_includeCellReferences) {
                    WriteReferenceStart(_cellReferencePrefixes[columnIndex], "\"");
                } else {
                    _writer.Write("<c");
                }

                string? styleAttribute = ResolveCellStyle(columnIndex, runtimeStyleAttribute);
                if (styleAttribute != null) _writer.Write(styleAttribute);
            }

            private string? ResolveCellStyle(int columnIndex, string? runtimeStyleAttribute) {
                if (_declaredStyles != null) return GetDeclaredCellAttribute(columnIndex, runtimeStyleAttribute ?? _styleAttributes?[columnIndex]);
                string? styleAttribute = _styleAttributes?[columnIndex];
                if (styleAttribute == null && ((_valueStyleColumns?[columnIndex] ?? false) || runtimeStyleAttribute != null)) styleAttribute = runtimeStyleAttribute;
                return styleAttribute;
            }

            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
            private void ThrowTooManyCells() =>
                throw new InvalidOperationException(
                    "The row writer produced more than "
                    + _cellReferencePrefixes.Length.ToString(CultureInfo.InvariantCulture) + " cells.");

            private void WriteReferenceStart(string prefix, string suffix) {
#if NET8_0_OR_GREATER
                if (_utf8 != null) {
                    byte[] buffer = _utf8.ReserveUtf8(prefix.Length + _rowDigitCount + suffix.Length, out int start);
                    int position = WriteUtf8Reference(buffer, start, prefix);
                    position += Utf8Ascii(suffix, buffer, position);
                    _utf8.CommitUtf8(position - start);
                    return;
                }
#endif
                if (_bufferedWriter != null) {
                    _bufferedWriter.WriteFragments(prefix, _rowReference, suffix);
                } else {
                    _writer.Write(prefix);
                    _writer.Write(_rowReference);
                    _writer.Write(suffix);
                }
            }
        }

        private static partial class DirectDataSetWorkbookWriter {
            private static void WriteObjectRows(
                TextWriter writer,
                IDirectObjectRows rows,
                int startRowIndex,
                bool includeCellReferences,
                string[] cellReferencePrefixes,
                string?[]? styleAttributes,
                bool[]? valueStyleColumns,
                bool useCellValueNumberFormats,
                Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy,
                ExcelDateSystem dateSystem,
                DirectSharedStringTable? sharedStrings,
                CancellationToken ct,
                ExcelTabularStylePlan? declaredStyles = null) {
                var rowWriter = ExcelTabularRowWriter.Create(
                    writer,
                    startRowIndex,
                    includeCellReferences,
                    cellReferencePrefixes,
                    styleAttributes,
                    valueStyleColumns,
                    useCellValueNumberFormats,
                    dateTimeOffsetWriteStrategy,
                    dateSystem,
                    sharedStrings,
                    declaredStyles);
                rows.WriteRows(rowWriter, ct);
            }
        }
    }
}
