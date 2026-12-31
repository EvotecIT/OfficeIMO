using System.Globalization;
using System.Data;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static partial class DirectDataSetWorkbookWriter {
            private static void WriteDirectValueCell(
                TextWriter writer,
                string rowReference,
                string cellReferencePrefix,
                object? value,
                string? styleAttribute,
                bool valueStyleColumn,
                DirectCellValueKind cellValueKind,
                bool useCellValueNumberFormats,
                Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy,
                ExcelDateSystem dateSystem,
                DirectSharedStringTable? sharedStrings) {
                if (valueStyleColumn) {
                    WriteCell(writer, rowReference, cellReferencePrefix, value, styleAttribute, valueStyleColumn, cellValueKind, useCellValueNumberFormats, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
                } else {
                    WriteCell(writer, rowReference, cellReferencePrefix, value, styleAttribute, cellValueKind, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
                }
            }

            internal static string? CreateStyleAttributeForValue(object? value, bool useCellValueNumberFormats) {
                switch (value) {
                    case DateTime:
                    case DateTimeOffset:
                        return useCellValueNumberFormats ? CellValueDateStyleAttribute : DateStyleAttribute;
                    case TimeSpan:
                        return useCellValueNumberFormats ? CellValueTimeStyleAttribute : TimeStyleAttribute;
#if NET6_0_OR_GREATER
                    case DateOnly:
                        return useCellValueNumberFormats ? CellValueDateStyleAttribute : DateStyleAttribute;
                    case TimeOnly:
                        return useCellValueNumberFormats ? CellValueTimeStyleAttribute : TimeStyleAttribute;
#endif
                    default:
                        return null;
                }
            }

            internal static string GetDateStyleAttribute(bool useCellValueNumberFormats)
                => useCellValueNumberFormats ? CellValueDateStyleAttribute : DateStyleAttribute;

            internal static string GetTimeStyleAttribute(bool useCellValueNumberFormats)
                => useCellValueNumberFormats ? CellValueTimeStyleAttribute : TimeStyleAttribute;

            private static void WriteCell(TextWriter writer, string rowReference, string cellReferencePrefix, object? value, string? styleAttribute, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, ExcelDateSystem dateSystem, DirectSharedStringTable? sharedStrings) {
                writer.Write(cellReferencePrefix);
                writer.Write(rowReference);
                writer.Write('"');
                if (styleAttribute != null) {
                    writer.Write(styleAttribute);
                }

                WriteCellValue(writer, value, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
            }

            private static void WriteCell(TextWriter writer, string rowReference, string cellReferencePrefix, object? value, string? styleAttribute, DirectCellValueKind cellValueKind, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, ExcelDateSystem dateSystem, DirectSharedStringTable? sharedStrings) {
                writer.Write(cellReferencePrefix);
                writer.Write(rowReference);
                writer.Write('"');
                if (styleAttribute != null) {
                    writer.Write(styleAttribute);
                }

                WriteCellValue(writer, value, cellValueKind, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
            }

            private static void WriteCell(TextWriter writer, string rowReference, string cellReferencePrefix, object? value, string? styleAttribute, bool useValueStyle, DirectCellValueKind cellValueKind, bool useCellValueNumberFormats, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, ExcelDateSystem dateSystem, DirectSharedStringTable? sharedStrings) {
                writer.Write(cellReferencePrefix);
                writer.Write(rowReference);
                writer.Write('"');
                string? effectiveStyleAttribute = styleAttribute ?? (useValueStyle ? CreateStyleAttributeForValue(value, useCellValueNumberFormats) : null);
                if (effectiveStyleAttribute != null) {
                    writer.Write(effectiveStyleAttribute);
                }

                if (useValueStyle) {
                    WriteCellValue(writer, value, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
                } else {
                    WriteCellValue(writer, value, cellValueKind, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
                }
            }

            private static void WriteCellValue(TextWriter writer, object? value, DirectCellValueKind cellValueKind, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, ExcelDateSystem dateSystem, DirectSharedStringTable? sharedStrings) {
                if (value == null || value == DBNull.Value) {
                    writer.Write(" t=\"str\"><v/></c>");
                    return;
                }

                switch (cellValueKind) {
                    case DirectCellValueKind.Formula:
                        if (value is DirectFormulaCellValue formulaValue) {
                            WriteFormulaCellValue(writer, formulaValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Object:
                        if (value is DirectTypedCellValue typedValue) {
                            WriteTypedCellValue(writer, typedValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.String:
                        if (value is string stringValue) {
                            WriteStringCellValue(writer, stringValue, sharedStrings);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Boolean:
                        if (value is bool boolValue) {
                            writer.Write(boolValue ? " t=\"b\"><v>1</v></c>" : " t=\"b\"><v>0</v></c>");
                            return;
                        }

                        break;
                    case DirectCellValueKind.DateTime:
                        if (value is DateTime dateTime) {
                            WriteDateTimeSerialCell(writer, dateTime, dateSystem);
                            return;
                        }

                        break;
                    case DirectCellValueKind.DateTimeOffset:
                        if (value is DateTimeOffset dateTimeOffset) {
                            WriteDateTimeOffsetCellValue(writer, dateTimeOffset, dateTimeOffsetWriteStrategy, dateSystem);
                            return;
                        }

                        break;
                    case DirectCellValueKind.TimeSpan:
                        if (value is TimeSpan timeSpan) {
                            WriteRawValueCell(writer, ExcelDateSystemConverter.ToSerial(timeSpan));
                            return;
                        }

                        break;
                    case DirectCellValueKind.Double:
                        if (value is double doubleValue) {
                            WriteRawValueCell(writer, doubleValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Float:
                        if (value is float floatValue) {
                            WriteRawValueCell(writer, floatValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Decimal:
                        if (value is decimal decimalValue) {
                            WriteRawValueCell(writer, decimalValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.SByte:
                        if (value is sbyte sbyteValue) {
                            WriteRawValueCell(writer, sbyteValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Byte:
                        if (value is byte byteValue) {
                            WriteRawValueCell(writer, byteValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Int16:
                        if (value is short shortValue) {
                            WriteRawValueCell(writer, shortValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.UInt16:
                        if (value is ushort ushortValue) {
                            WriteRawValueCell(writer, ushortValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Int32:
                        if (value is int intValue) {
                            WriteRawValueCell(writer, intValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.UInt32:
                        if (value is uint uintValue) {
                            WriteRawValueCell(writer, uintValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.Int64:
                        if (value is long longValue) {
                            WriteRawValueCell(writer, longValue);
                            return;
                        }

                        break;
                    case DirectCellValueKind.UInt64:
                        if (value is ulong ulongValue) {
                            WriteRawValueCell(writer, ulongValue);
                            return;
                        }

                        break;
#if NET6_0_OR_GREATER
                    case DirectCellValueKind.DateOnly:
                        if (value is DateOnly dateOnly) {
                            WriteDateTimeSerialCell(writer, dateOnly.ToDateTime(TimeOnly.MinValue), dateSystem);
                            return;
                        }

                        break;
                    case DirectCellValueKind.TimeOnly:
                        if (value is TimeOnly timeOnly) {
                            WriteRawValueCell(writer, ExcelDateSystemConverter.ToSerial(timeOnly.ToTimeSpan()));
                            return;
                        }

                        break;
#endif
                }

                WriteCellValue(writer, value, dateTimeOffsetWriteStrategy, dateSystem, sharedStrings);
            }

            internal static void WriteCellValue(TextWriter writer, object? value, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, ExcelDateSystem dateSystem, DirectSharedStringTable? sharedStrings) {
                switch (value) {
                    case null:
                    case DBNull:
                        writer.Write(" t=\"str\"><v/></c>");
                        return;
                    case DirectFormulaCellValue formulaValue:
                        WriteFormulaCellValue(writer, formulaValue);
                        return;
                    case DirectTypedCellValue typedValue:
                        WriteTypedCellValue(writer, typedValue);
                        return;
                    case string stringValue:
                        WriteStringCellValue(writer, stringValue, sharedStrings);
                        return;
                    case byte[] bytes:
                        WriteStringCellValue(writer, System.Convert.ToBase64String(bytes), sharedStrings);
                        return;
                    case bool boolValue:
                        writer.Write(boolValue ? " t=\"b\"><v>1</v></c>" : " t=\"b\"><v>0</v></c>");
                        return;
                    case DateTime dateTime:
                        WriteDateTimeSerialCell(writer, dateTime, dateSystem);
                        return;
                    case DateTimeOffset dateTimeOffset:
                        WriteDateTimeOffsetCellValue(writer, dateTimeOffset, dateTimeOffsetWriteStrategy, dateSystem);
                        return;
                    case TimeSpan timeSpan:
                        WriteRawValueCell(writer, ExcelDateSystemConverter.ToSerial(timeSpan));
                        return;
                    case double doubleValue:
                        WriteRawValueCell(writer, doubleValue);
                        return;
                    case float floatValue:
                        WriteRawValueCell(writer, floatValue);
                        return;
                    case decimal decimalValue:
                        WriteRawValueCell(writer, decimalValue);
                        return;
                    case sbyte sbyteValue:
                        WriteRawValueCell(writer, sbyteValue);
                        return;
                    case byte byteValue:
                        WriteRawValueCell(writer, byteValue);
                        return;
                    case short shortValue:
                        WriteRawValueCell(writer, shortValue);
                        return;
                    case ushort ushortValue:
                        WriteRawValueCell(writer, ushortValue);
                        return;
                    case int intValue:
                        WriteRawValueCell(writer, intValue);
                        return;
                    case uint uintValue:
                        WriteRawValueCell(writer, uintValue);
                        return;
                    case long longValue:
                        WriteRawValueCell(writer, longValue);
                        return;
                    case ulong ulongValue:
                        WriteRawValueCell(writer, ulongValue);
                        return;
#if NET6_0_OR_GREATER
                    case DateOnly dateOnly:
                        WriteDateTimeSerialCell(writer, dateOnly.ToDateTime(TimeOnly.MinValue), dateSystem);
                        return;
                    case TimeOnly timeOnly:
                        WriteRawValueCell(writer, ExcelDateSystemConverter.ToSerial(timeOnly.ToTimeSpan()));
                        return;
#endif
                    default:
                        WriteStringCell(writer, value.ToString() ?? string.Empty, validateLength: true);
                        return;
                }
            }

            internal static void WriteFormulaCellValue(TextWriter writer, string formula, bool calculateCell = false) {
                writer.Write(calculateCell ? "><f ca=\"1\">" : "><f>");
                WriteEscaped(writer, formula);
                writer.Write("</f></c>");
            }

            private static void WriteFormulaCellValue(TextWriter writer, DirectFormulaCellValue formula) {
                if (!string.IsNullOrEmpty(formula.FormulaXml)) {
                    writer.Write('>');
                    writer.Write(formula.FormulaXml);
                    if (formula.CachedValue != null) {
                        writer.Write("<v>");
                        WriteEscaped(writer, formula.CachedValue);
                        writer.Write("</v>");
                    }

                    writer.Write("</c>");
                    return;
                }

                WriteFormulaCellValue(writer, formula.Formula, formula.CalculateCell);
            }

            private static void WriteTypedCellValue(TextWriter writer, DirectTypedCellValue typed) {
                writer.Write(" t=\"");
                WriteEscaped(writer, typed.DataType);
                writer.Write("\">");
                if (!string.IsNullOrEmpty(typed.InlineStringXml)) {
                    writer.Write(typed.InlineStringXml);
                } else if (typed.Value != null) {
                    writer.Write("<v>");
                    WriteEscaped(writer, typed.Value);
                    writer.Write("</v>");
                } else {
                    writer.Write("<v/>");
                }

                writer.Write("</c>");
            }

            internal static void WriteStringCellValue(TextWriter writer, string value, DirectSharedStringTable? sharedStrings) {
                if (sharedStrings != null && sharedStrings.TryGetIndex(value, out int sharedStringIndex)) {
                    WriteSharedStringCell(writer, sharedStringIndex);
                } else {
                    WriteStringCell(writer, value, validateLength: true);
                }
            }

            internal static void WriteDateTimeOffsetCellValue(TextWriter writer, DateTimeOffset value, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, ExcelDateSystem dateSystem) {
                if (!TryGetDateTimeOffsetValue(value, dateTimeOffsetWriteStrategy, out DateTime dateTimeValue)) {
                    WriteStringCell(writer, CoerceValueHelper.FormatDateTimeOffsetText(value), validateLength: true);
                    return;
                }

                WriteDateTimeSerialCell(writer, dateTimeValue, dateSystem);
            }

            internal static bool TryGetDateTimeOffsetValue(DateTimeOffset value, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy, out DateTime convertedValue) {
                if (CoerceValueHelper.IsTextStrategy(dateTimeOffsetWriteStrategy)) {
                    convertedValue = default;
                    return false;
                }

                try {
                    if (value.UtcDateTime < ExcelMinimumSupportedDateTimeOffset) {
                        convertedValue = default;
                        return false;
                    }

                    convertedValue = dateTimeOffsetWriteStrategy(value);
                    _ = convertedValue.ToOADate();
                    return true;
                } catch (ArgumentException) {
                    convertedValue = default;
                    return false;
                } catch (OverflowException) {
                    convertedValue = default;
                    return false;
                }
            }

            /// <summary>
            /// Returns whether <see cref="WriteCellValue(TextWriter, object?, Func{DateTimeOffset, DateTime}, ExcelDateSystem, DirectSharedStringTable?)"/>
            /// writes the value as its <see cref="object.ToString"/> text.
            /// </summary>
            internal static bool WritesTextFallback(object value) => value switch {
                DBNull or DirectFormulaCellValue or DirectTypedCellValue or string or byte[] or bool or DateTime or DateTimeOffset
                    or TimeSpan or double or float or decimal or sbyte or byte or short or ushort or int or uint or long or ulong => false,
#if NET6_0_OR_GREATER
                DateOnly or TimeOnly => false,
#endif
                _ => true
            };

            /// <summary>Writes text whose length the caller has already validated as an inline string cell.</summary>
            internal static void WriteInlineStringCell(TextWriter writer, string text) => WriteStringCell(writer, text, validateLength: false);

            private static void WriteStringCell(TextWriter writer, string text, bool validateLength) {
                if (validateLength) {
                    CoerceValueHelper.ValidateSharedStringLength(text, "value");
                }

                if (text.Length == 0) {
                    writer.Write(" t=\"inlineStr\"><is><t/></is></c>");
                    return;
                }

                writer.Write(" t=\"inlineStr\"><is><t");
                if (NeedsPreserveSpace(text)) {
                    writer.Write(" xml:space=\"preserve\"");
                }

                writer.Write('>');
                WriteSanitizedEscaped(writer, text);
                writer.Write("</t></is></c>");
            }

            private static void WriteSharedStringCell(TextWriter writer, int sharedStringIndex) {
                if ((uint)sharedStringIndex < (uint)SharedStringCellCache.Length) {
                    string? cached = SharedStringCellCache[sharedStringIndex];
                    if (cached == null) {
                        cached = " t=\"s\"><v>" + InvariantNumberText.Get(sharedStringIndex) + "</v></c>";
                        SharedStringCellCache[sharedStringIndex] = cached;
                    }

                    writer.Write(cached);
                    return;
                }

                writer.Write(" t=\"s\"><v>");
                WriteInvariant(writer, sharedStringIndex);
                writer.Write("</v></c>");
            }

            internal static void WriteRawValueCell(TextWriter writer, double value) {
                if (TryWriteTwoDecimalRawValueCell(writer, value)) {
                    return;
                }

                if (double.IsNaN(value) || double.IsInfinity(value)) {
                    writer.Write(NonFiniteNumberErrorCell);
                    return;
                }

                writer.Write("><v>");
                WriteInvariant(writer, value);
                writer.Write("</v></c>");
            }

            // SpreadsheetML has no NaN or infinite number; Excel shows #NUM! for such a result.
            private const string NonFiniteNumberErrorCell = " t=\"e\"><v>" + ExcelSheet.NonFiniteNumberErrorText + "</v></c>";

            internal static void WriteDateTimeSerialCell(TextWriter writer, DateTime value, ExcelDateSystem dateSystem) {
#if NET7_0_OR_GREATER
                DateTime fastPathMinimum = dateSystem == ExcelDateSystem.NineteenFour
                    ? NineteenFourFastDateSerialMinimum
                    : NineteenHundredFastDateSerialMinimum;
                if (value >= fastPathMinimum) {
                    const long oaEpochDay = 693_593L;
                    const ulong millisecondsPerDay = 86_400_000UL;

                    long ticks = value.Ticks;
                    int daySerial = checked((int)((ticks / TimeSpan.TicksPerDay) - oaEpochDay));
                    if (dateSystem == ExcelDateSystem.NineteenFour) {
                        daySerial -= (int)ExcelDateSystemConverter.Date1904OffsetDays;
                    }

                    if (daySerial == 0) {
                        WriteRawValueCell(writer, ExcelDateSystemConverter.ToSerial(value, dateSystem));
                        return;
                    }

                    string daySerialText = InvariantNumberText.Get(daySerial);
                    long timeTicks = ticks % TimeSpan.TicksPerDay;
                    if (daySerialText.Length == 5 && timeTicks % TimeSpan.TicksPerMinute == 0) {
                        writer.Write("><v>");
                        writer.Write(daySerialText);
                        if (timeTicks != 0) writer.Write(MinuteFractions.Suffixes[checked((int)(timeTicks / TimeSpan.TicksPerMinute))]);
                        writer.Write("</v></c>");
                        return;
                    }

                    ulong millisecondsAfterMidnight = (ulong)(timeTicks / TimeSpan.TicksPerMillisecond);
                    ulong fraction = 0;
                    int fractionDigitCount = 0;
                    if (millisecondsAfterMidnight != 0) {
                        fractionDigitCount = 17 - daySerialText.Length;
                        ulong fractionScale = DecimalPowers[fractionDigitCount];
                        UInt128 scaledMilliseconds = (UInt128)millisecondsAfterMidnight * fractionScale;
                        fraction = (ulong)(scaledMilliseconds / millisecondsPerDay);
                        UInt128 remainder = scaledMilliseconds % millisecondsPerDay;
                        if (remainder * 2 >= millisecondsPerDay) {
                            fraction++;
                        }

                        if (fraction == fractionScale) {
                            daySerial++;
                            daySerialText = InvariantNumberText.Get(daySerial);
                            fraction = 0;
                        }
                    }

                    writer.Write("><v>");
                    writer.Write(daySerialText);
                    if (fraction != 0) {
                        Span<char> digits = stackalloc char[17];
                        for (int index = fractionDigitCount - 1; index >= 0; index--) {
                            digits[index] = (char)('0' + (fraction % 10));
                            fraction /= 10;
                        }

                        int digitCount = fractionDigitCount;
                        while (digitCount > 0 && digits[digitCount - 1] == '0') {
                            digitCount--;
                        }

                        writer.Write('.');
                        writer.Write(digits.Slice(0, digitCount));
                    }

                    writer.Write("</v></c>");
                    return;
                }
#endif
                WriteRawValueCell(writer, ExcelDateSystemConverter.ToSerial(value, dateSystem));
            }

#if NET7_0_OR_GREATER
            /// <summary>The fraction of a day for each whole minute after a five-digit day, created with the first time of day.</summary>
            private static class MinuteFractions {
                internal static readonly string[] Suffixes = CreateFiveDigitDayMinuteFractionSuffixes();
            }

            private static string[] CreateFiveDigitDayMinuteFractionSuffixes() {
                const int fractionDigitCount = 12;
                const ulong fractionScale = 1_000_000_000_000UL;
                const ulong millisecondsPerDay = 86_400_000UL;
                var suffixes = new string[24 * 60];
                suffixes[0] = string.Empty;
                Span<char> digits = stackalloc char[fractionDigitCount];
                for (int minute = 1; minute < suffixes.Length; minute++) {
                    ulong millisecondsAfterMidnight = (ulong)minute * 60_000UL;
                    UInt128 scaledMilliseconds = (UInt128)millisecondsAfterMidnight * fractionScale;
                    ulong fraction = (ulong)(scaledMilliseconds / millisecondsPerDay);
                    if ((scaledMilliseconds % millisecondsPerDay) * 2 >= millisecondsPerDay) {
                        fraction++;
                    }

                    for (int index = fractionDigitCount - 1; index >= 0; index--) {
                        digits[index] = (char)('0' + (fraction % 10));
                        fraction /= 10;
                    }

                    int digitCount = fractionDigitCount;
                    while (digits[digitCount - 1] == '0') {
                        digitCount--;
                    }
                    suffixes[minute] = "." + new string(digits.Slice(0, digitCount));
                }
                return suffixes;
            }
#endif

            /// <summary>Whether the shortest text of <paramref name="value"/> has at most two decimals; gives the value times 100.</summary>
#if NETCOREAPP3_0_OR_GREATER
            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
            private static bool TryGetTwoDecimalScaledValue(double value, out long scaledInteger) {
                const double minimumScaledValue = -9007199254740991D;
                const double maximumScaledValue = 9007199254740991D;
                scaledInteger = 0;
                if (value == 0D && BitConverter.DoubleToInt64Bits(value) < 0) {
                    return false;
                }

                double scaled = value * 100D;
                if (scaled < minimumScaledValue || scaled > maximumScaledValue) {
                    return false;
                }

                scaledInteger = (long)scaled;
                return scaled == scaledInteger && scaledInteger / 100D == value;
            }

            private static bool TryWriteTwoDecimalRawValueCell(TextWriter writer, double value) {
                if (!TryGetTwoDecimalScaledValue(value, out long scaledInteger)) {
                    return false;
                }

                writer.Write("><v>");
                ulong magnitude;
                if (scaledInteger < 0) {
                    writer.Write('-');
                    magnitude = (ulong)(-scaledInteger);
                } else {
                    magnitude = (ulong)scaledInteger;
                }

                WriteInvariant(writer, magnitude / 100UL);
                uint fraction = (uint)(magnitude % 100UL);
                if (fraction != 0) {
                    writer.Write('.');
                    writer.Write((char)('0' + (fraction / 10U)));
                    uint ones = fraction % 10U;
                    if (ones != 0) {
                        writer.Write((char)('0' + ones));
                    }
                }

                writer.Write("</v></c>");
                return true;
            }

            internal static void WriteRawValueCell(TextWriter writer, float value) {
                if (float.IsNaN(value) || float.IsInfinity(value)) {
                    writer.Write(NonFiniteNumberErrorCell);
                    return;
                }

                writer.Write("><v>");
                WriteInvariant(writer, value);
                writer.Write("</v></c>");
            }

            internal static void WriteRawValueCell(TextWriter writer, decimal value) {
                if (!ExcelExactNumber.FitsNumberCell(value)) {
                    WriteStringCell(writer, value.ToString(CultureInfo.InvariantCulture), validateLength: false);
                    return;
                }

                writer.Write("><v>");
                WriteInvariant(writer, value);
                writer.Write("</v></c>");
            }

            internal static void WriteRawValueCell(TextWriter writer, int value) {
                if (TryWriteCachedRawNonNegativeIntegerCell(writer, value)) {
                    return;
                }

                writer.Write("><v>");
                WriteInvariant(writer, value);
                writer.Write("</v></c>");
            }

            internal static void WriteRawValueCell(TextWriter writer, long value) {
                if (TryWriteCachedRawNonNegativeIntegerCell(writer, value)) {
                    return;
                }

                if (!ExcelExactNumber.FitsNumberCell(value)) {
                    WriteStringCell(writer, InvariantNumberText.Get(value), validateLength: false);
                    return;
                }

                writer.Write("><v>");
                WriteInvariant(writer, value);
                writer.Write("</v></c>");
            }

            internal static void WriteRawValueCell(TextWriter writer, ulong value) {
                if (TryWriteCachedRawNonNegativeIntegerCell(writer, value)) {
                    return;
                }

                if (!ExcelExactNumber.FitsNumberCell(value)) {
                    WriteStringCell(writer, InvariantNumberText.Get(value), validateLength: false);
                    return;
                }

                writer.Write("><v>");
                WriteInvariant(writer, value);
                writer.Write("</v></c>");
            }

            private static bool TryWriteCachedRawNonNegativeIntegerCell(TextWriter writer, int value) {
                var cache = RawNonNegativeIntegerCellCache;
                if ((uint)value >= (uint)cache.Length) {
                    return false;
                }

                writer.Write(cache[value] ?? CacheRawNonNegativeIntegerCell(cache, value));
                return true;
            }

            private static bool TryWriteCachedRawNonNegativeIntegerCell(TextWriter writer, long value) {
                var cache = RawNonNegativeIntegerCellCache;
                if ((ulong)value >= (ulong)cache.Length) {
                    return false;
                }

                writer.Write(cache[(int)value] ?? CacheRawNonNegativeIntegerCell(cache, (int)value));
                return true;
            }

            private static bool TryWriteCachedRawNonNegativeIntegerCell(TextWriter writer, ulong value) {
                var cache = RawNonNegativeIntegerCellCache;
                if (value >= (ulong)cache.Length) {
                    return false;
                }

                writer.Write(cache[(int)value] ?? CacheRawNonNegativeIntegerCell(cache, (int)value));
                return true;
            }

            // Entries are built on first use: filling all 65,536 up front cost a first small write several milliseconds.
            // Concurrent writers may build the same entry twice; both strings are identical.
            private static string CacheRawNonNegativeIntegerCell(string?[] cache, int value) =>
                cache[value] = "><v>" + InvariantNumberText.Get(value) + "</v></c>";

            private static void WriteInvariant(TextWriter writer, double value) {
#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[32];
                if (value.TryFormat(buffer, out int written, "R", CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(InvariantNumberText.Get(value));
            }

            private static void WriteColumnWidth(TextWriter writer, double value) {
#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[32];
                if (value.TryFormat(buffer, out int written, "0.###", CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(value.ToString("0.###", CultureInfo.InvariantCulture));
            }

            private static void WriteInvariant(TextWriter writer, float value) {
#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[32];
                if (value.TryFormat(buffer, out int written, "R", CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(InvariantNumberText.Get(value));
            }

            private static void WriteInvariant(TextWriter writer, decimal value) {
#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[32];
                if (value.TryFormat(buffer, out int written, provider: CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(value.ToString(CultureInfo.InvariantCulture));
            }

            private static void WriteInvariant(TextWriter writer, int value) {
                if (InvariantNumberText.TryGet(value, out string text)) {
                    writer.Write(text);
                    return;
                }

#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[16];
                if (value.TryFormat(buffer, out int written, provider: CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(value.ToString(CultureInfo.InvariantCulture));
            }

            private static void WriteInvariant(TextWriter writer, long value) {
                if (InvariantNumberText.TryGet(value, out string text)) {
                    writer.Write(text);
                    return;
                }

#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[32];
                if (value.TryFormat(buffer, out int written, provider: CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(value.ToString(CultureInfo.InvariantCulture));
            }

            private static void WriteInvariant(TextWriter writer, ulong value) {
                if (InvariantNumberText.TryGet(value, out string text)) {
                    writer.Write(text);
                    return;
                }

#if NET6_0_OR_GREATER
                Span<char> buffer = stackalloc char[32];
                if (value.TryFormat(buffer, out int written, provider: CultureInfo.InvariantCulture)) {
                    writer.Write(buffer.Slice(0, written));
                    return;
                }
#endif
                writer.Write(value.ToString(CultureInfo.InvariantCulture));
            }

            private static void WriteTextEntry(ExcelPackageArchive archive, string path, string text) {
                using var stream = archive.OpenEntry(path, CompressionLevel.Fastest);
#if NET6_0_OR_GREATER
                int byteCount = Utf8NoBom.GetByteCount(text);
                if (byteCount <= StackallocTextEntryByteLimit) {
                    Span<byte> stackBytes = stackalloc byte[byteCount];
                    int written = Utf8NoBom.GetBytes(text.AsSpan(), stackBytes);
                    stream.Write(stackBytes.Slice(0, written));
                    return;
                }
#endif
                byte[] bytes = Utf8NoBom.GetBytes(text);
                stream.Write(bytes, 0, bytes.Length);
            }

        }

    }
}
