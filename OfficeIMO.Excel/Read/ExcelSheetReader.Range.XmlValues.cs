using System.Data;
using System.Globalization;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Range-based read operations for <see cref="ExcelSheetReader"/>.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        private enum XmlDataReaderTargetKind : byte {
            None,
            Numeric,
            DateTime,
            Boolean,
            String
        }

        private enum XmlDataReaderPrimitiveKind : byte {
            None,
            Double,
            Decimal,
            CalendarDateSerial,
            ElapsedDateSerial,
            DateTime,
            Boolean
        }

        private object? ReadXmlCellValue(XmlReader cellReader) {
            return ReadXmlCellValue(cellReader, ReadXmlCellTypeAttribute(cellReader));
        }

        private object? ReadXmlCellValue(XmlReader cellReader, string? cellType, bool preserveDateSerial = false,
            XmlDataReaderTextBudget? textBudget = null, bool[]? storedValues = null, int ordinal = 0) {
            if (storedValues != null) storedValues[ordinal] = false;
            if (textBudget != null) {
                if (cellReader.IsEmptyElement) {
                    bool hasValueMetadata = cellType == "e" && cellReader.MoveToAttribute("vm");
                    if (hasValueMetadata) cellReader.MoveToElement();
                    else return null;
                }
                CellRaw boundedRaw = ReadXmlCellRaw(cellReader, 0, 0, ParseXmlCellKind(cellType),
                    readStyleIndex: true, textBudget: textBudget);
                if (storedValues != null) storedValues[ordinal] = HasStoredTypedValue(boundedRaw);
                object? value = preserveDateSerial ? ConvertRawForDataReader(boundedRaw) : ConvertRaw(boundedRaw).TypedValue;
                if (value is string text && !ReferenceEquals(text, boundedRaw.RawText)
                    && !ReferenceEquals(text, boundedRaw.InlineText) && !ReferenceEquals(text, boundedRaw.FormulaText)) {
                    // Shared strings and converter results need their own charge;
                    // the raw XML index or input text is not their retained size.
                    textBudget.Charge(text);
                }
                return value;
            }

            if (cellType == "e" && cellReader.GetAttribute("vm") != null) {
                var raw = ReadXmlCellRaw(cellReader, 0, 0, ParseXmlCellKind(cellType), readStyleIndex: true);
                if (storedValues != null) storedValues[ordinal] = HasStoredTypedValue(raw);
                return ConvertRaw(raw).TypedValue;
            }
            if (cellReader.IsEmptyElement) {
                return null;
            }
            if (_opt.DisplayText is { } display && !preserveDateSerial && _opt.CellValueConverter == null) {
                XmlCellKind displayKind = ParseXmlCellKind(cellType);
                if (CellKindCanUseDateStyle(displayKind) || displayKind == XmlCellKind.Date) {
                    XmlStyleAttribute displayStyle = ReadXmlStyleAttribute(cellReader);
                    if (displayStyle.Valid && display.IsFormatted(displayStyle.Index)) {
                        return ConvertRaw(ReadXmlCellRaw(cellReader, 0, 0, displayKind, readStyleIndex: true)).TypedValue;
                    }
                    if (!displayStyle.Present && (_displayRowStyle.HasValue || HasFormattedColumnStyles)
                        && ResolveInheritedDisplayStyle(_displayRowStyle, GetReferenceColumn(cellReader.GetAttribute("r"))) is uint inherited) {
                        CellRaw raw = ReadXmlCellRaw(cellReader, 0, 0, displayKind, readStyleIndex: true);
                        raw.StyleIndex = inherited;
                        return ConvertRaw(raw).TypedValue;
                    }
                }
            }
            if (preserveDateSerial && _opt.TreatDatesUsingNumberFormat
                && CellKindCanUseDateStyle(ParseXmlCellKind(cellType))
                && IsDateStyleAttribute(ReadXmlStyleAttribute(cellReader))) {
                CellRaw raw = ReadXmlCellRaw(cellReader, 0, 0, ParseXmlCellKind(cellType), readStyleIndex: true);
                if (storedValues != null) storedValues[ordinal] = HasStoredTypedValue(raw);
                return ConvertRawForDataReader(raw);
            }

            if (_opt.CellValueConverter == null && cellType == "s") {
                return ReadXmlSharedStringCellValue(cellReader, _opt.UseCachedFormulaResult);
            }

            if (_opt.CellValueConverter == null
                && (string.IsNullOrEmpty(cellType) || cellType == "n")) {
                return ReadXmlNumericCellValue(cellReader);
            }

            XmlCellKind cellKind = ParseXmlCellKind(cellType);
            if (_opt.CellValueConverter != null) {
                CellRaw raw = ReadXmlCellRaw(cellReader, 0, 0, cellKind, readStyleIndex: true);
                if (storedValues != null) storedValues[ordinal] = HasStoredTypedValue(raw);
                return ConvertRaw(raw).TypedValue;
            }

            bool useCachedFormulaResult = _opt.UseCachedFormulaResult;
            if (cellKind == XmlCellKind.SharedString) {
                return ReadXmlSharedStringCellValue(cellReader, useCachedFormulaResult);
            }

            bool numericAsDecimal = _opt.NumericAsDecimal;
            CultureInfo culture = _opt.Culture;
            bool useDateStyle = false;
            bool calendarStyle = false;
            if (_opt.TreatDatesUsingNumberFormat && CellKindCanUseDateStyle(cellKind)) {
                XmlStyleAttribute styleAttribute = ReadXmlStyleAttribute(cellReader);
                useDateStyle = IsDateStyleAttribute(styleAttribute);
                calendarStyle = useDateStyle && IsCalendarStyleAttribute(styleAttribute);
            }

            int depth = cellReader.Depth;
            string? rawText = null;
            string? inlineText = null;
            string? formulaText = null;
            bool hasNode = cellReader.Read();
            while (hasNode) {
                if (cellReader.NodeType == XmlNodeType.EndElement && cellReader.Depth == depth && cellReader.LocalName == "c") {
                    break;
                }

                if (IsXmlCellChildElement(cellReader, depth)) {
                    if (cellReader.LocalName == "v") {
                        if (useCachedFormulaResult) {
                            rawText = ReadXmlValueTextAndSkipCell(cellReader, depth);
                        } else {
                            rawText = ReadXmlValueText(cellReader);
                        }

                        if (useCachedFormulaResult) {
                            if (!numericAsDecimal
                                && !useDateStyle
                                && (cellKind == XmlCellKind.Default || cellKind == XmlCellKind.Number)
                                && (TryParseInvariantDouble(rawText, out double numericValue)
                                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out numericValue))) {
                                return numericValue;
                            }

                            if (TryConvertXmlRawText(cellKind, rawText, useDateStyle, calendarStyle, numericAsDecimal, culture, out object? fastValue)) {
                                return fastValue;
                            }
                        }

                        hasNode = true;
                        continue;
                    }

                    if (cellReader.LocalName == "f") {
                        formulaText = cellReader.ReadElementContentAsString();
                        if (!useCachedFormulaResult) {
                            SkipXmlElementContent(cellReader, depth);
                            return formulaText;
                        }

                        hasNode = true;
                        continue;
                    }

                    if (cellReader.LocalName == "is") {
                        inlineText = ReadXmlInlineString(cellReader);
                        hasNode = true;
                        continue;
                    }
                }

                hasNode = cellReader.Read();
            }

            if (formulaText != null && !useCachedFormulaResult) {
                return formulaText;
            }

            if (formulaText != null && rawText == null) {
                return formulaText;
            }

            if (cellKind == XmlCellKind.InlineString) {
                return inlineText;
            }

            if (cellKind == XmlCellKind.SharedString) {
                return TryParseSharedStringIndex(rawText, out int sstIndex) ? GetSharedString(sstIndex) : rawText;
            }

            if (cellKind == XmlCellKind.Boolean && rawText != null) {
                return BoxBoolean(ExcelBooleanCellText.IsTrue(rawText));
            }

            if (cellKind == XmlCellKind.Date && rawText != null) {
                return ExcelIsoDateText.TryParse(rawText, culture, DateTimeStyles.AssumeLocal, out var date)
                    ? date
                    : rawText;
            }

            if (cellKind == XmlCellKind.String) {
                return rawText != null ? Utilities.ExcelSanitizer.DecodeXString(rawText) : inlineText;
            }

            if (rawText == null) {
                return inlineText;
            }

            if (useDateStyle
                && (TryParseInvariantDouble(rawText, out double oa)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out oa))) {
                return DateOrSerial(oa, calendarStyle);
            }

            if (numericAsDecimal
                && TryParseExcelNumberAsDecimal(rawText, culture, out decimal decimalNumber)) {
                return decimalNumber;
            }

            return (TryParseInvariantDouble(rawText, out double number)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out number))
                ? number
                : rawText;
        }

        private object? ReadXmlNumericCellValue(XmlReader cellReader) {
            bool useCachedFormulaResult = _opt.UseCachedFormulaResult;
            bool numericAsDecimal = _opt.NumericAsDecimal;
            CultureInfo culture = _opt.Culture;
            XmlStyleAttribute style = _opt.TreatDatesUsingNumberFormat ? ReadXmlStyleAttribute(cellReader) : default;
            bool useDateStyle = IsDateStyleAttribute(style);
            bool calendarStyle = useDateStyle && IsCalendarStyleAttribute(style);

            int depth = cellReader.Depth;
            string? rawText = null;
            string? inlineText = null;
            string? formulaText = null;
            bool hasNode = cellReader.Read();
            while (hasNode) {
                if (cellReader.NodeType == XmlNodeType.EndElement && cellReader.Depth == depth && cellReader.LocalName == "c") {
                    break;
                }

                if (IsXmlCellChildElement(cellReader, depth)) {
                    if (cellReader.LocalName == "v") {
                        if (useCachedFormulaResult) {
                            if (TryReadXmlSimpleDoubleAndSkipCell(cellReader, depth, out double simpleNumber, out rawText)) {
                                if (useDateStyle) return DateOrSerial(simpleNumber, calendarStyle);
                                if (numericAsDecimal && TryConvertExcelNumberToDecimal(simpleNumber, out decimal simpleDecimal)) {
                                    return simpleDecimal;
                                }
                                return simpleNumber;
                            }
                        } else {
                            rawText = ReadXmlValueText(cellReader);
                        }

                        if (useCachedFormulaResult) {
                            if (!numericAsDecimal
                                && !useDateStyle
                                && (TryParseInvariantDouble(rawText, out double numericValue)
                                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out numericValue))) {
                                return numericValue;
                            }

                            if (useDateStyle
                                && (TryParseInvariantDouble(rawText, out double oa)
                                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out oa))) {
                                return DateOrSerial(oa, calendarStyle);
                            }

                            if (rawText == null) {
                                return null;
                            }

                            if (numericAsDecimal
                                && TryParseExcelNumberAsDecimal(rawText, culture, out decimal decimalNumber)) {
                                return decimalNumber;
                            }

                            return (TryParseInvariantDouble(rawText, out double number)
                                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out number))
                                ? number
                                : rawText;
                        }

                        hasNode = true;
                        continue;
                    }

                    if (cellReader.LocalName == "f") {
                        formulaText = cellReader.ReadElementContentAsString();
                        if (!useCachedFormulaResult) {
                            SkipXmlElementContent(cellReader, depth);
                            return formulaText;
                        }

                        hasNode = true;
                        continue;
                    }

                    if (cellReader.LocalName == "is") {
                        inlineText = ReadXmlInlineString(cellReader);
                        hasNode = true;
                        continue;
                    }
                }

                hasNode = cellReader.Read();
            }

            if (formulaText != null && !useCachedFormulaResult) {
                return formulaText;
            }

            if (formulaText != null && rawText == null) {
                return formulaText;
            }

            if (rawText == null) {
                return inlineText;
            }

            if (useDateStyle
                && (TryParseInvariantDouble(rawText, out double oaValue)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out oaValue))) {
                return DateOrSerial(oaValue, calendarStyle);
            }

            if (numericAsDecimal
                && TryParseExcelNumberAsDecimal(rawText, culture, out decimal rawDecimalNumber)) {
                return rawDecimalNumber;
            }

            return (TryParseInvariantDouble(rawText, out double rawNumber)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out rawNumber))
                ? rawNumber
                : rawText;
        }

        private bool ReadXmlBooleanValueAndSkipCell(XmlReader valueReader, int cellDepth, out string? rawText) {
            if (!TryReadXmlBufferedValueTextAndSkipCell(valueReader, cellDepth, out char[] buffer, out int length, out rawText)) {
                return ExcelBooleanCellText.IsTrue(rawText);
            }

            if (rawText == null) {
                return ExcelBooleanCellText.IsTrue(buffer.AsSpan(0, length));
            }

            return ExcelBooleanCellText.IsTrue(rawText);
        }

        private bool TryConvertXmlRawText(
            XmlCellKind cellKind,
            string? rawText,
            bool useDateStyle,
            bool calendarStyle,
            bool numericAsDecimal,
            CultureInfo culture,
            out object? value) {
            value = null;
            if (rawText == null) {
                return false;
            }

            switch (cellKind) {
                case XmlCellKind.SharedString:
                    value = TryParseSharedStringIndex(rawText, out int sstIndex) ? GetSharedString(sstIndex) : rawText;
                    return true;
                case XmlCellKind.Boolean:
                    value = BoxBoolean(ExcelBooleanCellText.IsTrue(rawText));
                    return true;
                case XmlCellKind.Date:
                    value = ExcelIsoDateText.TryParse(rawText, culture, DateTimeStyles.AssumeLocal, out var date)
                        ? date
                        : rawText;
                    return true;
                case XmlCellKind.String:
                    value = Utilities.ExcelSanitizer.DecodeXString(rawText);
                    return true;
                case XmlCellKind.InlineString:
                    return false;
            }

            if (useDateStyle
                && (TryParseInvariantDouble(rawText, out double oa)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out oa))) {
                value = DateOrSerial(oa, calendarStyle);
                return true;
            }

            if (numericAsDecimal
                && TryParseExcelNumberAsDecimal(rawText, culture, out decimal decimalNumber)) {
                value = decimalNumber;
                return true;
            }

            value = (TryParseInvariantDouble(rawText, out double number)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out number))
                ? number
                : rawText;
            return true;
        }

        private object? ReadXmlSharedStringCellValue(XmlReader cellReader, bool useCachedFormulaResult) {
            int depth = cellReader.Depth;
            string? rawText = null;
            string? formulaText = null;
            bool hasNode = cellReader.Read();
            while (hasNode) {
                if (cellReader.NodeType == XmlNodeType.EndElement && cellReader.Depth == depth && cellReader.LocalName == "c") {
                    break;
                }

                if (IsXmlCellChildElement(cellReader, depth)) {
                    if (cellReader.LocalName == "v") {
                        if (useCachedFormulaResult) {
                            return ReadXmlSharedStringTextAndSkipCell(cellReader, depth);
                        }

                        bool parsedSharedStringIndex = TryReadXmlSharedStringIndexValue(cellReader, out int sstIndex, out rawText);
                        hasNode = true;
                        continue;
                    }

                    if (cellReader.LocalName == "f") {
                        formulaText = cellReader.ReadElementContentAsString();
                        if (!useCachedFormulaResult) {
                            SkipXmlElementContent(cellReader, depth);
                            return formulaText;
                        }

                        hasNode = true;
                        continue;
                    }

                    if (cellReader.LocalName == "is") {
                        _ = ReadXmlInlineString(cellReader);
                        hasNode = true;
                        continue;
                    }
                }

                hasNode = cellReader.Read();
            }

            if (formulaText != null && !useCachedFormulaResult) {
                return formulaText;
            }

            if (formulaText != null && rawText == null) {
                return formulaText;
            }

            return TryParseSharedStringIndex(rawText, out int index) ? GetSharedString(index) : rawText;
        }

        private string? ReadXmlSharedStringTextAndSkipCell(XmlReader valueReader, int cellDepth) {
            if (!TryReadXmlBufferedValueTextAndSkipCell(valueReader, cellDepth, out char[] buffer, out int length, out string? rawText)) {
                return rawText;
            }

            if (rawText == null) {
                if (TryParseSharedStringIndex(buffer.AsSpan(0, length), out int parsed)) {
                    return GetSharedString(parsed);
                }

                rawText = new string(buffer, 0, length);
                return TryParseSharedStringIndex(rawText, out parsed)
                    ? GetSharedString(parsed)
                    : rawText;
            }

            return TryParseSharedStringIndex(rawText, out int index)
                ? GetSharedString(index)
                : rawText;
        }

        private static int ParsePositiveIntAttribute(ReadOnlySpan<char> value) {
            if (value.IsEmpty) {
                return 0;
            }

            ReadOnlySpan<char> text = value;
            int result = 0;
            for (int i = 0; i < text.Length; i++) {
                int digit = text[i] - '0';
                if ((uint)digit > 9U) {
                    return 0;
                }

                if (result > (int.MaxValue - digit) / 10) {
                    return 0;
                }

                result = (result * 10) + digit;
            }

            return result;
        }

    }
}
