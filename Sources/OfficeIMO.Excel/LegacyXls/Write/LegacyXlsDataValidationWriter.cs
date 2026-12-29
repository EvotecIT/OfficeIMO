using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.Xml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsDataValidationWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const uint AllowBlankFlag = 0x00000100;
        private const uint SuppressDropDownFlag = 0x00000200;
        private const uint ShowInputMessageFlag = 0x00040000;
        private const uint ShowErrorMessageFlag = 0x00080000;
        private const uint ExplicitListFlag = 0x00000080;

        /// <summary>Reports the rules that a .xls file can't hold. The others still guard their cells.</summary>
        /// <param name="sheet">The worksheet.</param>
        /// <param name="sheetIndex">Its zero-based position.</param>
        /// <param name="formulaNameIndex">The names its formulas may use.</param>
        /// <param name="omit">Gets the reason and the cells of a rule, or no cells when all rules are left out.</param>
        internal static void CheckRules(ExcelSheet sheet, int sheetIndex, LegacyXlsFormulaNameIndex formulaNameIndex, Action<string?, string?> omit) {
            if (!SupportsDataValidationCollection(GetWorksheetDataValidationCollection(sheet), out string? reason)) {
                omit(reason, null);
                return;
            }
            foreach (OfficeXmlNode validation in ReadRules(sheet)) {
                if (!TryCreateRule(validation, sheetIndex, formulaNameIndex, out _, out reason)) omit(reason, validation.Attribute("sqref"));
            }
        }

        /// <summary>Creates the records of the rules that a .xls file can hold: the collection first, or none without rules.</summary>
        internal static IReadOnlyList<(ushort Type, byte[] Payload)> CreateRecords(ExcelSheet sheet, int sheetIndex, LegacyXlsFormulaNameIndex formulaNameIndex) {
            var records = new List<(ushort, byte[])>();
            if (!SupportsDataValidationCollection(GetWorksheetDataValidationCollection(sheet), out _)) return records;
            foreach (OfficeXmlNode validation in ReadRules(sheet)) {
                if (TryCreateRule(validation, sheetIndex, formulaNameIndex, out DataValidationRule rule, out _)) {
                    records.Add((0x01be, BuildRulePayload(rule)));
                }
            }
            if (records.Count == 0) return records;

            using var stream = new MemoryStream();
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0xffffffff);
            WriteUInt32(stream, checked((uint)records.Count));
            records.Insert(0, (0x01b2, stream.ToArray()));
            return records;
        }

        /// <summary>
        /// The worksheet's rules in standard form; BIFF8 validation records hold references to other sheets, so the
        /// Office 2010 extension rules are written like the others.
        /// </summary>
        private static List<OfficeXmlNode> ReadRules(ExcelSheet sheet) {
            var rules = new List<OfficeXmlNode>();
            foreach ((OfficeXmlNode rule, bool extended) in ExcelSheet.EnumerateDataValidationRules(sheet.WorksheetMetadataRoot)) {
                rules.Add(extended ? ExcelSheet.ToStandardDataValidationForm(rule) : rule);
            }
            return rules;
        }

        private static OfficeXmlNode GetWorksheetDataValidationCollection(ExcelSheet sheet) =>
            sheet.WorksheetMetadataRoot.Child(Spreadsheet, "dataValidations");

        private static bool SupportsDataValidationCollection(OfficeXmlNode validations, out string? reason) {
            reason = null;
            if (validations.IsNone) return true;
            if (HasExtensionMetadata(validations)) {
                reason = "data validation extension metadata";
                return false;
            }

            if (ExcelBinaryMarkup.HasUnsupportedFeatureContent(validations)) {
                reason = "data validation markup content";
                return false;
            }

            foreach (OfficeXmlAttribute attribute in validations.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                    || !IsSupportedDataValidationCollectionAttribute(attribute.LocalName)) {
                    reason = "data validation collection metadata";
                    return false;
                }
            }

            return true;
        }

        private static bool IsSupportedDataValidationCollectionAttribute(string localName) {
            return string.Equals(localName, "count", StringComparison.Ordinal);
        }

        private static bool TryCreateRule(
            OfficeXmlNode validation,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            out DataValidationRule rule,
            out string? reason) {
            rule = default;
            reason = null;
            if (HasExtensionMetadata(validation)) {
                reason = "data validation extension metadata";
                return false;
            }

            string type = "none";
            string? comparison = null;
            string? errorStyle = null;
            string? reference = null;
            string? allowBlank = null;
            string? showDropDown = null;
            string? showInputMessage = null;
            string? showErrorMessage = null;
            string promptTitle = string.Empty;
            string errorTitle = string.Empty;
            string prompt = string.Empty;
            string error = string.Empty;
            foreach (OfficeXmlAttribute attribute in validation.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (attribute.NamespaceUri.Length != 0) {
                    reason = "data validation extension metadata";
                    return false;
                }

                switch (attribute.LocalName) {
                    case "type": type = attribute.Value; break;
                    case "operator": comparison = attribute.Value; break;
                    case "errorStyle": errorStyle = attribute.Value; break;
                    case "sqref": reference = attribute.Value; break;
                    case "allowBlank": allowBlank = attribute.Value; break;
                    case "showDropDown": showDropDown = attribute.Value; break;
                    case "showInputMessage": showInputMessage = attribute.Value; break;
                    case "showErrorMessage": showErrorMessage = attribute.Value; break;
                    case "promptTitle": promptTitle = Utilities.ExcelSanitizer.DecodeXString(attribute.Value); break;
                    case "errorTitle": errorTitle = Utilities.ExcelSanitizer.DecodeXString(attribute.Value); break;
                    case "prompt": prompt = Utilities.ExcelSanitizer.DecodeXString(attribute.Value); break;
                    case "error": error = Utilities.ExcelSanitizer.DecodeXString(attribute.Value); break;
                    default:
                        reason = attribute.LocalName == "imeMode" ? "data validation IME mode metadata" : "data validation metadata";
                        return false;
                }
            }

            if (!TryGetValidationTypeCode(type, out uint typeCode)) {
                reason = "data validation types outside the BIFF8 validation subset";
                return false;
            }

            if (!TryGetOperatorCode(comparison, out uint operatorCode)) {
                reason = "data validation operators outside the BIFF8 validation subset";
                return false;
            }

            if (!TryGetErrorStyleCode(errorStyle, out uint errorStyleCode)) {
                reason = "data validation error styles outside the BIFF8 validation subset";
                return false;
            }

            if (!TryReadFormula(validation, "formula1", out string formula1, out reason)
                || !TryReadFormula(validation, "formula2", out string formula2, out reason)) {
                return false;
            }

            if (!TryParseRanges(reference, out IReadOnlyList<CellRange> ranges, out reason)) {
                return false;
            }

            ushort anchorRow = ranges.Min(static range => range.FirstRow);
            ushort anchorColumn = ranges.Min(static range => range.FirstColumn);
            if (!TryEncodeFormula(type, formula1, required: type != "none", sheetIndex, formulaNameIndex, anchorRow, anchorColumn, out byte[] formula1Tokens, out reason)) {
                return false;
            }

            bool requiresSecondFormula = type != "none"
                && type != "list"
                && type != "custom"
                && comparison is "between" or "notBetween";
            if (!TryEncodeFormula(type, formula2, required: requiresSecondFormula, sheetIndex, formulaNameIndex, anchorRow, anchorColumn, out byte[] formula2Tokens, out reason)) {
                return false;
            }

            if (!SupportsTextPayloads(promptTitle, errorTitle, prompt, error, out reason)) {
                return false;
            }

            if (!SupportsRulePayloadLength(promptTitle, errorTitle, prompt, error, formula1Tokens, formula2Tokens, ranges.Count, out reason)) {
                return false;
            }

            rule = new DataValidationRule(
                typeCode,
                operatorCode,
                errorStyleCode,
                type == "list" && formula1Tokens[0] == 0x17,
                IsTrue(allowBlank),
                type == "list" && IsTrue(showDropDown),
                IsTrue(showInputMessage),
                IsTrue(showErrorMessage),
                promptTitle,
                errorTitle,
                prompt,
                error,
                formula1Tokens,
                formula2Tokens,
                ranges);
            return true;
        }

        private static bool IsTrue(string? value) => value != null && XmlConvert.ToBoolean(value);

        private static bool SupportsTextPayloads(string promptTitle, string errorTitle, string prompt, string error, out string? reason) {
            reason = null;
            long textPayloadLength = 0;
            foreach (string text in new[] { promptTitle, errorTitle, prompt, error }) {
                long unicodeByteCount = Encoding.Unicode.GetByteCount(text);
                if (text.Length > ushort.MaxValue || unicodeByteCount > ushort.MaxValue - 3L) {
                    reason = "data validation text payload lengths outside BIFF8 limits";
                    return false;
                }

                textPayloadLength += 3L + unicodeByteCount;
            }

            if (textPayloadLength > ushort.MaxValue - 14L) {
                reason = "data validation text payload lengths outside BIFF8 limits";
                return false;
            }

            return true;
        }

        private static bool SupportsRulePayloadLength(
            string promptTitle,
            string errorTitle,
            string prompt,
            string error,
            byte[] formula1Tokens,
            byte[] formula2Tokens,
            int rangeCount,
            out string? reason) {
            reason = null;
            long payloadLength = 4L
                + GetUnicodeStringPayloadLength(promptTitle)
                + GetUnicodeStringPayloadLength(errorTitle)
                + GetUnicodeStringPayloadLength(prompt)
                + GetUnicodeStringPayloadLength(error)
                + 4L + formula1Tokens.Length
                + 4L + formula2Tokens.Length
                + 2L + (8L * rangeCount);
            if (payloadLength > LegacyXlsWriter.BiffMaxRecordDataLength) {
                reason = "data validation record payload lengths outside BIFF8 limits";
                return false;
            }

            return true;
        }

        private static long GetUnicodeStringPayloadLength(string text) {
            return 3L + Encoding.Unicode.GetByteCount(text);
        }

        private static bool HasExtensionMetadata(OfficeXmlNode element) {
            foreach (OfficeXmlNode list in element.Children(Spreadsheet, "extLst")) {
                if (list.Child(Spreadsheet, "ext").Exists) return true;
            }
            return false;
        }

        private static bool TryReadFormula(OfficeXmlNode validation, string name, out string text, out string? reason) {
            reason = null;
            text = string.Empty;
            OfficeXmlNode formula = validation.Child(Spreadsheet, name);
            if (formula.IsNone) return true;

            if (formula.NextSiblingNamed(Spreadsheet, name).Exists) {
                string label = name == "formula1" ? "Formula1" : "Formula2";
                reason = $"data validation formulas with duplicate {label} elements";
                return false;
            }

            if (formula.FirstChild.Exists || formula.HasAttributes) {
                reason = "data validation formula metadata";
                return false;
            }

            text = Xlsb.Biff12.XlsbFutureFunctions.ExpandLongText(formula.InnerText);
            return true;
        }

        private static bool TryEncodeFormula(
            string type,
            string formula,
            bool required,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            ushort anchorRow,
            ushort anchorColumn,
            out byte[] tokens,
            out string? reason) {
            tokens = Array.Empty<byte>();
            reason = null;
            if (string.IsNullOrWhiteSpace(formula)) {
                if (required) {
                    reason = "data validation formulas are required for this validation type";
                    return false;
                }

                return true;
            }

            if (type == "list" && ExcelSheet.ReadRefusedListReason(formula) is { } refused) {
                reason = "drop-down lists that Excel refuses. " + refused;
                return false;
            }

            // The choices of a typed list are separated by NUL. A comma would be a part of one choice.
            if (type == "list" && Xlsb.Biff12.XlsbFutureFunctions.TryReadTextConstant(formula, out string choices)) {
                formula = "\"" + string.Join("\0", choices.Split(',').Select(static choice => choice.Trim())).Replace("\"", "\"\"") + "\"";
            }

            string? formulaReason;
            bool encoded = type == "list"
                ? LegacyXlsFormulaEncoder.TryEncodeListSourceWithRelativeReferenceAnchor(formula, formulaNameIndex, sheetIndex, anchorRow, anchorColumn, out tokens, out formulaReason)
                : LegacyXlsFormulaEncoder.TryEncodeWithRelativeReferenceAnchor(formula, formulaNameIndex, sheetIndex, anchorRow, anchorColumn, out tokens, out formulaReason);
            if (!encoded) {
                reason = "data validation formulas outside the native XLS formula subset: " + formulaReason;
                return false;
            }

            if (!SupportsRuleTokens(type == "list", tokens)) {
                reason = "data validation formulas with references that .xls rules can't hold, such as other workbooks, unions and intersections";
                return false;
            }

            if (tokens.Length > ushort.MaxValue) {
                reason = "data validation formula token payload lengths outside BIFF8 limits";
                return false;
            }

            return true;
        }

        /// <summary>
        /// Whether the tokens are among those a rule may have. Another sheet can only be the whole source of a list, as an area.
        /// </summary>
        private static bool SupportsRuleTokens(bool isList, byte[] tokens) {
            const int cell3d = 0x1a, area3d = 0x1b, cellError3d = 0x1c, areaError3d = 0x1d, externalName = 0x19;
            int first = tokens[0] >= 0x20 ? tokens[0] & 0x1f : 0;
            if (isList && first == area3d && tokens.Length == 11) return true;
            var scanned = new List<LegacyXlsFormulaTokenRecord>();
            BiffFormulaTokenScanner.ScanTokens(tokens, "DataValidation", null, null, 0, 0x01be, scanned);
            return scanned.All(static token => token.Token is not (0x0f or 0x10)
                && (token.Token < 0x20 || (token.Token & 0x1f) is not (0 or cell3d or area3d or cellError3d or areaError3d or externalName)));
        }

        private static bool TryParseRanges(string? sequenceOfReferences, out IReadOnlyList<CellRange> ranges, out string? reason) {
            ranges = Array.Empty<CellRange>();
            reason = null;
            if (string.IsNullOrWhiteSpace(sequenceOfReferences)) {
                reason = "data validation ranges";
                return false;
            }

            string[] parts = sequenceOfReferences!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0 || parts.Length > 432) {
                reason = "data validation range counts outside BIFF8 limits";
                return false;
            }

            var parsed = new List<CellRange>(parts.Length);
            foreach (string part in parts) {
                string rangeText = part.Replace("$", string.Empty);
                if (!ExcelA1.TryParseRangeCoordinates(rangeText,
                        out int firstRow, out int firstColumn,
                        out int lastRow, out int lastColumn)) {
                    if (!ExcelA1.TryParseCellReferenceCoordinates(rangeText,
                            out firstRow, out firstColumn)) {
                        reason = "data validation ranges";
                        return false;
                    }

                    lastRow = firstRow;
                    lastColumn = firstColumn;
                }

                if (firstRow < 1 || firstColumn < 1 || lastRow > 65536 || lastColumn > 256) {
                    reason = "data validation ranges outside BIFF8 worksheet limits";
                    return false;
                }

                parsed.Add(new CellRange(
                    checked((ushort)(firstRow - 1)),
                    checked((ushort)(lastRow - 1)),
                    checked((ushort)(firstColumn - 1)),
                    checked((ushort)(lastColumn - 1))));
            }

            ranges = parsed;
            return true;
        }

        private static byte[] BuildRulePayload(DataValidationRule rule) {
            using var stream = new MemoryStream();
            uint flags = rule.TypeCode
                | (rule.ErrorStyleCode << 4)
                | (rule.OperatorCode << 20);
            if (rule.ExplicitList) flags |= ExplicitListFlag;
            if (rule.AllowBlank) flags |= AllowBlankFlag;
            if (rule.SuppressDropDown) flags |= SuppressDropDownFlag;
            if (rule.ShowInputMessage) flags |= ShowInputMessageFlag;
            if (rule.ShowErrorMessage) flags |= ShowErrorMessageFlag;

            WriteUInt32(stream, flags);
            WriteUnicodeString(stream, rule.PromptTitle);
            WriteUnicodeString(stream, rule.ErrorTitle);
            WriteUnicodeString(stream, rule.Prompt);
            WriteUnicodeString(stream, rule.Error);
            WriteFormula(stream, rule.Formula1Tokens);
            WriteFormula(stream, rule.Formula2Tokens);
            WriteUInt16(stream, checked((ushort)rule.Ranges.Count));
            foreach (CellRange range in rule.Ranges) {
                WriteUInt16(stream, range.FirstRow);
                WriteUInt16(stream, range.LastRow);
                WriteUInt16(stream, range.FirstColumn);
                WriteUInt16(stream, range.LastColumn);
            }

            return stream.ToArray();
        }

        private static bool TryGetValidationTypeCode(string type, out uint code) {
            if (type == "none") code = 0x00;
            else if (type == "whole") code = 0x01;
            else if (type == "decimal") code = 0x02;
            else if (type == "list") code = 0x03;
            else if (type == "date") code = 0x04;
            else if (type == "time") code = 0x05;
            else if (type == "textLength") code = 0x06;
            else if (type == "custom") code = 0x07;
            else {
                code = 0;
                return false;
            }

            return true;
        }

        private static bool TryGetOperatorCode(string? value, out uint code) {
            if (value == null || value == "between") code = 0x00;
            else if (value == "notBetween") code = 0x01;
            else if (value == "equal") code = 0x02;
            else if (value == "notEqual") code = 0x03;
            else if (value == "greaterThan") code = 0x04;
            else if (value == "lessThan") code = 0x05;
            else if (value == "greaterThanOrEqual") code = 0x06;
            else if (value == "lessThanOrEqual") code = 0x07;
            else {
                code = 0;
                return false;
            }

            return true;
        }

        private static bool TryGetErrorStyleCode(string? value, out uint code) {
            if (value == null || value == "stop") code = 0x00;
            else if (value == "warning") code = 0x01;
            else if (value == "information") code = 0x02;
            else {
                code = 0;
                return false;
            }

            return true;
        }

        private static void WriteFormula(Stream stream, byte[] tokens) {
            WriteUInt16(stream, checked((ushort)tokens.Length));
            WriteUInt16(stream, 0);
            stream.Write(tokens, 0, tokens.Length);
        }

        private static void WriteUnicodeString(Stream stream, string text) {
            WriteUInt16(stream, checked((ushort)text.Length));
            stream.WriteByte(0x01);
            byte[] textBytes = Encoding.Unicode.GetBytes(text);
            stream.Write(textBytes, 0, textBytes.Length);
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
            stream.WriteByte((byte)((value >> 16) & 0xff));
            stream.WriteByte((byte)((value >> 24) & 0xff));
        }

        private readonly struct DataValidationRule {
            internal DataValidationRule(
                uint typeCode,
                uint operatorCode,
                uint errorStyleCode,
                bool explicitList,
                bool allowBlank,
                bool suppressDropDown,
                bool showInputMessage,
                bool showErrorMessage,
                string promptTitle,
                string errorTitle,
                string prompt,
                string error,
                byte[] formula1Tokens,
                byte[] formula2Tokens,
                IReadOnlyList<CellRange> ranges) {
                TypeCode = typeCode;
                OperatorCode = operatorCode;
                ErrorStyleCode = errorStyleCode;
                ExplicitList = explicitList;
                AllowBlank = allowBlank;
                SuppressDropDown = suppressDropDown;
                ShowInputMessage = showInputMessage;
                ShowErrorMessage = showErrorMessage;
                PromptTitle = promptTitle;
                ErrorTitle = errorTitle;
                Prompt = prompt;
                Error = error;
                Formula1Tokens = formula1Tokens;
                Formula2Tokens = formula2Tokens;
                Ranges = ranges;
            }

            internal uint TypeCode { get; }
            internal uint OperatorCode { get; }
            internal uint ErrorStyleCode { get; }
            internal bool ExplicitList { get; }
            internal bool AllowBlank { get; }
            internal bool SuppressDropDown { get; }
            internal bool ShowInputMessage { get; }
            internal bool ShowErrorMessage { get; }
            internal string PromptTitle { get; }
            internal string ErrorTitle { get; }
            internal string Prompt { get; }
            internal string Error { get; }
            internal byte[] Formula1Tokens { get; }
            internal byte[] Formula2Tokens { get; }
            internal IReadOnlyList<CellRange> Ranges { get; }
        }

        private readonly struct CellRange {
            internal CellRange(ushort firstRow, ushort lastRow, ushort firstColumn, ushort lastColumn) {
                FirstRow = firstRow;
                LastRow = lastRow;
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
            }

            internal ushort FirstRow { get; }
            internal ushort LastRow { get; }
            internal ushort FirstColumn { get; }
            internal ushort LastColumn { get; }
        }
    }
}
