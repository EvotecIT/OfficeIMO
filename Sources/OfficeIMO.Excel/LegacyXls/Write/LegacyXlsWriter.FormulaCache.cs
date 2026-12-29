using OfficeIMO.Core.Internal.OpenXml;
using System.Globalization;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Write;

internal static partial class LegacyXlsWriter {
    /// <summary>Encodes only the cached result while retaining the original formula tokens and native group definitions.</summary>
    internal static IReadOnlyList<BiffRecord> EncodePreservedFormulaCache(OfficeXmlNode cell, SharedStringLookup sharedStrings, IReadOnlyList<BiffRecord> original,
        ExcelDateSystem dateSystem, IReadOnlyDictionary<uint, uint?>? names) {
        byte[] payload = original[0].Payload;
        if (original[0].Type != 0x0006 || payload.Length < 22) throw new InvalidDataException("A retained formula cache has no complete Formula record.");
        int count = BiffRecordReader.ReadUInt16(payload, 20);
        if (count > payload.Length - 22) throw new InvalidDataException("The retained Formula token range is truncated.");
        byte[] tokens = payload.Skip(22).Take(count).ToArray(), extra = payload.Skip(22 + count).ToArray();
        if (names?.Any(item => item.Key != item.Value) == true) BiffFormulaTokenScanner.RewriteNames(tokens, 0, tokens.Length, names);
        ushort row = BiffRecordReader.ReadUInt16(payload, 0), column = BiffRecordReader.ReadUInt16(payload, 2), style = BiffRecordReader.ReadUInt16(payload, 4);
        var converted = ConvertCachedFormulaCell(null, cell, sharedStrings, row, column, style, dateSystem, tokens, extra, null, null,
            ReadCellReference(cell) ?? string.Empty);
        using var output = new MemoryStream();
        WriteCellRecords(output, 0, new[] { converted }, new LegacyXlsSharedStringTable(Array.Empty<LegacyXlsSharedStringEntry>(), 0));
        var result = BiffRecordReader.ReadRecords(output.ToArray(), new()).ToList();
        result[0].Payload[14] = payload[14]; result[0].Payload[15] = payload[15];
        // The retained Array, Table and ShrFmla records come before the String record of a text result.
        int followUp = 1;
        bool stringContinuation = false;
        foreach (var record in original.Skip(1)) {
            if (record.Type == 0x0207) { stringContinuation = true; continue; }
            if (stringContinuation && record.Type == 0x003c) continue;
            stringContinuation = false; result.Insert(followUp++, record);
        }
        return result;
    }

        /// <summary>
        /// The formula cell with its cached result. A result BIFF8 can't hold is left out: the cell then has an empty result
        /// that Excel calculates when it opens the file.
        /// </summary>
        private static LegacyXlsCell ConvertCachedFormulaCell(
            ExcelSheet? sheet,
            OfficeXmlNode cell,
            SharedStringLookup sharedStrings,
            ushort row,
            ushort column,
            ushort styleIndex,
            ExcelDateSystem dateSystem,
            byte[] tokens,
            byte[] formulaExtraData,
            byte[]? arrayFormulaPayload,
            byte[]? sharedFormulaPayload,
            string address) {
            OfficeXmlNode valueNode = cell.Child(ViewNamespace, "v");
            string? dataType = ReadCellType(cell);
            string rawValue = ReadCellScalarText(valueNode);
            // A value element without text or a type is no result either.
            if (cell.Child(ViewNamespace, "is").IsNone && (valueNode.IsNone || dataType is null or "n" && string.IsNullOrWhiteSpace(rawValue)))
                return LegacyXlsCell.FormulaEmpty(row, column, styleIndex, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload);
            if (dataType == "b") {
                if (string.IsNullOrWhiteSpace(rawValue)) {
                    return OmitResult($"Native XLS saving requires a cached result for formula cell {address}. Enable formula evaluation before saving or save as .xlsx.");
                }

                bool value = rawValue == "1" || rawValue.Equals("true", StringComparison.OrdinalIgnoreCase);
                return LegacyXlsCell.FormulaBoolean(row, column, styleIndex, value, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload);
            }

            if (dataType is "str" or "s" or "inlineStr") {
                string text = LegacyXlsRichTextCellWriter.GetCellText(cell, sharedStrings, dataType, rawValue);
                EnsureSupportedFormulaTextLength(text, address);
                return LegacyXlsCell.FormulaText(
                    row,
                    column,
                    styleIndex,
                    text,
                    tokens,
                    formulaExtraData,
                    arrayFormulaPayload: arrayFormulaPayload,
                    sharedFormulaPayload: sharedFormulaPayload);
            }

            if (dataType == "e") {
                if (string.IsNullOrWhiteSpace(rawValue)) {
                    return OmitResult($"Native XLS saving requires a cached result for formula cell {address}. Enable formula evaluation before saving or save as .xlsx.");
                }

                if (ExcelErrorCode.TryGetCode(rawValue, out byte errorCode)) {
                    return LegacyXlsCell.FormulaError(row, column, styleIndex, errorCode, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload);
                }

                return OmitResult($"Native XLS saving does not support cached error result '{rawValue}' for formula cell {address}.");
            }

            if (dataType == "d") {
                if (string.IsNullOrWhiteSpace(rawValue)) {
                    return OmitResult($"Native XLS saving requires a cached result for formula cell {address}. Enable formula evaluation before saving or save as .xlsx.");
                }

                if (TryParseOpenXmlDateSerial(rawValue, dateSystem, out double serial)) {
                    return LegacyXlsCell.FormulaNumber(row, column, styleIndex, serial, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload);
                }

                return OmitResult($"Native XLS saving does not support cached date result '{rawValue}' for formula cell {address}.");
            }

            if ((dataType is "n" or null)
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                return LegacyXlsCell.FormulaNumber(row, column, styleIndex, number, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload);
            }

            return OmitResult($"Native XLS saving requires a numeric, Boolean, text, error, or date cached result for formula cell {address}. Enable formula evaluation before saving or save as .xlsx.");

            LegacyXlsCell OmitResult(string message) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.FormulaResult, sheet, message, address);
                return LegacyXlsCell.FormulaEmpty(row, column, styleIndex, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload);
            }
        }

}
