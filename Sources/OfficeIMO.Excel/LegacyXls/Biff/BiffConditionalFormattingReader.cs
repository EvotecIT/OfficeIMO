using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffConditionalFormattingReader {
        private const int CfExFIsCf12Offset = 12;
        private const int CfExNIdOffset = 16;
        private const int CfExNonCf12Offset = 18;
        private const int CfExNonCf12FixedSize = 8;
        private const int DxfN12ByteCountSize = 4;

        internal static bool TryReadHeader(byte[] payload, out ushort ruleCount, out ushort headerId, out IReadOnlyList<string> ranges) {
            ruleCount = 0;
            headerId = 0;
            ranges = Array.Empty<string>();
            if (payload.Length < 14) {
                return false;
            }

            ushort ccf = BiffRecordReader.ReadUInt16(payload, 0);
            headerId = (ushort)(BiffRecordReader.ReadUInt16(payload, 2) >> 1);
            if (ccf == 0 || ccf > 1024) {
                return false;
            }

            if (!TryReadCellRange(payload, 4, out string? enclosingRange)) {
                return false;
            }

            int sqrefOffset = 12;
            if (!TryReadRanges(payload, ref sqrefOffset, out ranges) || ranges.Count == 0) {
                ranges = new[] { enclosingRange! };
            }

            ruleCount = ccf;
            return true;
        }

        internal static bool TryReadExtension(
            byte[] payload,
            int recordOffset,
            string sheetName,
            bool matchedRule,
            out LegacyXlsConditionalFormattingExtensionRecord? extensionRecord,
            out ushort headerId,
            out ushort ruleIndex,
            out int? priority,
            out bool stopIfTrue,
            out bool hasUnprojectedFormatting) {
            extensionRecord = null;
            headerId = 0;
            ruleIndex = 0;
            priority = null;
            stopIfTrue = false;
            hasUnprojectedFormatting = false;
            if (!TryReadExtensionMetadata(
                payload,
                recordOffset,
                sheetName,
                matchedRule,
                out extensionRecord,
                out bool isCf12,
                out headerId,
                out ruleIndex,
                out priority,
                out stopIfTrue,
                out hasUnprojectedFormatting)) {
                return false;
            }

            if (isCf12) {
                return false;
            }

            if (!extensionRecord!.HeaderId.HasValue
                || !extensionRecord.RuleIndex.HasValue
                || !extensionRecord.StopIfTrue.HasValue) {
                return false;
            }

            return true;
        }

        private static bool TryReadExtensionMetadata(
            byte[] payload,
            int recordOffset,
            string sheetName,
            bool matchedRule,
            out LegacyXlsConditionalFormattingExtensionRecord? extensionRecord,
            out bool isCf12,
            out ushort headerId,
            out ushort ruleIndex,
            out int? priority,
            out bool stopIfTrue,
            out bool hasUnprojectedFormatting) {
            extensionRecord = null;
            isCf12 = false;
            headerId = 0;
            ruleIndex = 0;
            priority = null;
            stopIfTrue = false;
            hasUnprojectedFormatting = false;
            if (payload.Length < CfExNonCf12Offset || BiffRecordReader.ReadUInt16(payload, 0) != (ushort)BiffRecordType.CfEx) {
                return false;
            }

            isCf12 = BiffRecordReader.ReadUInt32(payload, CfExFIsCf12Offset) != 0;
            ushort? parsedHeaderId = null;
            ushort? parsedRuleIndex = null;
            bool? parsedStopIfTrue = null;
            int? inlineFormattingByteCount = null;
            if (!isCf12 && payload.Length >= CfExNonCf12Offset + CfExNonCf12FixedSize) {
                parsedHeaderId = BiffRecordReader.ReadUInt16(payload, CfExNIdOffset);
                int contentOffset = CfExNonCf12Offset;
                parsedRuleIndex = BiffRecordReader.ReadUInt16(payload, contentOffset);
                priority = BiffRecordReader.ReadUInt16(payload, contentOffset + 4);
                byte flags = payload[contentOffset + 6];
                parsedStopIfTrue = (flags & 0x02) != 0;
                bool hasInlineFormatting = payload[contentOffset + 7] != 0;
                if (hasInlineFormatting) {
                    int dxfOffset = contentOffset + CfExNonCf12FixedSize;
                    hasUnprojectedFormatting = true;
                    if (dxfOffset + DxfN12ByteCountSize <= payload.Length) {
                        uint byteCount = BiffRecordReader.ReadUInt32(payload, dxfOffset);
                        inlineFormattingByteCount = checked((int)byteCount);
                    }
                }
            }

            extensionRecord = new LegacyXlsConditionalFormattingExtensionRecord(
                sheetName,
                recordOffset,
                (ushort)BiffRecordType.CfEx,
                payload.Length,
                isCf12,
                parsedHeaderId,
                parsedRuleIndex,
                priority,
                parsedStopIfTrue,
                hasUnprojectedFormatting,
                matchedRule,
                inlineFormattingByteCount);

            if (isCf12 || !parsedHeaderId.HasValue || !parsedRuleIndex.HasValue || !parsedStopIfTrue.HasValue) {
                return true;
            }

            headerId = parsedHeaderId.Value;
            ruleIndex = parsedRuleIndex.Value;
            stopIfTrue = parsedStopIfTrue.Value;
            return true;
        }

        internal static bool TryReadRule(
            byte[] payload,
            LegacyXlsWorkbook workbook,
            int recordOffset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            IReadOnlyList<string> ranges,
            out LegacyXlsConditionalFormatting? conditionalFormatting) {
            return TryReadRule(payload, workbook, recordOffset, externSheets, externalReferences, sheetNames, definedNames, ranges, out conditionalFormatting, out _);
        }

        internal static bool TryReadRule(
            byte[] payload,
            LegacyXlsWorkbook workbook,
            int recordOffset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            IReadOnlyList<string> ranges,
            out LegacyXlsConditionalFormatting? conditionalFormatting,
            out BiffFormulaReadFailure? formulaFailure) {
            return TryReadRule(payload, workbook, recordOffset, externSheets, externalReferences, sheetNames, definedNames, ranges, out conditionalFormatting, out formulaFailure, out _);
        }

        internal static bool TryReadRule(
            byte[] payload,
            LegacyXlsWorkbook workbook,
            int recordOffset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            IReadOnlyList<string> ranges,
            out LegacyXlsConditionalFormatting? conditionalFormatting,
            out BiffFormulaReadFailure? formulaFailure,
            out bool hasInlineFormatting) {
            conditionalFormatting = null;
            formulaFailure = null;
            hasInlineFormatting = false;
            if (payload.Length < 6 || ranges.Count == 0) {
                return false;
            }

            byte conditionType = payload[0];
            byte comparisonOperator = payload[1];
            ushort formula1Length = BiffRecordReader.ReadUInt16(payload, 2);
            ushort formula2Length = BiffRecordReader.ReadUInt16(payload, 4);
            int formulaStart = payload.Length - formula1Length - formula2Length;
            if (formulaStart < 6 || formulaStart > payload.Length) {
                return false;
            }

            bool containsInlineFormatting = formulaStart > 6;
            LegacyXlsDifferentialFormat? differentialFormat = null;
            if (containsInlineFormatting
                && !BiffInlineDifferentialFormatReader.TryReadDxfN(
                    payload,
                    6,
                    formulaStart - 6,
                    workbook,
                    (ushort)BiffRecordType.Cf,
                    recordOffset,
                    out differentialFormat)) {
                hasInlineFormatting = true;
            }

            BiffFormulaAnchor.TryGetFirstRangeAnchor(ranges, out int formulaRow, out int formulaColumn);
            if (!TryReadFormula(payload, formulaStart, formula1Length, formulaRow, formulaColumn, externSheets, externalReferences, sheetNames, definedNames, out string? formula1, out formulaFailure)) {
                return false;
            }

            if (!TryReadFormula(payload, formulaStart + formula1Length, formula2Length, formulaRow, formulaColumn, externSheets, externalReferences, sheetNames, definedNames, out string? formula2, out formulaFailure)) {
                return false;
            }

            if (conditionType == 0x01) {
                if (!TryMapOperator(comparisonOperator, out LegacyXlsConditionalFormattingOperator @operator)
                    || string.IsNullOrWhiteSpace(formula1)) {
                    return false;
                }

                bool requiresSecondFormula = @operator == LegacyXlsConditionalFormattingOperator.Between
                    || @operator == LegacyXlsConditionalFormattingOperator.NotBetween;
                if (requiresSecondFormula && string.IsNullOrWhiteSpace(formula2)) {
                    return false;
                }

                conditionalFormatting = new LegacyXlsConditionalFormatting(
                    LegacyXlsConditionalFormattingType.CellIs,
                    @operator,
                    formula1!,
                    string.IsNullOrWhiteSpace(formula2) ? null : formula2,
                    ranges,
                    differentialFormat: differentialFormat);
                return true;
            }

            if (conditionType == 0x02) {
                if (string.IsNullOrWhiteSpace(formula1) || !string.IsNullOrWhiteSpace(formula2)) {
                    return false;
                }

                conditionalFormatting = new LegacyXlsConditionalFormatting(
                    LegacyXlsConditionalFormattingType.Formula,
                    null,
                    formula1!,
                    null,
                    ranges,
                    differentialFormat: differentialFormat);
                return true;
            }

            return false;
        }

        private static bool TryReadFormula(
            byte[] payload,
            int offset,
            ushort expressionLength,
            int formulaRow,
            int formulaColumn,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            out string? formula,
            out BiffFormulaReadFailure? formulaFailure) {
            formula = null;
            formulaFailure = null;
            if (expressionLength == 0) {
                return true;
            }

            if (offset < 0 || offset + expressionLength > payload.Length) {
                formulaFailure = BiffFormulaReadFailure.InvalidPayload("Conditional-formatting formula token stream is outside the record payload.");
                return false;
            }

            byte[] normalizedFormula = new byte[checked(expressionLength + 2)];
            normalizedFormula[0] = (byte)(expressionLength & 0x00ff);
            normalizedFormula[1] = (byte)(expressionLength >> 8);
            Buffer.BlockCopy(payload, offset, normalizedFormula, 2, expressionLength);
            return BiffFormulaTextReader.TryRead(
                normalizedFormula,
                0,
                formulaRow,
                formulaColumn,
                externSheets,
                externalReferences,
                sheetNames,
                definedNames,
                out formula,
                out formulaFailure);
        }

        private static bool TryReadRanges(byte[] payload, ref int offset, out IReadOnlyList<string> ranges) {
            ranges = Array.Empty<string>();
            if (offset + 2 > payload.Length) {
                return false;
            }

            ushort count = BiffRecordReader.ReadUInt16(payload, offset);
            offset += 2;
            if (count == 0 || count > 8192) {
                return false;
            }

            int expectedLength = checked(count * 8);
            if (offset + expectedLength > payload.Length) {
                return false;
            }

            var parsedRanges = new List<string>(count);
            for (int i = 0; i < count; i++) {
                if (!TryReadCellRange(payload, offset, out string? range)) {
                    return false;
                }

                parsedRanges.Add(range!);
                offset += 8;
            }

            ranges = parsedRanges;
            return true;
        }

        private static bool TryReadCellRange(byte[] payload, int offset, out string? range) {
            range = null;
            if (offset + 8 > payload.Length) {
                return false;
            }

            ushort firstRow = BiffRecordReader.ReadUInt16(payload, offset);
            ushort lastRow = BiffRecordReader.ReadUInt16(payload, offset + 2);
            ushort firstColumn = BiffRecordReader.ReadUInt16(payload, offset + 4);
            ushort lastColumn = BiffRecordReader.ReadUInt16(payload, offset + 6);
            if (lastRow < firstRow || lastColumn < firstColumn || firstColumn > 0x00ff || lastColumn > 0x00ff) {
                return false;
            }

            string start = ExcelA1.CellReference(firstRow + 1, firstColumn + 1);
            string end = ExcelA1.CellReference(lastRow + 1, lastColumn + 1);
            range = start == end ? start : start + ":" + end;
            return true;
        }

        private static bool TryMapOperator(byte value, out LegacyXlsConditionalFormattingOperator @operator) {
            switch (value) {
                case 0x01:
                    @operator = LegacyXlsConditionalFormattingOperator.Between;
                    return true;
                case 0x02:
                    @operator = LegacyXlsConditionalFormattingOperator.NotBetween;
                    return true;
                case 0x03:
                    @operator = LegacyXlsConditionalFormattingOperator.Equal;
                    return true;
                case 0x04:
                    @operator = LegacyXlsConditionalFormattingOperator.NotEqual;
                    return true;
                case 0x05:
                    @operator = LegacyXlsConditionalFormattingOperator.GreaterThan;
                    return true;
                case 0x06:
                    @operator = LegacyXlsConditionalFormattingOperator.LessThan;
                    return true;
                case 0x07:
                    @operator = LegacyXlsConditionalFormattingOperator.GreaterThanOrEqual;
                    return true;
                case 0x08:
                    @operator = LegacyXlsConditionalFormattingOperator.LessThanOrEqual;
                    return true;
                default:
                    @operator = LegacyXlsConditionalFormattingOperator.Equal;
                    return false;
            }
        }
    }
}
