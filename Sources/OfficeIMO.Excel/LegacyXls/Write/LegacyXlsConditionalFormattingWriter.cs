using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsConditionalFormattingWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string Spreadsheet2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

        internal static bool SupportsWorksheetConditionalFormatting(
            ExcelSheet sheet,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsFontTable fontTable,
            out string? reason) {
            string? failure = null;
            LegacyXlsFontTable.PaletteState palette = fontTable.SavePalette();
            bool supported = sheet.ReadWorksheetObject(worksheet => {
                // Recognize the active conditional-format extension so XLS export can report the unsupported rules.
                // The worksheet scan does not enter unrelated extensions or compatibility branches.
                foreach (OfficeXmlNode extensionList in worksheet.Children(Spreadsheet, "extLst")) {
                    foreach (OfficeXmlNode extension in extensionList.Children(Spreadsheet, "ext")) {
                        OfficeXmlNode group = extension.Child(Spreadsheet2010, "conditionalFormattings");
                        if (group.Child(Spreadsheet2010, "conditionalFormatting").IsNone) continue;
                        failure = "Office 2010 conditional formatting extension rules";
                        return false;
                    }
                }

                int headerId = 1;
                foreach (var (formatting, rules) in ReadRulesByPriority(worksheet)) {
                    if (!TryCreateBlocks(formatting, rules, headerId, sheetIndex, formulaNameIndex, fontTable, out List<ConditionalFormattingBlock> created, out failure)) {
                        return false;
                    }
                    headerId += created.Count;
                }
                return true;
            });
            // Rules that are left out need no colors.
            if (!supported) fontTable.RestorePalette(palette);
            reason = failure;
            return supported;
        }

        internal static IReadOnlyList<ConditionalFormattingBlock> CreateBlocks(
            ExcelSheet sheet,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsFontTable fontTable) =>
            sheet.ReadWorksheetObject(worksheet => {
                var blocks = new List<ConditionalFormattingBlock>();
                int headerId = 1;
                foreach (var (formatting, rules) in ReadRulesByPriority(worksheet)) {
                    if (TryCreateBlocks(formatting, rules, headerId, sheetIndex, formulaNameIndex, fontTable, out List<ConditionalFormattingBlock> created, out _)) {
                        blocks.AddRange(created);
                        headerId += created.Count;
                    }
                }
                return blocks;
            });

        /// <summary>
        /// Readers without the CFEX priorities of Excel 2007 apply rules in file order, so the first rules come first. A range whose
        /// rules stand between those of others comes more than once, each time with its next rules. The file stores priorities up to
        /// 65535. When one is missing or higher, all rules are numbered in their order, only in the file.
        /// </summary>
        private static List<(OfficeXmlNode Formatting, List<(OfficeXmlNode Node, int Priority)> Rules)> ReadRulesByPriority(OfficeXmlNode worksheet) {
            var result = new List<(OfficeXmlNode Formatting, List<(OfficeXmlNode Node, int Priority)> Rules)>();
            var ordered = worksheet.Children(Spreadsheet, "conditionalFormatting").ToList()
                .SelectMany(static formatting => formatting.Children(Spreadsheet, "cfRule").ToList().DefaultIfEmpty(),
                    static (formatting, rule) => (Formatting: formatting, Rule: rule))
                .OrderBy(static entry => ReadPriority(entry.Rule)).ToList();
            bool renumber = ordered.Any(static entry => entry.Rule.Exists && ReadPriority(entry.Rule) > ushort.MaxValue);
            int number = 0;
            foreach (var (formatting, rule) in ordered) {
                if (result.Count == 0 || !result[result.Count - 1].Formatting.Equals(formatting)) result.Add((formatting, new List<(OfficeXmlNode Node, int Priority)>()));
                if (rule.Exists) result[result.Count - 1].Rules.Add((rule, renumber ? ++number : ReadPriority(rule)));
            }
            return result;
        }

        private static int ReadPriority(OfficeXmlNode rule) => rule.Int32Attribute("priority") is int priority and > 0 ? priority : int.MaxValue;

        /// <summary>Encodes one range's rules. A BIFF8 header takes three rules, so more of them repeat the header for the same range.</summary>
        private static bool TryCreateBlocks(
            OfficeXmlNode conditionalFormatting,
            IReadOnlyList<(OfficeXmlNode Node, int Priority)> rules,
            int firstHeaderId,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsFontTable fontTable,
            out List<ConditionalFormattingBlock> blocks,
            out string? reason) {
            const int maximumRules = 3;
            const int maximumHeaderId = 0x7FFF;
            blocks = new List<ConditionalFormattingBlock>();
            reason = null;
            if (firstHeaderId + (rules.Count - 1) / maximumRules > maximumHeaderId) {
                reason = "conditional formatting rule counts outside BIFF8 limits";
                return false;
            }

            if (conditionalFormatting.BooleanAttribute("pivot") == true) {
                reason = "conditional formatting pivot metadata";
                return false;
            }

            if (HasExtensionMetadata(conditionalFormatting)) {
                reason = "conditional formatting extension metadata";
                return false;
            }

            if (!SupportsConditionalFormattingMetadata(conditionalFormatting)) {
                reason = "conditional formatting metadata";
                return false;
            }

            if (!TryParseRanges(conditionalFormatting.Attribute("sqref"), out IReadOnlyList<CellRange> ranges, out reason)) {
                return false;
            }

            var payloads = new List<byte[]>();
            var extensionPayloadList = new List<byte[]>();
            int ruleCount = 0;
            foreach (var (rule, priority) in rules) {
                if (payloads.Count == maximumRules) {
                    blocks.Add(CreateBlock(firstHeaderId + blocks.Count, ranges, payloads, extensionPayloadList));
                    payloads = new List<byte[]>();
                    extensionPayloadList = new List<byte[]>();
                }

                if (!TryCreateRulePayload(rule, priority, ranges, checked((ushort)(firstHeaderId + blocks.Count)), checked((ushort)payloads.Count), sheetIndex, formulaNameIndex, fontTable, out byte[]? rulePayload, out byte[]? extensionPayload, out reason)) {
                    return false;
                }

                payloads.Add(rulePayload!);
                if (extensionPayload != null) {
                    extensionPayloadList.Add(extensionPayload);
                }

                ruleCount++;
            }

            if (ruleCount == 0 || ruleCount > ushort.MaxValue) {
                reason = "conditional formatting rule counts outside BIFF8 limits";
                return false;
            }

            blocks.Add(CreateBlock(firstHeaderId + blocks.Count, ranges, payloads, extensionPayloadList));
            return true;
        }

        private static ConditionalFormattingBlock CreateBlock(int headerId, IReadOnlyList<CellRange> ranges, List<byte[]> payloads, List<byte[]> extensionPayloads) {
            CellRange enclosingRange = GetEnclosingRange(ranges);
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)payloads.Count));
            WriteUInt16(stream, checked((ushort)(headerId << 1)));
            WriteCellRange(stream, enclosingRange);
            WriteUInt16(stream, checked((ushort)ranges.Count));
            foreach (CellRange range in ranges) {
                WriteCellRange(stream, range);
            }

            return new ConditionalFormattingBlock(stream.ToArray(), payloads, extensionPayloads);
        }

        private static bool TryCreateRulePayload(
            OfficeXmlNode rule,
            int priority,
            IReadOnlyList<CellRange> ranges,
            ushort headerId,
            ushort ruleIndex,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsFontTable fontTable,
            out byte[]? payload,
            out byte[]? extensionPayload,
            out string? reason) {
            payload = null;
            extensionPayload = null;
            reason = null;

            OfficeXmlNode format = default;
            if (rule.HasAttribute("dxfId")) {
                if (rule.UInt32Attribute("dxfId") is not uint formatId || formatId >= fontTable.DifferentialFormats.Count) {
                    reason = "conditional formatting differential formats";
                    return false;
                }
                format = fontTable.DifferentialFormats[(int)formatId];
            }
            if (!LegacyXlsDifferentialFormatWriter.TryCreatePayload(format, fontTable, out byte[] formatPayload, out reason)) return false;

            if (!SupportsConditionalFormattingRuleMetadata(rule)) {
                reason = "conditional formatting rule metadata";
                return false;
            }

            var formulas = new List<string>();
            foreach (OfficeXmlNode formula in rule.Children()) {
                if (!formula.Is(Spreadsheet, "formula")) {
                    reason = "conditional formatting visual or extension payloads";
                    return false;
                }
                if (!SupportsConditionalFormattingFormulaMetadata(formula)) {
                    reason = "conditional formatting formula metadata";
                    return false;
                }
                formulas.Add(formula.InnerText);
            }

            string type = rule.Attribute("type") ?? "cellIs";
            byte conditionType;
            byte comparisonOperator;
            bool requiresSecondFormula = false;
            if (type == "cellIs") {
                conditionType = 0x01;
                if (!TryGetOperatorCode(rule.Attribute("operator"), out comparisonOperator, out requiresSecondFormula)) {
                    reason = "conditional formatting operators outside the BIFF8 classic rule subset";
                    return false;
                }

                if (formulas.Count < 1 || formulas.Count > 2 || (requiresSecondFormula && formulas.Count != 2)) {
                    reason = "conditional formatting formula counts";
                    return false;
                }
            } else if (type == "expression" || IsFormulaBackedRuleType(type)) {
                conditionType = 0x02;
                comparisonOperator = 0;
                if (formulas.Count == 0 && !TryCreateFormulaBackedRuleFormula(type, rule, ranges, out formulas, out reason)) {
                    return false;
                }

                if (formulas.Count != 1) {
                    reason = "conditional formatting expression formula counts";
                    return false;
                }
            } else {
                reason = "conditional formatting rule types outside the BIFF8 classic rule subset";
                return false;
            }

            CellRange anchorRange = GetEnclosingRange(ranges);
            if (!TryEncodeFormula(formulas[0], sheetIndex, formulaNameIndex, anchorRange, out byte[] formula1Tokens, out reason)) {
                return false;
            }

            byte[] formula2Tokens = Array.Empty<byte>();
            if (formulas.Count > 1) {
                if (!TryEncodeFormula(formulas[1], sheetIndex, formulaNameIndex, anchorRange, out formula2Tokens, out reason)) {
                    return false;
                }
            }

            using var stream = new MemoryStream();
            stream.WriteByte(conditionType);
            stream.WriteByte(comparisonOperator);
            WriteUInt16(stream, checked((ushort)formula1Tokens.Length));
            WriteUInt16(stream, checked((ushort)formula2Tokens.Length));
            stream.Write(formatPayload, 0, formatPayload.Length);
            stream.Write(formula1Tokens, 0, formula1Tokens.Length);
            stream.Write(formula2Tokens, 0, formula2Tokens.Length);
            payload = stream.ToArray();

            return TryCreateExtensionPayload(rule, priority, headerId, ruleIndex, out extensionPayload, out reason);
        }

        private static bool IsFormulaBackedRuleType(string type) {
            return type == "containsText"
                || type == "notContainsText"
                || type == "beginsWith"
                || type == "endsWith"
                || type == "containsBlanks"
                || type == "notContainsBlanks"
                || type == "containsErrors"
                || type == "notContainsErrors"
                || type == "timePeriod"
                || type == "duplicateValues"
                || type == "uniqueValues"
                || type == "aboveAverage"
                || type == "top10";
        }

        private static bool TryCreateFormulaBackedRuleFormula(
            string type,
            OfficeXmlNode rule,
            IReadOnlyList<CellRange> ranges,
            out List<string> formulas,
            out string? reason) {
            formulas = new List<string>();
            reason = null;
            if (ranges.Count != 1) {
                reason = "conditional formatting formula-backed rule ranges outside the native XLS subset";
                return false;
            }

            CellRange range = ranges[0];
            string rangeReference = FormatRange(range, absolute: true);
            string firstCell = ExcelA1.CellReference(range.FirstRow + 1, range.FirstColumn + 1);
            if (type == "duplicateValues") {
                formulas.Add($"COUNTIF({rangeReference},{firstCell})>1");
                return true;
            }

            if (type == "uniqueValues") {
                formulas.Add($"COUNTIF({rangeReference},{firstCell})=1");
                return true;
            }

            if (type == "aboveAverage") {
                bool aboveAverage = rule.BooleanAttribute("aboveAverage") ?? true;
                bool equalAverage = rule.BooleanAttribute("equalAverage") ?? false;
                int? standardDeviation = rule.Int32Attribute("stdDev");
                if (standardDeviation < 0) {
                    reason = "conditional formatting standard-deviation rules outside the native XLS subset";
                    return false;
                }

                string average = $"AVERAGE({rangeReference})";
                string threshold = standardDeviation.HasValue && standardDeviation.Value > 0
                    ? aboveAverage
                        ? $"{average}+{standardDeviation.Value}*STDEV({rangeReference})"
                        : $"{average}-{standardDeviation.Value}*STDEV({rangeReference})"
                    : average;
                string comparison = aboveAverage
                    ? equalAverage ? ">=" : ">"
                    : equalAverage ? "<=" : "<";
                formulas.Add($"{firstCell}{comparison}{threshold}");
                return true;
            }

            if (type == "top10") {
                uint rank = rule.UInt32Attribute("rank") ?? 10U;
                bool percent = rule.BooleanAttribute("percent") == true;
                if (rank == 0 || (!percent && rank > ushort.MaxValue) || (percent && rank > 100U)) {
                    reason = "conditional formatting top/bottom ranks outside the native XLS subset";
                    return false;
                }

                bool bottom = rule.BooleanAttribute("bottom") == true;
                string functionName = bottom ? "SMALL" : "LARGE";
                string comparison = bottom ? "<=" : ">=";
                string rankExpression = percent
                    ? $"ROUNDUP(COUNT({rangeReference})*{rank}/100,0)"
                    : rank.ToString(System.Globalization.CultureInfo.InvariantCulture);
                formulas.Add($"{firstCell}{comparison}{functionName}({rangeReference},{rankExpression})");
                return true;
            }

            reason = "conditional formatting rule types outside the BIFF8 classic rule subset";
            return false;
        }

        private static string FormatRange(CellRange range, bool absolute = false) {
            string start = FormatCell(range.FirstRow + 1, range.FirstColumn + 1, absolute);
            string end = FormatCell(range.LastRow + 1, range.LastColumn + 1, absolute);
            return start == end ? start : start + ":" + end;
        }

        private static string FormatCell(int row, int column, bool absolute) {
            return absolute
                ? ExcelA1.AbsoluteCellReference(row, column)
                : ExcelA1.CellReference(row, column);
        }

        private static bool TryCreateExtensionPayload(
            OfficeXmlNode rule,
            int priority,
            ushort headerId,
            ushort ruleIndex,
            out byte[]? payload,
            out string? reason) {
            payload = null;
            reason = null;

            if (priority > ushort.MaxValue) {
                reason = "conditional formatting priorities outside BIFF8 limits";
                return false;
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x087b);
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt16(stream, headerId);
            WriteUInt16(stream, ruleIndex);
            stream.WriteByte(0x05);
            stream.WriteByte(0);
            WriteUInt16(stream, checked((ushort)priority));
            stream.WriteByte((byte)(rule.BooleanAttribute("stopIfTrue") == true ? 0x03 : 0x01));
            stream.WriteByte(0);
            stream.WriteByte(16);
            for (int i = 0; i < 16; i++) {
                stream.WriteByte(0);
            }

            payload = stream.ToArray();
            return true;
        }

        private static bool TryEncodeFormula(
            string formula,
            int sheetIndex,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            CellRange anchorRange,
            out byte[] tokens,
            out string? reason) {
            tokens = Array.Empty<byte>();
            reason = null;
            if (string.IsNullOrWhiteSpace(formula)) {
                reason = "conditional formatting formulas";
                return false;
            }

            if (!LegacyXlsFormulaEncoder.TryEncodeWithRelativeReferenceAnchor(
                formula,
                formulaNameIndex,
                sheetIndex,
                anchorRange.FirstRow,
                anchorRange.FirstColumn,
                out tokens,
                out string? formulaReason)) {
                reason = "conditional formatting formulas outside the native XLS formula subset: " + formulaReason;
                return false;
            }

            if (tokens.Length > ushort.MaxValue) {
                reason = "conditional formatting formula token payload lengths outside BIFF8 limits";
                return false;
            }

            return true;
        }

        private static bool TryGetOperatorCode(string? value, out byte code, out bool requiresSecondFormula) {
            code = value switch {
                null or "between" => 0x01,
                "notBetween" => 0x02,
                "equal" => 0x03,
                "notEqual" => 0x04,
                "greaterThan" => 0x05,
                "lessThan" => 0x06,
                "greaterThanOrEqual" => 0x07,
                "lessThanOrEqual" => 0x08,
                _ => 0
            };
            requiresSecondFormula = code is 0x01 or 0x02;
            return code != 0;
        }

        private static bool TryParseRanges(string? sequenceOfReferences, out IReadOnlyList<CellRange> ranges, out string? reason) {
            ranges = Array.Empty<CellRange>();
            reason = null;
            if (string.IsNullOrWhiteSpace(sequenceOfReferences)) {
                reason = "conditional formatting ranges";
                return false;
            }

            string[] parts = sequenceOfReferences!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0 || parts.Length > 8192) {
                reason = "conditional formatting range counts outside BIFF8 limits";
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
                        reason = "conditional formatting ranges";
                        return false;
                    }

                    lastRow = firstRow;
                    lastColumn = firstColumn;
                }

                if (firstRow < 1 || firstColumn < 1 || lastRow > 65536 || lastColumn > 256) {
                    reason = "conditional formatting ranges outside BIFF8 worksheet limits";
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

        private static bool HasExtensionMetadata(OfficeXmlNode element) {
            foreach (OfficeXmlNode extensionList in element.Children(Spreadsheet, "extLst")) {
                if (extensionList.Child(Spreadsheet, "ext").Exists) return true;
            }
            return false;
        }

        private static bool SupportsConditionalFormattingMetadata(OfficeXmlNode conditionalFormatting) {
            foreach (OfficeXmlAttribute attribute in conditionalFormatting.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                if (!string.Equals(attribute.LocalName, "sqref", StringComparison.Ordinal)
                    && !string.Equals(attribute.LocalName, "pivot", StringComparison.Ordinal)) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsConditionalFormattingRuleMetadata(OfficeXmlNode rule) {
            foreach (OfficeXmlAttribute attribute in rule.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "type":
                    case "dxfId":
                    case "priority":
                    case "stopIfTrue":
                    case "aboveAverage":
                    case "percent":
                    case "bottom":
                    case "operator":
                    case "text":
                    case "timePeriod":
                    case "rank":
                    case "stdDev":
                    case "equalAverage":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool SupportsConditionalFormattingFormulaMetadata(OfficeXmlNode formula) {
            return formula.FirstChild.IsNone && !formula.HasAttributes;
        }

        private static CellRange GetEnclosingRange(IReadOnlyList<CellRange> ranges) {
            ushort firstRow = ushort.MaxValue;
            ushort lastRow = 0;
            ushort firstColumn = ushort.MaxValue;
            ushort lastColumn = 0;
            foreach (CellRange range in ranges) {
                if (range.FirstRow < firstRow) firstRow = range.FirstRow;
                if (range.LastRow > lastRow) lastRow = range.LastRow;
                if (range.FirstColumn < firstColumn) firstColumn = range.FirstColumn;
                if (range.LastColumn > lastColumn) lastColumn = range.LastColumn;
            }

            return new CellRange(firstRow, lastRow, firstColumn, lastColumn);
        }

        private static void WriteCellRange(Stream stream, CellRange range) {
            WriteUInt16(stream, range.FirstRow);
            WriteUInt16(stream, range.LastRow);
            WriteUInt16(stream, range.FirstColumn);
            WriteUInt16(stream, range.LastColumn);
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

        internal readonly struct ConditionalFormattingBlock {
            internal ConditionalFormattingBlock(byte[] headerPayload, IReadOnlyList<byte[]> rulePayloads, IReadOnlyList<byte[]> extensionPayloads) {
                HeaderPayload = headerPayload;
                RulePayloads = rulePayloads;
                ExtensionPayloads = extensionPayloads;
            }

            internal byte[] HeaderPayload { get; }
            internal IReadOnlyList<byte[]> RulePayloads { get; }
            internal IReadOnlyList<byte[]> ExtensionPayloads { get; }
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
