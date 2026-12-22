using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Validates and writes common workbook defined names and their self references.</summary>
    internal static class XlsbDefinedNameWriter {
        private const int BrtName = 39;
        private const int BrtBeginExternals = 353;
        private const int BrtEndExternals = 354;
        private const int BrtSupSelf = 357;
        private const int BrtExternSheet = 362;

        internal static void Validate(ExcelDocument document, OfficeXmlNode definedNames, IReadOnlyList<ExcelSheet> sheets) {
            CreatePlan(definedNames, sheets, new XlsbNewWorkbookFormulaContext(document, sheets, definedNames));
        }

        /// <summary>
        /// The number of BrtName records written before the future-function names that formulas add: one per
        /// definedName element, then one _FilterDatabase name per AutoFilter worksheet that has none.
        /// </summary>
        internal static int CountPlannedRecords(OfficeXmlNode definedNames, IReadOnlyList<ExcelSheet> sheets) {
            var filterDatabaseSheets = new HashSet<uint>();
            int count = 0;
            foreach (OfficeXmlNode definedName in XlsbDefinedNameProjector.Names(definedNames)) {
                count++;
                if (IsFilterDatabaseName(definedName.Attribute("name")) && XlsbWorkbookMarkup.ReadUInt32(definedName, "localSheetId") is uint scope) filterDatabaseSheets.Add(scope);
            }
            for (int sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++) {
                if (!filterDatabaseSheets.Contains(checked((uint)sheetIndex))
                    && AutoFilter(sheets[sheetIndex]).Exists) count++;
            }
            return count;
        }

        internal static void Write(Stream output, OfficeXmlNode definedNames, IReadOnlyList<ExcelSheet> sheets,
            XlsbNewWorkbookFormulaContext? formulas = null) {
            ArgumentNullException.ThrowIfNull(output);
            XlsbDefinedNamePlan plan = CreatePlan(definedNames, sheets, formulas);
            bool cellReferences = formulas?.UsesExternalSheets == true;
            if (plan.Records.Count == 0 && !cellReferences) return;

            XlsbRecordWriter.Write(output, BrtBeginExternals);
            XlsbRecordWriter.Write(output, BrtSupSelf);
            XlsbRecordWriter.Write(output, BrtExternSheet, CreateExternalSheetPayload(sheets.Count,
                formulas?.SheetRanges ?? Array.Empty<(int First, int Last)>()));
            XlsbRecordWriter.Write(output, BrtEndExternals);
            foreach (XlsbDefinedNameRecord record in plan.Records) {
                XlsbRecordWriter.Write(output, BrtName, CreateNamePayload(record));
            }
        }

        private static XlsbDefinedNamePlan CreatePlan(OfficeXmlNode definedNames, IReadOnlyList<ExcelSheet> sheets,
            XlsbNewWorkbookFormulaContext? formulas) {
            ArgumentNullException.ThrowIfNull(sheets);
            foreach (OfficeXmlNode child in definedNames.Children()) {
                if (!child.Is(OfficeXmlNamespaces.SpreadsheetML, XlsbDefinedNameProjector.ElementName)) {
                    throw new NotSupportedException("Native XLSB generation supports only definedName children in the definedNames collection.");
                }
            }
            ThrowIfUnsupportedAttribute(XlsbWorkbookMarkup.UnsupportedAttribute(definedNames, Array.Empty<string>()));

            var records = new List<XlsbDefinedNameRecord>();
            var filterDatabaseSheets = new HashSet<uint>();
            foreach (OfficeXmlNode definedName in XlsbDefinedNameProjector.Names(definedNames)) {
                ThrowIfUnsupportedAttribute(XlsbDefinedNameProjector.UnsupportedAttribute(definedName));
                if (definedName.FirstChild.Exists) {
                    throw new NotSupportedException("Native XLSB generation does not support child content in defined names.");
                }

                string openXmlName = definedName.Attribute("name") ?? string.Empty;
                if (string.IsNullOrWhiteSpace(openXmlName) || openXmlName.Length > 255) {
                    throw new NotSupportedException("Native XLSB generation requires defined names between 1 and 255 characters.");
                }
                uint localSheetIndex = XlsbWorkbookMarkup.ReadUInt32(definedName, "localSheetId") ?? uint.MaxValue;
                if (localSheetIndex != uint.MaxValue && localSheetIndex >= sheets.Count) {
                    throw new NotSupportedException($"Defined name '{openXmlName}' is scoped outside the workbook.");
                }

                string? comment = definedName.Attribute("comment");
                if (comment != null && comment.Length >= 256) {
                    throw new NotSupportedException($"Defined name '{openXmlName}' has a comment longer than the XLSB limit of 255 characters.");
                }
                string formulaText = definedName.InnerText;
                if (XlsbFutureFunctions.TryGetName(openXmlName, out string futureFunction)) {
                    if (localSheetIndex != uint.MaxValue || !string.IsNullOrEmpty(comment)
                        || !string.Equals(formulaText.Trim().TrimStart('='), XlsbFutureFunctions.NameFormulaText, StringComparison.Ordinal)) {
                        throw new NotSupportedException($"Native XLSB generation writes future-function name '{openXmlName}' only as a workbook-scoped {XlsbFutureFunctions.NameFormulaText} name without a comment.");
                    }
                    records.Add(XlsbDefinedNameRecord.FutureFunction(futureFunction));
                    continue;
                }
                byte[] formulaExtra = Array.Empty<byte>();
                if (!TryEncodeReferenceFormula(
                    formulaText,
                    localSheetIndex,
                    sheets,
                    out byte[]? formulaTokens,
                    out string? reason,
                    keepRelative: !openXmlName.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                    && !TryEncodeExpressionFormula(formulaText, localSheetIndex, sheets, formulas, out formulaTokens, out formulaExtra, ref reason)) {
                    throw new NotSupportedException($"Native XLSB generation cannot write defined name '{openXmlName}': {reason}.");
                }

                bool builtIn = TryMapBuiltInName(openXmlName, out string recordName);
                if (!builtIn && openXmlName.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) {
                    throw new NotSupportedException($"Native XLSB generation does not yet support built-in defined name '{openXmlName}'.");
                }
                uint flags = (XlsbWorkbookMarkup.ReadBoolean(definedName, "hidden") == true ? 0x00000001U : 0U)
                    | (builtIn ? 0x00000020U : 0U);
                records.Add(new XlsbDefinedNameRecord(flags, localSheetIndex, recordName, formulaTokens!, formulaExtra, comment));
                if (builtIn
                    && string.Equals(recordName, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                    && localSheetIndex != uint.MaxValue) {
                    filterDatabaseSheets.Add(localSheetIndex);
                }
            }

            AppendAutoFilterDefinedNames(records, filterDatabaseSheets, sheets);
            // Formulas encoded so far (worksheets, then the names above) reserved these indexes after the planned names.
            foreach (string futureFunction in formulas?.AddedFutureFunctions ?? Array.Empty<string>()) {
                records.Add(XlsbDefinedNameRecord.FutureFunction(futureFunction));
            }

            return new XlsbDefinedNamePlan(records);
        }

        private static bool IsFilterDatabaseName(string? name) =>
            string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase);

        /// <summary>Encodes a defined name that is an expression rather than a reference list, for example an array constant.</summary>
        private static bool TryEncodeExpressionFormula(
            string formulaText,
            uint localSheetIndex,
            IReadOnlyList<ExcelSheet> sheets,
            XlsbNewWorkbookFormulaContext? formulas,
            out byte[]? formulaTokens,
            out byte[] formulaExtra,
            ref string? reason) {
            formulaTokens = null;
            formulaExtra = Array.Empty<byte>();
            if (formulas == null) return false;
            string text = formulaText.Trim();
            if (text.StartsWith("=", StringComparison.Ordinal)) text = text.Substring(1);
            if (text.Length == 0) return false;
            string scopeSheet = localSheetIndex == uint.MaxValue ? string.Empty : sheets[checked((int)localSheetIndex)].Name;
            if (!formulas.TryEncode(text, scopeSheet, out byte[] payload, out string? expressionReason,
                    resultClass: ExcelNativeFormulaOperandTypes.Reference)) {
                reason = expressionReason ?? reason;
                return false;
            }
            // CellParsedFormula without grbit: cce, rgce, cb, rgcb, the NameParsedFormula layout (2.5.98.12).
            int tokenCount = checked((int)(payload[2] | payload[3] << 8 | payload[4] << 16 | payload[5] << 24));
            byte[] tokens = new byte[tokenCount];
            Buffer.BlockCopy(payload, 6, tokens, 0, tokenCount);
            byte[] extra = new byte[payload.Length - 10 - tokenCount];
            Buffer.BlockCopy(payload, 10 + tokenCount, extra, 0, extra.Length);
            bool relative = false;
            XlsbFormulaTokenScanner.Visit(tokens, 0, tokens.Length, (offset, token, operand) => {
                if (token >= 0x20 && (token & 0x1F) is 0x04 or 0x05 or 0x0C or 0x0D) relative = true;
            });
            if (relative) {
                reason = "its expression refers to cells without a sheet name; qualify each reference with its sheet";
                return false;
            }
            formulaTokens = tokens;
            formulaExtra = extra;
            return true;
        }

        private static void AppendAutoFilterDefinedNames(
            List<XlsbDefinedNameRecord> records,
            HashSet<uint> existingSheets,
            IReadOnlyList<ExcelSheet> sheets) {
            for (int sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++) {
                uint localSheetIndex = checked((uint)sheetIndex);
                if (existingSheets.Contains(localSheetIndex)) continue;
                OfficeXmlNode autoFilter = AutoFilter(sheets[sheetIndex]);
                if (autoFilter.IsNone) continue;
                if (!XlsbWorksheetAutoFilterWriter.TryGetRange(autoFilter.Attribute("ref"), out XlsbCellRange? range) || range == null) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode the AutoFilter range on worksheet '{sheets[sheetIndex].Name}'.");
                }

                string escapedSheetName = sheets[sheetIndex].Name.Replace("'", "''");
                string formula = "'" + escapedSheetName + "'!" + range.ToA1Reference();
                if (!TryEncodeReferenceFormula(
                    formula,
                    localSheetIndex,
                    sheets,
                    out byte[]? formulaTokens,
                    out string? reason)) {
                    throw new NotSupportedException($"Native XLSB generation cannot create the AutoFilter defined name on worksheet '{sheets[sheetIndex].Name}': {reason}.");
                }
                records.Add(new XlsbDefinedNameRecord(
                    0x00000021U,
                    localSheetIndex,
                    "_FilterDatabase",
                    formulaTokens!,
                    Array.Empty<byte>(),
                    comment: null));
            }
        }

        private static bool TryEncodeReferenceFormula(
            string formulaText,
            uint localSheetIndex,
            IReadOnlyList<ExcelSheet> sheets,
            out byte[]? formulaTokens,
            out string? reason,
            bool keepRelative = false) {
            formulaTokens = null;
            reason = null;
            string normalized = formulaText.Trim();
            if (normalized.StartsWith("=", StringComparison.Ordinal)) normalized = normalized.Substring(1).Trim();
            if (normalized.Length == 0) {
                reason = "its formula is empty";
                return false;
            }
            if (!TrySplitReferences(normalized, out IReadOnlyList<string>? references)) {
                reason = "its reference union is malformed";
                return false;
            }

            using var output = new MemoryStream();
            for (int index = 0; index < references!.Count; index++) {
                if (!TryParseReference(references[index], localSheetIndex, sheets, out int sheetIndex, out ReferenceBounds bounds, out reason)) {
                    return false;
                }
                if (sheetIndex > ushort.MaxValue - 2) {
                    reason = "it refers to a sheet beyond the XLSB external-sheet index limit";
                    return false;
                }

                ushort externalSheetIndex = checked((ushort)(sheetIndex + 2));
                (int first, int last) = keepRelative && ExcelReference.TryParse(references[index], out ExcelReference? parsed)
                    ? RelativeBits(parsed!) : (0, 0);
                WriteReferenceToken(output, externalSheetIndex, bounds, first, last);
                if (index > 0) output.WriteByte(0x10); // PtgUnion
            }
            if (output.Length == 0 || output.Length > 16_384) {
                reason = "its encoded formula exceeds XLSB limits";
                return false;
            }
            formulaTokens = output.ToArray();
            return true;
        }

        private static bool TrySplitReferences(string text, out IReadOnlyList<string>? references) {
            var result = new List<string>();
            int start = 0;
            bool quoted = false;
            for (int index = 0; index < text.Length; index++) {
                if (text[index] == '\'') {
                    if (quoted && index + 1 < text.Length && text[index + 1] == '\'') {
                        index++;
                        continue;
                    }
                    quoted = !quoted;
                } else if (text[index] == ',' && !quoted) {
                    string part = text.Substring(start, index - start).Trim();
                    if (part.Length == 0) {
                        references = null;
                        return false;
                    }
                    result.Add(part);
                    start = index + 1;
                }
            }
            if (quoted) {
                references = null;
                return false;
            }
            string finalPart = text.Substring(start).Trim();
            if (finalPart.Length == 0) {
                references = null;
                return false;
            }
            result.Add(finalPart);
            references = result;
            return true;
        }

        private static bool TryParseReference(
            string reference,
            uint localSheetIndex,
            IReadOnlyList<ExcelSheet> sheets,
            out int sheetIndex,
            out ReferenceBounds bounds,
            out string? reason) {
            sheetIndex = -1;
            bounds = default;
            reason = null;
            string localReference;
            if (SheetNameLookup.TryParseSheetQualifiedReference(
                reference,
                out string sheetName,
                out string parsedReference,
                allowExternalWorkbookReferences: false)) {
                sheetIndex = SheetNameLookup.IndexOf(sheets, sheetName, static sheet => sheet.Name);
                if (sheetIndex < 0) {
                    reason = "it refers to a sheet outside the workbook";
                    return false;
                }
                localReference = parsedReference;
            } else if (localSheetIndex != uint.MaxValue) {
                sheetIndex = checked((int)localSheetIndex);
                localReference = reference;
            } else {
                reason = "only internal sheet-qualified cell, range, print-area, and print-title references are supported";
                return false;
            }

            return TryParseLocalReference(localReference, out bounds, out reason);
        }

        private static bool TryParseLocalReference(string reference, out ReferenceBounds bounds, out string? reason) {
            bounds = default;
            reason = null;
            string normalized = reference.Replace("$", string.Empty).Trim();
            if (ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return TryCreateBounds(firstRow, firstColumn, lastRow, lastColumn, out bounds, out reason);
            }
            (int row, int column) = ExcelA1.ParseCellRef(normalized);
            if (row > 0 && column > 0) {
                return TryCreateBounds(row, column, row, column, out bounds, out reason);
            }

            string[] parts = normalized.Split(':');
            if (parts.Length == 2
                && int.TryParse(parts[0], out firstRow)
                && int.TryParse(parts[1], out lastRow)) {
                return TryCreateBounds(firstRow, 1, lastRow, 16_384, out bounds, out reason);
            }
            if (parts.Length == 2) {
                firstColumn = ExcelA1.ColumnLettersToIndex(parts[0]);
                lastColumn = ExcelA1.ColumnLettersToIndex(parts[1]);
                if (firstColumn > 0 && lastColumn > 0) {
                    return TryCreateBounds(1, firstColumn, 1_048_576, lastColumn, out bounds, out reason);
                }
            }

            reason = "its formula is outside the supported internal-reference subset";
            return false;
        }

        private static bool TryCreateBounds(
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            out ReferenceBounds bounds,
            out string? reason) {
            bounds = default;
            reason = null;
            if (firstRow > lastRow) (firstRow, lastRow) = (lastRow, firstRow);
            if (firstColumn > lastColumn) (firstColumn, lastColumn) = (lastColumn, firstColumn);
            if (firstRow < 1 || lastRow > 1_048_576 || firstColumn < 1 || lastColumn > 16_384) {
                reason = "its range is outside XLSB worksheet limits";
                return false;
            }
            bounds = new ReferenceBounds(firstRow - 1, firstColumn - 1, lastRow - 1, lastColumn - 1);
            return true;
        }

        /// <summary>The relative flags of the first and last corner, which follow their coordinate when the corners were written in another order.</summary>
        private static (int First, int Last) RelativeBits(ExcelReference reference) {
            ExcelReferencePoint start = reference.Start, end = reference.End;
            bool swapColumns = start.Column > end.Column, swapRows = start.Row > end.Row;
            return (Bits(swapColumns ? end : start, swapRows ? end : start), Bits(swapColumns ? start : end, swapRows ? start : end));

            // Whole columns have no row to be relative, and whole rows no column.
            int Bits(ExcelReferencePoint column, ExcelReferencePoint row) =>
                (column.ColumnAbsolute || reference.Kind == ExcelReferenceKind.WholeRow ? 0 : 0x4000)
                | (row.RowAbsolute || reference.Kind == ExcelReferenceKind.WholeColumn ? 0 : 0x8000);
        }

        private static void WriteReferenceToken(Stream output, ushort externalSheetIndex, ReferenceBounds bounds, int firstRelative, int lastRelative) {
            // $A$1:A1 grows with the cell that uses the name, so it stays a range.
            if (bounds.IsSingleCell && firstRelative == lastRelative) {
                output.WriteByte(0x3A); // PtgRef3dV
                WriteUInt16(output, externalSheetIndex);
                WriteUInt32(output, checked((uint)bounds.FirstRow));
                WriteUInt16(output, checked((ushort)(bounds.FirstColumn | firstRelative)));
                return;
            }

            output.WriteByte(0x3B); // PtgArea3dV
            WriteUInt16(output, externalSheetIndex);
            WriteUInt32(output, checked((uint)bounds.FirstRow));
            WriteUInt32(output, checked((uint)bounds.LastRow));
            WriteUInt16(output, checked((ushort)(bounds.FirstColumn | firstRelative)));
            WriteUInt16(output, checked((ushort)(bounds.LastColumn | lastRelative)));
        }

        private static byte[] CreateNamePayload(XlsbDefinedNameRecord record) {
            using var output = new MemoryStream(32 + record.Name.Length * 2 + record.FormulaTokens.Length);
            WriteUInt32(output, record.Flags);
            output.WriteByte(0); // chKey
            WriteUInt32(output, record.LocalSheetIndex);
            WriteWideString(output, record.Name);
            WriteUInt32(output, checked((uint)record.FormulaTokens.Length));
            output.Write(record.FormulaTokens, 0, record.FormulaTokens.Length);
            WriteUInt32(output, checked((uint)record.FormulaExtra.Length));
            output.Write(record.FormulaExtra, 0, record.FormulaExtra.Length);
            WriteNullableWideString(output, record.Comment);
            if ((record.Flags & 0x00000008U) != 0) {
                // fProc names carry unusedstring1, description, helpTopic and unusedstring2.
                for (int index = 0; index < 4; index++) WriteNullableWideString(output, null);
            }
            return output.ToArray();
        }

        private static byte[] CreateExternalSheetPayload(int sheetCount, IReadOnlyList<(int First, int Last)> sheetRanges) {
            using var output = new MemoryStream(28 + (sheetCount + sheetRanges.Count) * 12);
            WriteUInt32(output, checked((uint)(sheetCount + sheetRanges.Count) + 2U));
            WriteExternalSheetReference(output, -2); // workbook-level reference
            WriteExternalSheetReference(output, -1); // #REF! reference
            for (int sheetIndex = 0; sheetIndex < sheetCount; sheetIndex++) {
                WriteExternalSheetReference(output, sheetIndex);
            }
            foreach ((int first, int last) in sheetRanges) {
                WriteExternalSheetReference(output, first, last);
            }
            return output.ToArray();
        }

        private static void WriteExternalSheetReference(Stream output, int sheetIndex) =>
            WriteExternalSheetReference(output, sheetIndex, sheetIndex);

        private static void WriteExternalSheetReference(Stream output, int firstSheetIndex, int lastSheetIndex) {
            WriteUInt32(output, 0); // first and only supporting link is BrtSupSelf
            WriteUInt32(output, unchecked((uint)firstSheetIndex));
            WriteUInt32(output, unchecked((uint)lastSheetIndex));
        }

        private static bool TryMapBuiltInName(string openXmlName, out string recordName) {
            if (string.Equals(openXmlName, "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase)) {
                recordName = "Print_Area";
                return true;
            }
            if (string.Equals(openXmlName, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)) {
                recordName = "Print_Titles";
                return true;
            }
            if (string.Equals(openXmlName, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                || string.Equals(openXmlName, "_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase)) {
                recordName = "_FilterDatabase";
                return true;
            }
            recordName = openXmlName;
            return false;
        }

        private static OfficeXmlNode AutoFilter(ExcelSheet sheet) =>
            ExcelPartRef.Worksheet(sheet).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "autoFilter");

        private static void ThrowIfUnsupportedAttribute(string? name) {
            if (name != null) {
                throw new NotSupportedException($"Native XLSB generation does not yet support defined-name attribute '{name}'.");
            }
        }

        private static void WriteWideString(Stream output, string value) {
            WriteUInt32(output, checked((uint)value.Length));
            byte[] bytes = Encoding.Unicode.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }

        private static void WriteNullableWideString(Stream output, string? value) {
            if (value == null) {
                WriteUInt32(output, uint.MaxValue);
                return;
            }
            WriteWideString(output, value);
        }

        private static void WriteUInt16(Stream output, ushort value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream output, uint value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
            output.WriteByte((byte)(value >> 16));
            output.WriteByte((byte)(value >> 24));
        }

        private readonly struct ReferenceBounds {
            internal ReferenceBounds(int firstRow, int firstColumn, int lastRow, int lastColumn) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
            }

            internal int FirstRow { get; }
            internal int FirstColumn { get; }
            internal int LastRow { get; }
            internal int LastColumn { get; }
            internal bool IsSingleCell => FirstRow == LastRow && FirstColumn == LastColumn;
        }

        private sealed class XlsbDefinedNamePlan {
            internal static XlsbDefinedNamePlan Empty { get; } = new XlsbDefinedNamePlan(
                Array.Empty<XlsbDefinedNameRecord>());

            internal XlsbDefinedNamePlan(IReadOnlyList<XlsbDefinedNameRecord> records) {
                Records = records;
            }

            internal IReadOnlyList<XlsbDefinedNameRecord> Records { get; }
        }

        private sealed class XlsbDefinedNameRecord {
            internal XlsbDefinedNameRecord(uint flags, uint localSheetIndex, string name, byte[] formulaTokens, byte[] formulaExtra, string? comment) {
                Flags = flags;
                LocalSheetIndex = localSheetIndex;
                Name = name;
                FormulaTokens = formulaTokens;
                FormulaExtra = formulaExtra;
                Comment = comment;
            }

            /// <summary>A future-function name (2.4.718): hidden XLM function name whose formula is a single #NAME? error.</summary>
            internal static XlsbDefinedNameRecord FutureFunction(string name) =>
                new XlsbDefinedNameRecord(XlsbFutureFunctions.NameFlags, uint.MaxValue, name, new byte[] { 0x1C, 0x1D }, Array.Empty<byte>(), comment: null);

            internal uint Flags { get; }
            internal uint LocalSheetIndex { get; }
            internal string Name { get; }
            internal byte[] FormulaTokens { get; }
            internal byte[] FormulaExtra { get; }
            internal string? Comment { get; }
        }
    }
}
