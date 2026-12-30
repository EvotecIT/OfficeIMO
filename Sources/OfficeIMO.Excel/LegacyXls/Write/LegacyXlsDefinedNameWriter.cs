using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.OpenXml.Internal;
using System.Xml;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsDefinedNameWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        private static List<DefinedName> ReadDefinedNames(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets) => document.ReadWorkbookMarkup(workbook => {
            var names = new List<DefinedName>();
            foreach (OfficeXmlNode node in workbook.Child(Spreadsheet, "definedNames").Children(Spreadsheet, "definedName")) {
                string name = node.Attribute("name") ?? string.Empty;
                // Excel writes the hidden AutoFilter range with the prefix of built-in names, and older OfficeIMO versions without it.
                if (string.Equals(name, "_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase)) name = "_FilterDatabase";
                names.Add(new DefinedName(name, node.InnerText,
                    WorksheetIndex(workbook, sheets, node), node.Attribute("hidden")));
            }
            return names;
        });

        private readonly record struct DefinedName(string Name, string Text, uint? LocalSheetId, string? Hidden);

        /// <summary>
        /// The worksheet a name belongs to, as an index into <paramref name="sheets"/>, or null for the workbook. localSheetId counts
        /// chart sheets too; a name of a sheet that isn't a worksheet gets uint.MaxValue.
        /// </summary>
        internal static uint? WorksheetIndex(OfficeXmlNode workbook, IReadOnlyList<ExcelSheet> sheets, OfficeXmlNode definedName) {
            if (definedName.UInt32Attribute("localSheetId") is not uint position) return null;
            uint current = 0U;
            foreach (OfficeXmlNode sheet in workbook.Child(Spreadsheet, "sheets").Children(Spreadsheet, "sheet")) {
                if (current++ != position) continue;
                int index = SheetNameLookup.IndexOf(sheets, sheet.Attribute("name") ?? string.Empty, static item => item.Name);
                return index < 0 ? uint.MaxValue : (uint)index;
            }
            return uint.MaxValue;
        }

        internal static bool HasWorkbookDefinedNames(ExcelDocument document) {
            return document.ReadWorkbookMarkup(workbook =>
                workbook.Child(Spreadsheet, "definedNames").Child(Spreadsheet, "definedName").Exists);
        }

        /// <summary>Why each defined name BIFF8 can't hold is left out, one reason per name.</summary>
        internal static IEnumerable<string> UnsupportedWorkbookDefinedNames(
            ExcelDocument document,
            IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsFormulaNameIndex formulaNameIndex) {
            foreach (DefinedName definedName in ReadDefinedNames(document, sheets)) {
                if (!TryCreateDefinedNamePayload(definedName, sheets, formulaNameIndex, out _, out string? reason)) {
                    yield return reason ?? "defined names, named ranges, print areas, or print titles";
                }
            }
        }

        /// <summary>
        /// Encodes the workbook's defined names. A name BIFF8 can't hold keeps its slot as a #REF! name, because formulas refer
        /// to names by position; the preflight has already recorded it as left out.
        /// </summary>
        internal static IReadOnlyList<byte[]> CreateDefinedNamePayloads(
            ExcelDocument document,
            IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsFormulaNameIndex formulaNameIndex) {
            List<DefinedName> definedNames = ReadDefinedNames(document, sheets);
            if (definedNames.Count == 0) {
                return Array.Empty<byte[]>();
            }

            var payloads = new List<byte[]>();
            foreach (DefinedName definedName in definedNames) {
                if (TryCreateDefinedNamePayload(definedName, sheets, formulaNameIndex, out byte[]? payload, out _)) {
                    if (payload != null) payloads.Add(payload);
                } else if (TryReserveDefinedNameIndexSlot(definedName, sheets, out ushort localSheetIndex)) {
                    payloads.Add(BuildReferenceErrorNamePayload(definedName.Name, localSheetIndex));
                }
            }

            return payloads;
        }

        private static byte[] BuildReferenceErrorNamePayload(string name, ushort localSheetIndex) {
            byte[] referenceError = { 0x1c, 0x17 }; // ptgErr #REF!
            return TryGetBuiltInNameCode(name, out char builtInCode)
                ? BuildDefinedNamePayload(builtInCode.ToString(), referenceError, localSheetIndex, 0x0020)
                : BuildDefinedNamePayload(name, referenceError, localSheetIndex, 0);
        }

        internal static LegacyXlsFormulaNameIndex CreateFormulaNameIndex(
            ExcelDocument document,
            IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsExternSheetTable externSheetTable) {
            List<DefinedName> definedNames = ReadDefinedNames(document, sheets);
            var globalNames = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            var localNames = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            uint oneBasedNameIndex = checked((uint)LegacyXlsAutoFilterWriter.CreateDefinedNamePayloads(sheets).Count + 1U);

            foreach (DefinedName definedName in definedNames) {
                if (!TryReserveDefinedNameIndexSlot(definedName, sheets, out ushort localSheetIndex)) {
                    continue;
                }

                string name = definedName.Name;
                if (!IsBuiltInName(name) && !name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) {
                    if (localSheetIndex > 0) {
                        localNames[LegacyXlsFormulaNameIndex.CreateLocalKey(localSheetIndex - 1, name)] = oneBasedNameIndex;
                    } else {
                        globalNames[name] = oneBasedNameIndex;
                    }
                }

                oneBasedNameIndex++;
            }

            // Functions newer than Excel 2003 take the name records after the workbook's own.
            var futureFunctions = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            foreach (string formula in LegacyXlsExternSheetTable.EnumerateFormulaTexts(document, sheets)) {
                foreach (string function in BiffNamedFunctions.EnumerateCalls(formula)) {
                    if (BiffNamedFunctions.TryGetFutureFunctionName(function, out string storedName) && !futureFunctions.ContainsKey(storedName)) {
                        futureFunctions.Add(storedName, oneBasedNameIndex++);
                    }
                }
            }

            return new LegacyXlsFormulaNameIndex(globalNames, localNames, externSheetTable, futureFunctions);
        }

        /// <summary>The hidden function name whose formula is the #NAME? error, as Excel writes it.</summary>
        internal static byte[] BuildFutureFunctionNamePayload(string storedName) =>
            BuildDefinedNamePayload(storedName, [0x1c, 0x1d], localSheetIndex: 0, flags: 0x000b);

        private static bool TryReserveDefinedNameIndexSlot(DefinedName definedName, IReadOnlyList<ExcelSheet> sheets, out ushort localSheetIndex) {
            localSheetIndex = 0;
            string name = definedName.Name;
            if (string.IsNullOrWhiteSpace(name) || name.Length > byte.MaxValue) {
                return false;
            }

            if (!TryGetLocalSheetIndex(definedName, sheets.Count, out localSheetIndex, out _)) {
                return false;
            }

            if (string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                && localSheetIndex > 0
                && HasWorksheetAutoFilter(sheets[localSheetIndex - 1])) {
                return false;
            }

            return true;
        }

        private static bool TryCreateDefinedNamePayload(
            DefinedName definedName,
            IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            out byte[]? payload,
            out string? reason) {
            payload = null;
            reason = null;
            string name = definedName.Name;
            if (string.IsNullOrWhiteSpace(name)) {
                reason = "defined names without names";
                return false;
            }

            if (name.Length > byte.MaxValue) {
                reason = "defined names longer than 255 characters";
                return false;
            }

            if (!TryGetLocalSheetIndex(definedName, sheets.Count, out ushort localSheetIndex, out reason)) {
                return false;
            }

            if (string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                && localSheetIndex > 0
                && HasWorksheetAutoFilter(sheets[localSheetIndex - 1])) {
                return true;
            }

            string reference = definedName.Text;
            if (!TryEncodeDefinedNameFormula(name, reference, sheets, formulaNameIndex, localSheetIndex, out byte[]? formula, out reason)) {
                return false;
            }

            ushort flags = definedName.Hidden is string hidden && XmlConvert.ToBoolean(hidden) ? (ushort)0x0001 : (ushort)0;
            string recordName = name;
            if (TryGetBuiltInNameCode(name, out char builtInCode)) {
                flags |= 0x0020;
                recordName = builtInCode.ToString();
            } else if (name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) {
                reason = "unsupported built-in defined names";
                return false;
            }

            if (!SupportsDefinedNamePayload(recordName, formula!, out reason)) {
                return false;
            }

            payload = BuildDefinedNamePayload(recordName, formula!, localSheetIndex, flags);
            return true;
        }

        private static bool TryGetLocalSheetIndex(DefinedName definedName, int sheetCount, out ushort localSheetIndex, out string? reason) {
            localSheetIndex = 0;
            reason = null;
            if (definedName.LocalSheetId is not uint value) {
                return true;
            }

            if (value >= sheetCount || value > ushort.MaxValue - 1U) {
                reason = "defined names of chart sheets or of sheets that aren't there";
                return false;
            }

            localSheetIndex = checked((ushort)(value + 1U));
            return true;
        }

        private static bool TryEncodeDefinedNameFormula(
            string name,
            string reference,
            IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            ushort localSheetIndex,
            out byte[]? formula,
            out string? reason) {
            formula = null;
            reason = null;
            if (string.IsNullOrWhiteSpace(reference)) {
                reason = "defined names without references";
                return false;
            }

            if (string.Equals(name, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)) {
                return TryEncodePrintTitlesFormula(reference, sheets, out formula, out reason);
            }

            int formulaSheetIndex = localSheetIndex > 0 ? localSheetIndex - 1 : -1;
            reference = ExcelFormulaReferenceRewriter.ResizeRelativeWrap(reference, ExcelA1.MaxRows, ExcelA1.MaxColumns, 65536, 256);
            reference = ExcelFormulaReferenceRewriter.ClipRanges(reference, 65536, 256);
            if (LegacyXlsFormulaEncoder.TryEncodeListSource(reference, formulaNameIndex, formulaSheetIndex, out byte[] encodedFormula, out reason)) {
                formula = encodedFormula;
                return true;
            }

            if (IsExternalWorkbookFormulaReason(reason)) {
                reason = "external workbook references in defined-name formulas";
            } else if (ContainsExternalDefinedNameReference(reference)) {
                reason = "external defined-name references";
            } else {
                reason = "defined-name formulas outside the supported native XLS formula subset";
            }

            return false;
        }

        private static bool IsExternalWorkbookFormulaReason(string? reason) {
            return reason?.IndexOf("external workbook references", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool ContainsExternalDefinedNameReference(string reference) {
            bool inStringLiteral = false;
            for (int i = 0; i < reference.Length; i++) {
                char ch = reference[i];
                if (ch == '"') {
                    if (inStringLiteral && i + 1 < reference.Length && reference[i + 1] == '"') {
                        i++;
                        continue;
                    }

                    inStringLiteral = !inStringLiteral;
                    continue;
                }

                if (!inStringLiteral && ch == '[') {
                    int close = reference.IndexOf(']', i + 1);
                    if (close > i && IsExternalDefinedNameWorkbookToken(reference.Substring(i + 1, close - i - 1))) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool IsExternalDefinedNameWorkbookToken(string token) {
            string trimmed = token.Trim();
            if (int.TryParse(trimmed, out _)) {
                return true;
            }

            return trimmed.IndexOf(".xls", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool TryEncodeSingleReferenceFormula(string reference, IReadOnlyList<ExcelSheet> sheets, out byte[]? formula, out string? reason) {
            formula = null;
            reason = null;
            if (!TryParseSheetQualifiedReference(reference, sheets, out int sheetIndex, out string? localReference, out reason)) {
                return false;
            }

            if (!TryParseCellOrRange(localReference!, out ReferenceBounds bounds, out reason)) {
                return false;
            }

            formula = bounds.IsSingleCell
                ? BuildRef3dFormula(checked((ushort)sheetIndex), bounds)
                : BuildArea3dFormula(checked((ushort)sheetIndex), bounds);
            return true;
        }

        private static bool TryEncodePrintTitlesFormula(string reference, IReadOnlyList<ExcelSheet> sheets, out byte[]? formula, out string? reason) {
            formula = null;
            reason = null;
            string[] parts = ExcelSheet.SplitDefinedNameParts(reference).ToArray();
            if (parts.Length == 0 || parts.Length > 2) {
                reason = "print-title defined names with more than two ranges";
                return false;
            }

            var formulas = new List<byte[]>(parts.Length);
            int? expectedSheetIndex = null;
            foreach (string part in parts) {
                if (!TryParseSheetQualifiedReference(part, sheets, out int sheetIndex, out string? localReference, out reason)) {
                    return false;
                }

                if (expectedSheetIndex.HasValue && expectedSheetIndex.Value != sheetIndex) {
                    reason = "print-title defined names spanning multiple sheets";
                    return false;
                }

                expectedSheetIndex = sheetIndex;
                if (!TryParsePrintTitleReference(localReference!, out ReferenceBounds bounds, out reason)) {
                    return false;
                }

                formulas.Add(BuildArea3dFormula(checked((ushort)sheetIndex), bounds));
            }

            using var stream = new MemoryStream();
            foreach (byte[] partFormula in formulas) {
                stream.Write(partFormula, 0, partFormula.Length);
            }

            if (formulas.Count == 2) {
                stream.WriteByte(0x10);
            }

            formula = stream.ToArray();
            return true;
        }

        private static bool TryParseSheetQualifiedReference(string reference, IReadOnlyList<ExcelSheet> sheets, out int sheetIndex, out string? localReference, out string? reason) {
            sheetIndex = -1;
            localReference = null;
            reason = null;
            if (!SheetNameLookup.TryParseSheetQualifiedReference(reference, out string sheetName, out string parsedReference, allowExternalWorkbookReferences: false)) {
                reason = "defined names without sheet-qualified internal references";
                return false;
            }

            sheetIndex = SheetNameLookup.IndexOf(sheets, sheetName, static sheet => sheet.Name);
            if (sheetIndex >= 0) {
                localReference = parsedReference;
                return true;
            }

            reason = "defined names referencing sheets outside the workbook";
            return false;
        }

        private static bool TryParseCellOrRange(string reference, out ReferenceBounds bounds, out string? reason) {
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

            reason = "defined-name formulas outside the supported cell/range reference subset";
            return false;
        }

        private static bool TryParsePrintTitleReference(string reference, out ReferenceBounds bounds, out string? reason) {
            bounds = default;
            reason = null;
            string normalized = reference.Replace("$", string.Empty).Trim();
            string[] parts = normalized.Split(':');
            if (parts.Length != 2 || string.IsNullOrWhiteSpace(parts[0]) || string.IsNullOrWhiteSpace(parts[1])) {
                return TryParseCellOrRange(reference, out bounds, out reason);
            }

            if (int.TryParse(parts[0], out int firstRow)
                && int.TryParse(parts[1], out int lastRow)) {
                return TryCreateBounds(firstRow, 1, lastRow, 256, out bounds, out reason);
            }

            int firstColumn = ExcelA1.ColumnLettersToIndex(parts[0]);
            int lastColumn = ExcelA1.ColumnLettersToIndex(parts[1]);
            if (firstColumn > 0 && lastColumn > 0) {
                return TryCreateBounds(1, firstColumn, 65536, lastColumn, out bounds, out reason);
            }

            return TryParseCellOrRange(reference, out bounds, out reason);
        }

        private static bool TryCreateBounds(int firstRow, int firstColumn, int lastRow, int lastColumn, out ReferenceBounds bounds, out string? reason) {
            bounds = default;
            reason = null;
            if (firstRow > lastRow) (firstRow, lastRow) = (lastRow, firstRow);
            if (firstColumn > lastColumn) (firstColumn, lastColumn) = (lastColumn, firstColumn);
            if (firstRow < 1 || firstColumn < 1 || lastRow > 65536 || lastColumn > 256) {
                reason = "defined names outside BIFF8 worksheet limits";
                return false;
            }

            bounds = new ReferenceBounds(
                checked((ushort)(firstRow - 1)),
                checked((ushort)(firstColumn - 1)),
                checked((ushort)(lastRow - 1)),
                checked((ushort)(lastColumn - 1)));
            return true;
        }

        private static bool TryGetBuiltInNameCode(string name, out char code) {
            if (string.Equals(name, "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase)) {
                code = (char)0x06;
                return true;
            }

            if (string.Equals(name, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)) {
                code = (char)0x07;
                return true;
            }

            if (string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)) {
                code = (char)0x0d;
                return true;
            }

            code = '\0';
            return false;
        }

        private static bool IsBuiltInName(string name) {
            return TryGetBuiltInNameCode(name, out _);
        }

        private static bool HasWorksheetAutoFilter(ExcelSheet sheet) => LegacyXlsAutoFilterWriter.WritesWorksheetAutoFilter(sheet);

        private static bool SupportsDefinedNamePayload(string name, byte[] formula, out string? reason) {
            reason = null;
            byte[] nameBytes = EncodeUnicodeString(name, out _);
            if (formula.Length > ushort.MaxValue || 14L + nameBytes.Length + formula.Length > ushort.MaxValue) {
                reason = "defined-name formula payload lengths outside BIFF8 limits";
                return false;
            }

            return true;
        }

        private static byte[] BuildDefinedNamePayload(string name, byte[] formula, ushort localSheetIndex, ushort flags) {
            byte[] nameBytes = EncodeUnicodeString(name, out byte stringFlags);
            using var stream = new MemoryStream();
            WriteUInt16(stream, flags);
            stream.WriteByte(0);
            stream.WriteByte(checked((byte)name.Length));
            WriteUInt16(stream, checked((ushort)formula.Length));
            WriteUInt16(stream, 0);
            WriteUInt16(stream, localSheetIndex);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(stringFlags);
            stream.Write(nameBytes, 0, nameBytes.Length);
            stream.Write(formula, 0, formula.Length);
            return stream.ToArray();
        }

        private static byte[] BuildRef3dFormula(ushort externSheetIndex, ReferenceBounds bounds) {
            using var stream = new MemoryStream();
            stream.WriteByte(0x3a);
            WriteUInt16(stream, externSheetIndex);
            WriteUInt16(stream, bounds.FirstRow);
            WriteUInt16(stream, bounds.FirstColumn);
            return stream.ToArray();
        }

        private static byte[] BuildArea3dFormula(ushort externSheetIndex, ReferenceBounds bounds) {
            using var stream = new MemoryStream();
            stream.WriteByte(0x3b);
            WriteUInt16(stream, externSheetIndex);
            WriteUInt16(stream, bounds.FirstRow);
            WriteUInt16(stream, bounds.LastRow);
            WriteUInt16(stream, bounds.FirstColumn);
            WriteUInt16(stream, bounds.LastColumn);
            return stream.ToArray();
        }

        private static byte[] EncodeUnicodeString(string text, out byte flags) {
            if (CanUseCompressedString(text)) {
                flags = 0;
                return Encoding.ASCII.GetBytes(text);
            }

            flags = 1;
            return Encoding.Unicode.GetBytes(text);
        }

        private static bool CanUseCompressedString(string text) {
            for (int i = 0; i < text.Length; i++) {
                if (text[i] > 0x7f) {
                    return false;
                }
            }

            return true;
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private readonly struct ReferenceBounds {
            internal ReferenceBounds(ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
            }

            internal ushort FirstRow { get; }
            internal ushort FirstColumn { get; }
            internal ushort LastRow { get; }
            internal ushort LastColumn { get; }
            internal bool IsSingleCell => FirstRow == LastRow && FirstColumn == LastColumn;
        }
    }
}
