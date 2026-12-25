using System.Globalization;
using System.Text;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffFormulaReferenceFormatter {
        internal const string MissingProjectedSheetReference = "#REF";

        /// <summary>The sheet index an EXTERNSHEET entry holds once its sheet was deleted ([MS-XLS] 2.5.339, XTI).</summary>
        private const short DeletedSheetIndex = -1;

        internal static bool TryRead3dReference(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<string> sheetNames,
            out string? reference) {
            return TryRead3dReference(formulaBytes, offset, externSheets, Array.Empty<LegacyXlsExternalReference>(), sheetNames, out reference);
        }

        internal static bool TryRead3dReference(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            out string? reference) {
            reference = null;
            if (offset + 6 > formulaBytes.Length) {
                return false;
            }

            ushort externSheetIndex = BiffRecordReader.ReadUInt16(formulaBytes, offset);
            if (!TryResolveSheetQualifier(externSheets, externalReferences, sheetNames, externSheetIndex, out string? sheetQualifier)) {
                return false;
            }

            ushort row = BiffRecordReader.ReadUInt16(formulaBytes, offset + 2);
            ushort columnBits = BiffRecordReader.ReadUInt16(formulaBytes, offset + 4);
            reference = sheetQualifier + "!" + FormatCellReference(row, columnBits);
            return true;
        }

        internal static bool TryRead3dArea(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<string> sheetNames,
            out string? reference) {
            return TryRead3dArea(formulaBytes, offset, externSheets, Array.Empty<LegacyXlsExternalReference>(), sheetNames, out reference);
        }

        internal static bool TryRead3dArea(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            out string? reference) {
            reference = null;
            if (!TryRead3dAreaInfo(formulaBytes, offset, externSheets, externalReferences, sheetNames, out BiffFormulaAreaReference area)) {
                return false;
            }

            reference = area.SheetQualifier + "!" + FormatAreaReference(area.FirstRow, area.LastRow, area.FirstColumnBits, area.LastColumnBits);
            return true;
        }

        internal static bool TryRead3dInvalidReference(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<string> sheetNames,
            out string? reference) {
            return TryRead3dInvalidReference(formulaBytes, offset, externSheets, Array.Empty<LegacyXlsExternalReference>(), sheetNames, out reference);
        }

        internal static bool TryRead3dInvalidReference(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            out string? reference) {
            reference = null;
            if (offset + 2 > formulaBytes.Length) {
                return false;
            }

            ushort externSheetIndex = BiffRecordReader.ReadUInt16(formulaBytes, offset);
            if (!TryResolveSheetQualifier(externSheets, externalReferences, sheetNames, externSheetIndex, out string? sheetQualifier)) {
                return false;
            }

            reference = sheetQualifier == MissingProjectedSheetReference ? "#REF!" : sheetQualifier + "!#REF!";
            return true;
        }

        internal static bool TryReadExternalName(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            out string? reference) {
            reference = null;
            if (offset + 6 > formulaBytes.Length) {
                return false;
            }

            ushort externSheetIndex = BiffRecordReader.ReadUInt16(formulaBytes, offset);
            uint oneBasedNameIndex = BiffRecordReader.ReadUInt32(formulaBytes, offset + 2);
            if (externSheetIndex >= externSheets.Count || oneBasedNameIndex == 0 || oneBasedNameIndex > int.MaxValue) {
                return false;
            }

            ushort supBookIndex = externSheets[externSheetIndex].SupBookIndex;
            if (supBookIndex >= externalReferences.Count) {
                return false;
            }

            LegacyXlsExternalReference externalReference = externalReferences[supBookIndex];
            int nameIndex = checked((int)oneBasedNameIndex) - 1;
            if (externalReference.Kind == LegacyXlsExternalReferenceKind.Self) {
                // A name of this workbook. Excel refers to a name of another sheet through a reference without a sheet
                // (-2), so the sheet comes from the name itself.
                const short withoutSheet = -2;
                if (nameIndex >= definedNames.Count || definedNames[nameIndex] is not { Name: { } name } entry || string.IsNullOrWhiteSpace(name)) return false;
                string? sheetQualifier = null;
                if (externSheets[externSheetIndex].FirstSheetIndex != withoutSheet) {
                    if (!TryResolveSheetQualifier(externSheets, externalReferences, sheetNames, externSheetIndex, out sheetQualifier)) return false;
                } else if (entry.OneBasedSheetIndex != 0) {
                    if (entry.OneBasedSheetIndex > sheetNames.Count) return false;
                    sheetQualifier = sheetNames[entry.OneBasedSheetIndex - 1];
                    if (sheetQualifier != MissingProjectedSheetReference) sheetQualifier = QuoteSheetReference(sheetQualifier);
                }
                reference = sheetQualifier == null ? name : sheetQualifier == MissingProjectedSheetReference ? "#REF!" : sheetQualifier + "!" + name;
                return true;
            }
            if (nameIndex >= externalReference.ExternalNames.Count) {
                return false;
            }

            LegacyXlsExternalName externalName = externalReference.ExternalNames[nameIndex];
            if (string.IsNullOrWhiteSpace(externalName.Name)) {
                return false;
            }

            reference = FormatExternalNameReference(externalReference, externalName);
            return true;
        }

        internal static bool TryRead3dAreaInfo(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<string> sheetNames,
            out BiffFormulaAreaReference area) {
            return TryRead3dAreaInfo(formulaBytes, offset, externSheets, Array.Empty<LegacyXlsExternalReference>(), sheetNames, out area);
        }

        internal static bool TryRead3dAreaInfo(
            byte[] formulaBytes,
            int offset,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            out BiffFormulaAreaReference area) {
            area = default;
            if (offset + 10 > formulaBytes.Length) {
                return false;
            }

            ushort externSheetIndex = BiffRecordReader.ReadUInt16(formulaBytes, offset);
            if (!TryResolveSheetQualifier(externSheets, externalReferences, sheetNames, externSheetIndex, out string? sheetQualifier)) {
                return false;
            }

            area = new BiffFormulaAreaReference(
                sheetQualifier!,
                BiffRecordReader.ReadUInt16(formulaBytes, offset + 2),
                BiffRecordReader.ReadUInt16(formulaBytes, offset + 4),
                BiffRecordReader.ReadUInt16(formulaBytes, offset + 6),
                BiffRecordReader.ReadUInt16(formulaBytes, offset + 8));
            return true;
        }

        internal static string FormatCellReference(ushort zeroBasedRow, ushort columnBits) {
            int zeroBasedColumn = columnBits & 0x3fff;
            bool columnRelative = (columnBits & 0x4000) != 0;
            bool rowRelative = (columnBits & 0x8000) != 0;
            return (columnRelative ? string.Empty : "$")
                + ExcelA1.ColumnIndexToLetters(zeroBasedColumn + 1)
                + (rowRelative ? string.Empty : "$")
                + (zeroBasedRow + 1).ToString(CultureInfo.InvariantCulture);
        }

        internal static string FormatAreaReference(ushort firstRow, ushort lastRow, ushort firstColumnBits, ushort lastColumnBits) {
            bool spansAllRows = firstRow == 0 && lastRow == ushort.MaxValue;
            bool spansAllColumns = GetZeroBasedColumn(firstColumnBits) == 0 && GetZeroBasedColumn(lastColumnBits) == 255;
            if (spansAllRows && !spansAllColumns) {
                return FormatColumnReference(firstColumnBits) + ":" + FormatColumnReference(lastColumnBits);
            }

            if (spansAllColumns && !spansAllRows) {
                return FormatRowReference(firstRow, firstColumnBits) + ":" + FormatRowReference(lastRow, lastColumnBits);
            }

            string start = FormatCellReference(firstRow, firstColumnBits);
            string end = FormatCellReference(lastRow, lastColumnBits);
            return start + ":" + end;
        }

        private static string FormatColumnReference(ushort columnBits) {
            bool columnRelative = (columnBits & 0x4000) != 0;
            return (columnRelative ? string.Empty : "$")
                + ExcelA1.ColumnIndexToLetters(GetZeroBasedColumn(columnBits) + 1);
        }

        private static string FormatRowReference(ushort zeroBasedRow, ushort columnBits) {
            bool rowRelative = (columnBits & 0x8000) != 0;
            return (rowRelative ? string.Empty : "$")
                + (zeroBasedRow + 1).ToString(CultureInfo.InvariantCulture);
        }

        private static int GetZeroBasedColumn(ushort columnBits) {
            return columnBits & 0x3fff;
        }

        private static bool TryResolveSheetQualifier(
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            ushort externSheetIndex,
            out string? sheetQualifier) {
            sheetQualifier = null;
            if (externSheetIndex >= externSheets.Count) {
                return false;
            }

            BiffExternSheetReference externSheet = externSheets[externSheetIndex];
            short firstSheetIndex = externSheet.FirstSheetIndex;
            short lastSheetIndex = externSheet.LastSheetIndex;
            if (TryResolveExternalWorkbookSheetQualifier(externSheet, externalReferences, firstSheetIndex, lastSheetIndex, out sheetQualifier)) {
                return true;
            }

            if ((firstSheetIndex == DeletedSheetIndex || lastSheetIndex == DeletedSheetIndex)
                && IsOwnWorkbook(externSheet, externalReferences)) {
                sheetQualifier = MissingProjectedSheetReference;
                return true;
            }

            if (firstSheetIndex < 0
                || lastSheetIndex < firstSheetIndex
                || lastSheetIndex >= sheetNames.Count) {
                return false;
            }

            if (sheetNames[firstSheetIndex] == MissingProjectedSheetReference || sheetNames[lastSheetIndex] == MissingProjectedSheetReference) {
                sheetQualifier = MissingProjectedSheetReference;
                return true;
            }

            string sheetReference = firstSheetIndex == lastSheetIndex
                ? sheetNames[firstSheetIndex]
                : sheetNames[firstSheetIndex] + ":" + sheetNames[lastSheetIndex];
            sheetQualifier = QuoteSheetReference(sheetReference);
            return true;
        }

        private static bool IsOwnWorkbook(BiffExternSheetReference externSheet, IReadOnlyList<LegacyXlsExternalReference> externalReferences) {
            return externSheet.SupBookIndex >= externalReferences.Count
                || externalReferences[externSheet.SupBookIndex].Kind is LegacyXlsExternalReferenceKind.Self or LegacyXlsExternalReferenceKind.SameSheet;
        }

        private static string FormatExternalNameReference(LegacyXlsExternalReference externalReference, LegacyXlsExternalName name) {
            if (externalReference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook
                && !string.IsNullOrWhiteSpace(externalReference.Target)) {
                if (name.LocalSheetIndex.HasValue
                    && name.LocalSheetIndex.Value >= 0
                    && name.LocalSheetIndex.Value < externalReference.SheetNames.Count) {
                    string sheetReference = "[" + NormalizeExternalWorkbookTarget(externalReference.Target) + "]" + externalReference.SheetNames[name.LocalSheetIndex.Value];
                    return QuoteSheetReference(sheetReference) + "!" + name.Name;
                }

                return QuoteSheetReference(NormalizeExternalWorkbookTarget(externalReference.Target)) + "!" + name.Name;
            }

            return name.Name;
        }

        private static bool TryResolveExternalWorkbookSheetQualifier(
            BiffExternSheetReference externSheet,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            short firstSheetIndex,
            short lastSheetIndex,
            out string? sheetQualifier) {
            sheetQualifier = null;
            if (externSheet.SupBookIndex >= externalReferences.Count) {
                return false;
            }

            LegacyXlsExternalReference externalReference = externalReferences[externSheet.SupBookIndex];
            bool workbookLikeReference = externalReference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook
                || externalReference.Kind == LegacyXlsExternalReferenceKind.Unused;
            if (!workbookLikeReference
                || firstSheetIndex < 0
                || lastSheetIndex < firstSheetIndex
                || lastSheetIndex >= externalReference.SheetNames.Count) {
                return false;
            }

            string sheetReference = firstSheetIndex == lastSheetIndex
                ? externalReference.SheetNames[firstSheetIndex]
                : externalReference.SheetNames[firstSheetIndex] + ":" + externalReference.SheetNames[lastSheetIndex];
            sheetQualifier = QuoteSheetReference("[" + NormalizeExternalWorkbookTarget(externalReference.Target) + "]" + sheetReference);
            return true;
        }

        internal static string NormalizeExternalWorkbookTarget(string? target) {
            if (string.IsNullOrWhiteSpace(target)) {
                return "ExternalWorkbook";
            }

            string sanitized = RemoveControlCharacters(target!);
            int separatorIndex = Math.Max(sanitized.LastIndexOf('\\'), sanitized.LastIndexOf('/'));
            if (separatorIndex >= 0 && separatorIndex + 1 < sanitized.Length) {
                sanitized = sanitized.Substring(separatorIndex + 1);
            }

            return string.IsNullOrWhiteSpace(sanitized) ? "ExternalWorkbook" : sanitized;
        }

        private static string RemoveControlCharacters(string value) {
            StringBuilder? sanitized = null;
            for (int i = 0; i < value.Length; i++) {
                if (!char.IsControl(value[i])) {
                    sanitized?.Append(value[i]);
                    continue;
                }

                sanitized ??= new StringBuilder(value.Length).Append(value, 0, i);
            }

            return sanitized == null ? value : sanitized.ToString();
        }

        private static string QuoteSheetReference(string sheetReference) {
            return "'" + sheetReference.Replace("'", "''") + "'";
        }
    }

    internal readonly struct BiffFormulaAreaReference {
        internal BiffFormulaAreaReference(string sheetQualifier, ushort firstRow, ushort lastRow, ushort firstColumnBits, ushort lastColumnBits) {
            SheetQualifier = sheetQualifier;
            FirstRow = firstRow;
            LastRow = lastRow;
            FirstColumnBits = firstColumnBits;
            LastColumnBits = lastColumnBits;
        }

        internal string SheetQualifier { get; }

        internal ushort FirstRow { get; }

        internal ushort LastRow { get; }

        internal ushort FirstColumnBits { get; }

        internal ushort LastColumnBits { get; }
    }
}
