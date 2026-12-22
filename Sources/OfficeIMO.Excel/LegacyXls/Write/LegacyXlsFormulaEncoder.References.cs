namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsFormulaEncoder {
        private static bool TryEncodeSheetQualifiedReference(
            string text,
            bool allowArea,
            LegacyXlsFormulaNameIndex nameIndex,
            out byte[] tokens) {
            tokens = Array.Empty<byte>();
            if (IsDeletedReference(text.Trim())) {
                tokens = new byte[] { 0x1c, 0x17 }; // ptgErr #REF!
                return true;
            }

            if (!SheetNameLookup.TryParseSheetQualifiedReference(text, out string sheetName, out string localReference, allowExternalWorkbookReferences: true)
                || !TryResolveExternSheetIndex(sheetName, nameIndex, out ushort externSheetIndex)) {
                return false;
            }

            if (allowArea && TryParseAreaReference(localReference, out FormulaReference first, out FormulaReference last)) {
                tokens = BuildArea3dReferenceToken(externSheetIndex, first, last);
                return true;
            }

            if (TryParseCellReference(localReference, out FormulaReference reference)) {
                tokens = BuildCell3dReferenceToken(externSheetIndex, reference);
                return true;
            }

            return false;
        }

        /// <summary>
        /// Whether the text is a reference whose sheet (#REF!A1) or cells (Sheet1!#REF!) were deleted. Excel keeps both
        /// forms, and each of them is the #REF! error.
        /// </summary>
        private static bool IsDeletedReference(string text) {
            const string error = "#REF!";
            if (text.StartsWith(error, StringComparison.Ordinal) && text.Length > error.Length) {
                string cells = text.Substring(error.Length);
                return TryParseCellReference(cells, out _) || TryParseAreaReference(cells, out _, out _);
            }

            int separator = text.Length - error.Length - 1;
            if (separator <= 0 || text[separator] != '!' || !text.EndsWith(error, StringComparison.Ordinal)) {
                return false;
            }

            int index = 0;
            if (TrySkipQuotedSheetName(text, ref index)) {
                return index == separator - 1;
            }

            while (index < separator && (char.IsLetterOrDigit(text[index]) || text[index] is '_' or '.')) index++;
            return index == separator;
        }

        private static bool TryResolveExternSheetIndex(
            string sheetName,
            LegacyXlsFormulaNameIndex nameIndex,
            out ushort externSheetIndex) {
            externSheetIndex = 0;
            if (nameIndex.TryGetExternSheetIndex(sheetName, out externSheetIndex)) {
                return true;
            }

            int rangeSeparator = sheetName.IndexOf(':');
            if (rangeSeparator > 0 && rangeSeparator < sheetName.Length - 1 && sheetName.IndexOf(':', rangeSeparator + 1) < 0) {
                string firstSheetName = sheetName.Substring(0, rangeSeparator).Trim();
                string lastSheetName = sheetName.Substring(rangeSeparator + 1).Trim();
                return nameIndex.TryGetExternSheetRangeIndex(firstSheetName, lastSheetName, out externSheetIndex);
            }

            return false;
        }

        private static byte[] BuildCell3dReferenceToken(ushort externSheetIndex, FormulaReference reference) {
            byte[] token = new byte[7];
            token[0] = 0x5a;
            WriteUInt16(token, 1, externSheetIndex);
            WriteUInt16(token, 3, reference.Row);
            WriteUInt16(token, 5, reference.ColumnBits);
            return token;
        }

        private static byte[] BuildArea3dReferenceToken(ushort externSheetIndex, FormulaReference first, FormulaReference last) {
            byte[] token = new byte[11];
            token[0] = 0x5b;
            WriteUInt16(token, 1, externSheetIndex);
            WriteUInt16(token, 3, first.Row);
            WriteUInt16(token, 5, last.Row);
            WriteUInt16(token, 7, first.ColumnBits);
            WriteUInt16(token, 9, last.ColumnBits);
            return token;
        }
    }
}
