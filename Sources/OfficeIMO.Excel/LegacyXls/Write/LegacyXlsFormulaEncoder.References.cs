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

            // Without a list of the sheets, only the spelling tells a sheet name from the start of a longer expression.
            if (nameIndex.IsStreaming && !StartsWithSheetQualifier(text.Trim())) return false;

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

        /// <summary>Whether the text up to its only separating exclamation mark is one quoted sheet qualifier, or plain names such as Sheet1 or Jan:Mar.</summary>
        private static bool StartsWithSheetQualifier(string text) {
            int index = 0;
            if (TrySkipQuotedSheetName(text, ref index)) index++;
            else while (index < text.Length && (IsPlainSheetNameCharacter(text[index]) || text[index] == ':')) index++;
            return index > 0 && index < text.Length && text[index] == '!' && text.IndexOf('!', index + 1) < 0;
        }

        // Every operator is ASCII. Combining marks and surrogate pairs are not, and aren't letters either.
        private static bool IsPlainSheetNameCharacter(char value) => char.IsLetterOrDigit(value) || value is '_' or '.' or > '\x7f';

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

            while (index < separator && IsPlainSheetNameCharacter(text[index])) index++;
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
