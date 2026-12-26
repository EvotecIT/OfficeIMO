using OfficeIMO.Excel.LegacyXls.Write;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Encodes A1 formula text as the parsed-formula structure of BIFF12 records.
    /// </summary>
    internal static class XlsbFormulaEncoder {
        private const int MaxFormulaCharacters = 8_192;
        private const int MaximumNestingDepth = 64;
        private const int MaximumFormulaOperators = 256;
        private const int MaximumTokenBytes = 16_384;

        internal static bool TryEncode(string formulaText, out byte[] formulaPayload, out string? reason, bool arrayFormula = false) =>
            TryEncode(formulaText, LegacyXlsFormulaNameIndex.Empty, -1, null, out formulaPayload, out reason, arrayFormula);

        /// <remarks>futureFunctions returns the one-based BrtName index of a future-function name (its canonical
        /// _xlfn. spelling), or null when the target workbook cannot provide that name.</remarks>
        internal static bool TryEncode(string formulaText, LegacyXlsFormulaNameIndex names, int sheetIndex, Func<ushort, ushort>? mapExternal,
            out byte[] formulaPayload, out string? reason, bool arrayFormula = false, byte resultClass = 0,
            Func<string, uint?>? futureFunctions = null, XlsbTableReferenceIndex? tables = null, XlsbExternalReferences? otherWorkbooks = null) {
            formulaPayload = Array.Empty<byte>();
            reason = null;
            ArgumentNullException.ThrowIfNull(formulaText);
            if (formulaText.Length > MaxFormulaCharacters) {
                reason = $"Formula text exceeds the supported limit of {MaxFormulaCharacters} characters.";
                return false;
            }
            if (ExceedsSyntacticNestingLimit(formulaText)) {
                reason = $"Formula syntactic nesting exceeds the supported depth of {MaximumNestingDepth}.";
                return false;
            }
            var parser = new XlsbFormulaParser(formulaText, names, sheetIndex, mapExternal, futureFunctions, tables, otherWorkbooks);
            if (!parser.TryParse(out byte[] biff12Tokens, out byte[] extra, out reason)) return false;
            if (biff12Tokens.Length == 0 || biff12Tokens.Length > MaximumTokenBytes) {
                reason = "The encoded formula is outside the XLSB formula-token size limit.";
                return false;
            }

            if (resultClass == 0) resultClass = arrayFormula ? ExcelNativeFormulaOperandTypes.Array : ExcelNativeFormulaOperandTypes.Value;
            if (!ExcelNativeFormulaOperandTypes.TryApply(biff12Tokens, binary12: true, resultClass, out reason)) return false;
            using var payload = new MemoryStream(checked(biff12Tokens.Length + extra.Length + 10));
            WriteUInt16(payload, 0); // grbit
            WriteUInt32(payload, checked((uint)biff12Tokens.Length));
            payload.Write(biff12Tokens, 0, biff12Tokens.Length);
            WriteUInt32(payload, checked((uint)extra.Length)); // cb
            payload.Write(extra, 0, extra.Length); // rgcb: one PtgExtraArray per PtgArray, in token order
            formulaPayload = payload.ToArray();
            return true;
        }

        private static bool ExceedsSyntacticNestingLimit(string formulaText) {
            int parenthesisDepth = 0;
            int unaryRun = 0;
            int operators = 0;
            bool quoted = false;
            for (int index = 0; index < formulaText.Length; index++) {
                char current = formulaText[index];
                if (current == '"') {
                    if (quoted && index + 1 < formulaText.Length && formulaText[index + 1] == '"') {
                        index++;
                        continue;
                    }
                    quoted = !quoted;
                    unaryRun = 0;
                    continue;
                }
                if (quoted) continue;
                if (current == '(') {
                    parenthesisDepth++;
                    if (parenthesisDepth > MaximumNestingDepth) return true;
                    unaryRun = 0;
                } else if (current == ')') {
                    if (parenthesisDepth > 0) parenthesisDepth--;
                    unaryRun = 0;
                } else if (current == '+' || current == '-') {
                    unaryRun++;
                    if (unaryRun > MaximumNestingDepth) return true;
                    if (++operators > MaximumFormulaOperators) return true;
                } else if (current == '*' || current == '/' || current == '^' ||
                           current == '&' || current == '=' || current == '<' ||
                           current == '>' || current == '%') {
                    unaryRun = 0;
                    if (++operators > MaximumFormulaOperators) return true;
                } else if (!char.IsWhiteSpace(current)) {
                    unaryRun = 0;
                }
            }
            return false;
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }
    }
}
