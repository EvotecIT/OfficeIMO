using OfficeIMO.Excel.LegacyXls.Write;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Encodes A1 formula text as the parsed-formula structure of BIFF12 records.
    /// </summary>
    internal static class XlsbFormulaEncoder {
        private const int MaxFormulaCharacters = 8_192;
        private const int MaximumNestingDepth = 64;
        private const int MaximumTokenBytes = 16_384;

        internal static bool TryEncode(string formulaText, out byte[] formulaPayload, out string? reason, bool arrayFormula = false) =>
            TryEncode(formulaText, LegacyXlsFormulaNameIndex.Empty, -1, null, out formulaPayload, out reason, arrayFormula);

        /// <remarks>declare returns the one-based BrtName index of a name that the workbook doesn't define: a future function in its
        /// canonical _xlfn. spelling, a name of LET or LAMBDA, an undefined function or, with true, any other undefined name. It
        /// returns null when the target workbook cannot provide the name.</remarks>
        internal static bool TryEncode(string formulaText, LegacyXlsFormulaNameIndex names, int sheetIndex, Func<ushort, ushort>? mapExternal,
            out byte[] formulaPayload, out string? reason, bool arrayFormula = false, byte resultClass = 0,
            Func<string, bool, uint?>? declare = null, XlsbTableReferenceIndex? tables = null, XlsbExternalReferences? otherWorkbooks = null,
            XlsbFormulaShapes? shapes = null, XlsbFormulaParser.PivotNameReader? pivotNames = null) {
            formulaPayload = Array.Empty<byte>();
            reason = null;
            ArgumentNullException.ThrowIfNull(formulaText);
            if (formulaText.Length > MaxFormulaCharacters) {
                reason = $"Formula text exceeds the supported limit of {MaxFormulaCharacters} characters.";
                return false;
            }
            bool hasShape = shapes != null && shapes.TryRead(formulaText, sheetIndex, arrayFormula, resultClass);
            if (hasShape && shapes!.TryEncode(out formulaPayload)) return true;
            if (ExceedsSyntacticNestingLimit(formulaText)) {
                reason = $"Formula syntactic nesting exceeds the supported depth of {MaximumNestingDepth}.";
                return false;
            }
            var parser = new XlsbFormulaParser(formulaText, names, sheetIndex, mapExternal, declare, tables, otherWorkbooks,
                // Excel stores names without a definition in cells. The formulas of names and rules ask for a class of their own.
                allowsUndefinedNames: resultClass == 0, pivotNames: pivotNames);
            if (!parser.TryParse(out byte[] biff12Tokens, out byte[] extra, out reason)) return false;
            if (biff12Tokens.Length == 0 || biff12Tokens.Length > MaximumTokenBytes) {
                reason = "The encoded formula is outside the XLSB formula-token size limit.";
                return false;
            }

            if (resultClass == 0) resultClass = arrayFormula ? ExcelNativeFormulaOperandTypes.Array : ExcelNativeFormulaOperandTypes.Value;
            if (!ExcelNativeFormulaOperandTypes.TryApply(biff12Tokens, binary12: true, resultClass, out reason, parser.CalledNames)) return false;
            using var payload = new MemoryStream(checked(biff12Tokens.Length + extra.Length + 10));
            WriteUInt16(payload, 0); // grbit
            WriteUInt32(payload, checked((uint)biff12Tokens.Length));
            payload.Write(biff12Tokens, 0, biff12Tokens.Length);
            WriteUInt32(payload, checked((uint)extra.Length)); // cb
            payload.Write(extra, 0, extra.Length); // rgcb: the data of arrays and of tables in other workbooks, in token order
            formulaPayload = payload.ToArray();
            if (hasShape) shapes!.Add(formulaPayload, biff12Tokens.Length);
            return true;
        }

        private static bool ExceedsSyntacticNestingLimit(string formulaText) {
            int parenthesisDepth = 0;
            int unaryRun = 0;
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
                } else if (current == '*' || current == '/' || current == '^' ||
                           current == '&' || current == '=' || current == '<' ||
                           current == '>' || current == '%') {
                    unaryRun = 0;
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
