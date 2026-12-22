using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string DeletedReference = "#REF!";

        /// <summary>
        /// Reads a deleted reference that keeps its sheet or its address, such as <c>Data!#REF!</c> or <c>#REF!$A$1</c>,
        /// as the plain error it evaluates to. Text literals stay unchanged.
        /// </summary>
        private static string ReduceDeletedReferences(string formula) {
            int next = formula.IndexOf(DeletedReference, StringComparison.OrdinalIgnoreCase);
            if (next < 0 || formula.Length == DeletedReference.Length) return formula;

            var reduced = new StringBuilder(formula.Length);
            int index = 0;
            while (index < formula.Length) {
                char value = formula[index];
                if (value is '"' or '\'') {
                    int end = FindClosingQuote(formula, index);
                    reduced.Append(formula, index, end - index);
                    index = end;
                    continue;
                }
                // Table column names may contain quotes and "#REF!" themselves.
                if (value == '[' && TryFindStructuredReferenceEnd(formula, index, out int referenceEnd)) {
                    reduced.Append(formula, index, referenceEnd - index);
                    index = referenceEnd;
                    continue;
                }
                if (value != '#' || !IsDeletedReferenceAt(formula, index)) {
                    reduced.Append(value);
                    index++;
                    continue;
                }

                reduced.Length = FindOperandStart(reduced);
                reduced.Append(DeletedReference);
                index += DeletedReference.Length;
                do {
                    while (index < formula.Length && IsDeletedReferenceAt(formula, index)) index += DeletedReference.Length;
                    index += ReadReferenceLength(formula, index);
                    int other = index + 1;
                    // A range with a deleted end is deleted as well.
                    if (index >= formula.Length || formula[index] != ':'
                        || !IsDeletedReferenceAt(formula, other) && ReadReferenceLength(formula, other) == 0) break;
                    index = other;
                } while (true);
            }
            return reduced.ToString();
        }

        private static bool IsDeletedReferenceAt(string formula, int index) =>
            string.Compare(formula, index, DeletedReference, 0, DeletedReference.Length, StringComparison.OrdinalIgnoreCase) == 0;

        private static int FindClosingQuote(string formula, int start) {
            char quote = formula[start];
            for (int index = start + 1; index < formula.Length; index++) {
                if (formula[index] != quote) continue;
                if (index + 1 < formula.Length && formula[index + 1] == quote) index++;
                else return index + 1;
            }
            return formula.Length;
        }

        private static int ReadReferenceLength(string formula, int index) =>
            index < formula.Length
            && ExcelFormulaReferenceRewriter.TryReadReferenceAt(formula, index, out ExcelFormulaReferenceCandidate? reference)
            && reference != null ? reference.Length : 0;

        /// <summary>Finds where the sheet name, or the first half of a range, that ends <paramref name="text"/> starts.</summary>
        private static int FindOperandStart(StringBuilder text) {
            int start = text.Length;
            if (start == 0 || text[start - 1] is not ('!' or ':')) return start;
            while (start > 0) {
                char value = text[start - 1];
                if (value == '\'') {
                    int open = start - 2;
                    while (open >= 0 && (text[open] != '\'' || open > 0 && text[open - 1] == '\'')) open -= text[open] == '\'' ? 2 : 1;
                    if (open < 0) break;
                    start = open;
                } else if (char.IsLetterOrDigit(value) || value is '!' or ':' or '$' or '_' or '.' or '\\' or '[' or ']') {
                    start--;
                } else {
                    break;
                }
            }
            // A function that returns the first half, as in INDEX(...):Data!#REF!, is still an operand of the range.
            return start < text.Length && text[start] == ':' ? start + 1 : start;
        }
    }
}
