using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string DeletedReference = "#REF!";

        /// <summary>
        /// Reads a deleted reference that keeps its sheet or its address, such as <c>Data!#REF!</c> or <c>#REF!$A$1</c>,
        /// as the plain error it evaluates to. Text literals stay unchanged.
        /// </summary>
        private static string ReduceDeletedReferences(string formula) {
            // Nearly every formula has no deleted reference, and one character tells.
            if (formula.IndexOf('#') < 0) return formula;
            int next = formula.IndexOf(DeletedReference, StringComparison.OrdinalIgnoreCase);
            if (next < 0 || formula.Length == DeletedReference.Length) return formula;

            var reduced = new StringBuilder(formula.Length);
            int index = 0;
            // Where the operand being copied starts, counting quoted names, table columns and call arguments as part of it.
            int operandStart = 0;
            var openOperands = new Stack<int>();
            while (index < formula.Length) {
                char value = formula[index];
                if (value is '"' or '\'') {
                    int end = FindClosingQuote(formula, index);
                    reduced.Append(formula, index, end - index);
                    if (value == '"') operandStart = reduced.Length;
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
                    if (value == '(') openOperands.Push(operandStart);
                    if (value == ')' && openOperands.Count > 0) operandStart = openOperands.Pop();
                    else if (!char.IsLetterOrDigit(value) && value is not ('!' or ':' or '$' or '_' or '.' or '\\')) operandStart = reduced.Length;
                    index++;
                    continue;
                }

                // The error replaces its sheet name and the first half of its range, also when a function returns that half.
                if (reduced.Length == 0 || reduced[reduced.Length - 1] is not ('!' or ':')) operandStart = reduced.Length;
                reduced.Length = operandStart;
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
    }
}
