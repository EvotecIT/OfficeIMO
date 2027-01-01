using System.Text;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private const int MaxTextArrayItems = 1000;

        // Bind single assignments to immutable operands. No local values survive a row or a run.
        private Operand ReadLocalText() {
            if (Take(TokenKind.Word, "StringVar")) return ReadSplitArray();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            do {
                Expect(TokenKind.Word, "NumberVar");
                Require(names.Count < 8 && names.Add(ReadLocalName()), "Expected distinct local search positions.");
                Expect(TokenKind.Symbol, ";");
            } while (Take(TokenKind.Word, "Local"));
            var positions = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var assignments = new List<Operand>();
            while (names.Count != 0) {
                string name = Read(TokenKind.Word);
                Require(names.Remove(name), "The search position must be declared and assigned once.");
                Expect(TokenKind.Symbol, ":=");
                Expect(TokenKind.Word, "InStr");
                Expect(TokenKind.Symbol, "(");
                var position = TextFunction("INSTR", ReadArguments(0));
                Require(position.PrintUsage == PrintFields.None, "A local search cannot depend on print state.");
                positions.Add(name, assignments.Count);
                assignments.Add(NumberAsText(position, 0));
                Expect(TokenKind.Symbol, ")");
                Expect(TokenKind.Symbol, ";");
            }
            var order = new List<int>();
            var separators = new List<string>();
            do {
                Expect(TokenKind.Word, "ToText");
                Expect(TokenKind.Symbol, "(");
                string name = Read(TokenKind.Word);
                Require(positions.TryGetValue(name, out var value), "Expected a declared search position.");
                positions.Remove(name);
                Expect(TokenKind.Symbol, ",");
                Expect(TokenKind.Integer, "0");
                Expect(TokenKind.Symbol, ")");
                order.Add(value);
                if (!Take(TokenKind.Symbol, "&")) break;
                separators.Add(Read(TokenKind.String));
                Expect(TokenKind.Symbol, "&");
            } while (true);
            Require(positions.Count == 0, "The result must use every assigned search position.");
            string location = _name;
            return new Operand(CrystalSavedFieldType.String, assignments.Any(term => term.RequiresDetailRows), (scope, token) => {
                // A missing value stops evaluation before the next assignment, regardless of display order.
                var values = new string[assignments.Count];
                for (int i = 0; i < assignments.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    if (assignments[i].Value(scope, token) is not string value) return null;
                    values[i] = value;
                }
                var result = new StringBuilder();
                for (int i = 0; i < order.Count; i++) {
                    AppendTerm(result, i == 0 ? string.Empty : separators[i - 1], values[order[i]], scope, location);
                }
                return result.ToString();
            }, 1 + assignments.Max(term => term.Depth));
        }

        private string ReadLocalName() {
            string name = Read(TokenKind.Word);
            Require(!CrystalFormulaTokens.IsReservedVariableWord(name), "Expected a local variable name.");
            return name;
        }

        private Operand ReadSplitArray() {
            Expect(TokenKind.Word, "Array");
            string variable = ReadLocalName();
            Expect(TokenKind.Symbol, ";");
            Expect(TokenKind.Word, variable);
            Expect(TokenKind.Symbol, ":=");
            Expect(TokenKind.Word, "Split");
            Expect(TokenKind.Symbol, "(");
            var input = TextInput(0);
            Require(input.PrintUsage == PrintFields.None, "A local array cannot depend on print state.");
            Expect(TokenKind.Symbol, ",");
            string delimiter = Read(TokenKind.String);
            Require(delimiter.Length == 1 && !char.IsSurrogate(delimiter[0]), "Split requires a single-character delimiter.");
            Expect(TokenKind.Symbol, ")");
            Expect(TokenKind.Symbol, ";");
            string? separator = null;
            int index = 0;
            if (Take(TokenKind.Word, "Join")) {
                Expect(TokenKind.Symbol, "(");
                Expect(TokenKind.Word, variable);
                Expect(TokenKind.Symbol, ",");
                separator = Read(TokenKind.String);
                Expect(TokenKind.Symbol, ")");
            } else {
                Expect(TokenKind.Word, variable);
                Expect(TokenKind.Symbol, "[");
                index = ReadTextCount(positive: true) - 1;
                Require(index < MaxTextArrayItems, "The array index exceeds the item limit.");
                Expect(TokenKind.Symbol, "]");
            }
            string name = _name;
            return MapText(input, (text, scope) => {
                var parts = text.Split([delimiter[0]], MaxTextArrayItems + 1);
                if (parts.Length > MaxTextArrayItems || index >= parts.Length)
                    throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The split array exceeds its limit or lacks the requested element.");
                if (separator is null) return parts[index];
                long size = text.Length + (long)(parts.Length - 1) * (separator.Length - 1);
                if (size > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                scope.SpendWork(size);
                return string.Join(separator, parts);
            });
        }

        private Operand ReadJoinedList(int depth) {
            Expect(TokenKind.Symbol, "[");
            var terms = new List<Operand>();
            do {
                Require(terms.Count < MaxTextArrayItems, "The text array exceeds the item limit.");
                terms.Add(TextInput(depth));
            } while (Take(TokenKind.Symbol, ","));
            Expect(TokenKind.Symbol, "]");
            Expect(TokenKind.Symbol, ",");
            return JoinTerms(terms, Read(TokenKind.String));
        }

        private static void AppendTerm(StringBuilder result, string separator, string text, ReportScope scope, string name) {
            int extra = text.Length + separator.Length;
            if (extra > CrystalFormulaTokens.MaximumStringCharacters - result.Length) throw StringTooLong(name);
            scope.SpendWork(extra + 1L);
            result.Append(separator).Append(text);
        }

        private Operand JoinTerms(List<Operand> terms, string separator) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.String, terms.Any(term => term.RequiresDetailRows), (scope, token) => {
                var result = new StringBuilder();
                for (int i = 0; i < terms.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    if (terms[i].Value(scope, token) is not string text) return null;
                    AppendTerm(result, i == 0 ? string.Empty : separator, text, scope, name);
                }
                return result.ToString();
            }, 1 + terms.Max(term => term.Depth), terms.Aggregate(PrintFields.None, (usage, term) => usage | term.PrintUsage));
        }
    }
}
