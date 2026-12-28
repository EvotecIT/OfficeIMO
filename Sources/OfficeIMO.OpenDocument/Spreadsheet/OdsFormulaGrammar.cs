using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

/// <summary>Checks that an expression is complete, so that a rule never carries a formula that another application refuses to open.</summary>
internal static class OdsFormulaGrammar {
    private const int MaximumDepth = 64;

    /// <summary>Whether an OpenFormula expression without its prefix has an operand wherever one belongs. Functions are not looked up.</summary>
    internal static bool IsExpression(string? expression) {
        if (string.IsNullOrWhiteSpace(expression)) return false;
        SpreadsheetFormulaSyntaxTree syntax = SpreadsheetFormulaSyntaxTree.Parse("of:=" + expression!.Trim(), SpreadsheetFormulaDialect.OpenFormula);
        return syntax.IsValid && IsExpression(syntax.Root.Children, 0);
    }

    private static bool IsExpression(IReadOnlyList<SpreadsheetFormulaSyntaxNode> nodes, int depth) {
        if (depth > MaximumDepth) return false;
        bool operand = false;
        foreach (SpreadsheetFormulaSyntaxNode node in nodes) {
            if (node.Kind != SpreadsheetFormulaSyntaxKind.Token) {
                if (operand || !HoldsExpressions(node, depth)) return false;
                operand = true;
                continue;
            }
            switch (node.TokenKind) {
                case SpreadsheetFormulaTokenKind.Prefix or SpreadsheetFormulaTokenKind.Whitespace:
                    break;
                case SpreadsheetFormulaTokenKind.NumberLiteral or SpreadsheetFormulaTokenKind.StringLiteral or SpreadsheetFormulaTokenKind.ErrorLiteral
                    or SpreadsheetFormulaTokenKind.Identifier or SpreadsheetFormulaTokenKind.Reference:
                    if (operand) return false;
                    operand = true;
                    break;
                case SpreadsheetFormulaTokenKind.Operator when node.Text == "%":
                    if (!operand) return false;
                    break;
                case SpreadsheetFormulaTokenKind.Operator or SpreadsheetFormulaTokenKind.UnionOperator or SpreadsheetFormulaTokenKind.IntersectionOperator:
                    // Only a sign can stand before its operand.
                    if (!operand && node.Text is not ("+" or "-")) return false;
                    operand = false;
                    break;
                default:
                    return false;
            }
        }
        return operand;
    }

    /// <summary>Reads the parts between the delimiters of a call, parentheses or an array. An argument of a call can be empty.</summary>
    private static bool HoldsExpressions(SpreadsheetFormulaSyntaxNode node, int depth) {
        bool call = node.Kind == SpreadsheetFormulaSyntaxKind.FunctionCall;
        var part = new List<SpreadsheetFormulaSyntaxNode>();
        int parts = 0;
        bool Close() {
            bool empty = part.All(static item => item.TokenKind == SpreadsheetFormulaTokenKind.Whitespace && item.Kind == SpreadsheetFormulaSyntaxKind.Token);
            bool valid = empty ? call : IsExpression(part, depth + 1);
            part.Clear();
            parts++;
            return valid;
        }
        bool named = !call, opened = false;
        foreach (SpreadsheetFormulaSyntaxNode child in node.Children) {
            SpreadsheetFormulaTokenKind? kind = child.Kind == SpreadsheetFormulaSyntaxKind.Token ? child.TokenKind : null;
            if (!opened) {
                if (kind == SpreadsheetFormulaTokenKind.OpenDelimiter) opened = named;
                else if (kind == SpreadsheetFormulaTokenKind.Identifier) named = true;
                else if (kind != SpreadsheetFormulaTokenKind.Whitespace) return false;
            } else if (kind is SpreadsheetFormulaTokenKind.ArgumentSeparator or SpreadsheetFormulaTokenKind.ArrayColumnSeparator
                or SpreadsheetFormulaTokenKind.ArrayRowSeparator or SpreadsheetFormulaTokenKind.CloseDelimiter) {
                if (!Close()) return false;
            } else {
                part.Add(child);
            }
        }
        return opened && part.Count == 0 && (parts == 1 || node.Kind != SpreadsheetFormulaSyntaxKind.ParenthesizedExpression);
    }
}
