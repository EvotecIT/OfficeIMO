using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal static CrystalDeclarativeFormula CompilePrint(CrystalPrintCondition condition, Func<string, ReferenceKind, Operand> resolve,
        Func<ReportSummaryOperation, string, string?, Operand>? resolveSummary = null,
        CrystalCrossTabBinding? grid = null, CrystalSavedFieldType? fontField = null) {
        CrystalSavedFieldType? currentField = condition.Property switch {
            CrystalPrintProperty.FontColor => fontField,
            CrystalPrintProperty.ObjectVisibility => CrystalSavedFieldType.Number,
            CrystalPrintProperty.DisplayString when condition.DisplaysCurrentNumber => CrystalSavedFieldType.Number,
            CrystalPrintProperty.DisplayString when condition.DisplayFieldType == CrystalSavedFieldType.String => CrystalSavedFieldType.String,
            _ => null
        };
        var parser = new Parser(condition.Name, condition.Source, resolve, condition.Property, currentField,
            basicSyntax: condition.BasicSyntax, resolveSummary: resolveSummary) { Grid = grid };
        var result = parser.ReadPrintResult(condition);
        return new CrystalDeclarativeFormula(condition.Source, result, parser.UsesCurrentField) {
            RequiresGridAlias = parser.UsesGridAlias
        };
    }

    private sealed partial class Parser {
        internal bool UsesCurrentField { get; private set; }

        private Operand ReadPrintSummary() {
            Expect(TokenKind.Symbol, "(");
            string input = Read(TokenKind.Field);
            Require(input.StartsWith("@", StringComparison.Ordinal), "The print summary requires a calculated input.");
            Expect(TokenKind.Symbol, ")");
            return _resolve("Sum of " + input, ReferenceKind.ReportSummary);
        }

        internal Operand ReadPrintResult(CrystalPrintCondition condition) {
            var property = condition.Property;
            Operand result = property switch {
                CrystalPrintProperty.NewPageBefore or CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionVisibility =>
                    Compile(CrystalSavedFieldType.Boolean, declaresCurrentDate: false),
                CrystalPrintProperty.FontColor or CrystalPrintProperty.SectionBackgroundColor => ReadPrintColor(condition),
                CrystalPrintProperty.DisplayString => Compile(CrystalSavedFieldType.String, declaresCurrentDate: false),
                _ => throw _tokens.Unsupported(_current.Offset, "The condition requires an unsupported print property.")
            };
            // This wire profile allows a bound calculated dependency on CurrentDate, not direct use by the print formula.
            Require(!_usesRandom, "The print condition must be stable across layout passes.");
            if (property == CrystalPrintProperty.DisplayString) {
                Require(!condition.DisplaysCurrentNumber || UsesCurrentField, "The display formula must read the current number.");
            }
            // A group break is evaluated at the first row of the group. The producer
            // declares print state but no database, counter or summary dependencies.
            bool groupBreak = property == CrystalPrintProperty.NewPageBefore;
            bool boundary = groupBreak && result.RequiresDetailRows &&
                (result.PrintUsage & ~PrintFields.ExplicitPrint) == PrintFields.AdjacentRecord;
            bool usesPageNumber = condition.AllowsPageNumber && result.PrintUsage == PrintFields.PageNumber;
            bool usesTotal = condition.AllowsReportTotal && result.PrintUsage == PrintFields.ReportSummary && !result.RequiresDetailRows;
            bool usesRepeatedHeader = result.PrintUsage == PrintFields.RepeatedHeader;
            bool sectionCounter = property == CrystalPrintProperty.SectionBackgroundColor &&
                !condition.UsesCalculatedBackgroundPredicate && condition.References.Length == 1;
            bool usesRecordNumber = (condition.UsesRecordNumber || sectionCounter) &&
                result.PrintUsage == PrintFields.AdjacentRecord && result.RequiresDetailRows;
            Require(_current.Kind == TokenKind.End && !_usesCurrentDate && condition.UsesRepeatedHeader == usesRepeatedHeader
                && (groupBreak ? boundary : result.PrintUsage == PrintFields.None || usesPageNumber || usesTotal || usesRepeatedHeader || usesRecordNumber),
                "The condition contains unsupported syntax or print dependencies.");
            Require(result.Depth <= MaximumEvaluationDepth, "The condition exceeds the evaluation depth limit.");
            return result;
        }

        private Operand ReadBoolean(int depth = 0) {
            var test = ReadCondition(depth);
            return new Operand(CrystalSavedFieldType.Boolean, test.RequiresDetailRows,
                (scope, token) => test.Evaluate(scope, token), test.Depth, test.PrintUsage, Definition: test.Definition);
        }
    }
}
