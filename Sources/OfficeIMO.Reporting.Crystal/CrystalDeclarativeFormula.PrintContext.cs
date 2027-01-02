using System.Globalization;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        // These are host values for one evaluation. They can participate in a filter
        // before pagination or in a formula whose authored phase is the print pass.
        internal bool PrintContext { get; init; }
        private bool _usesHostContext;
        internal bool RequiresFreshRows => _usesHostContext || _usesRandom;

        private PrintFields UseHostContext() {
            _usesHostContext = true;
            return PrintContext ? PrintFields.ExplicitPrint : PrintFields.None;
        }

        private Operand ContextText(string property, Func<ReportFormulaContext, string?> read, bool timeZone = false) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.String, false, (scope, _) => {
                string text = read(scope.Context) ?? throw MissingContext(property);
                if (text.Length > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                scope.SpendWork(1L + text.Length);
                if (timeZone) FormulaZone.Parse(text, name);
                return text;
            }, PrintUsage: UseHostContext());
        }

        private static ReportException MissingContext(string property) => new("REPORT_CONTEXT_MISSING", property,
            "The host has not supplied a report value required by this formula.");

        private Operand ReadGroupingLevel() {
            Expect(TokenKind.Symbol, "(");
            string field = Read(TokenKind.Field);
            Expect(TokenKind.Symbol, ")");
            return ResolveReference(field, ReferenceKind.GroupLevel);
        }

        private Operand ReadHierarchy(int depth, bool countChildren) {
            var level = ReadNumberArgument(depth);
            string name = _name;
            var result = Call(CrystalSavedFieldType.Number, [level], (arguments, scope, _) => {
                int requested = Integer(arguments[0], int.MinValue, int.MaxValue, name);
                // The native hierarchy reader accepts a single parent-child group.
                if (countChildren) return requested == 1 ? (double)scope.HierarchicalChildren : -1d;
                if (requested == 1 && scope.HierarchyDepth is int current) return current + 1d;
                throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", name, "The requested hierarchy is unavailable.");
            }, integer: true);
            return result with { PrintUsage = result.PrintUsage | PrintFields.GroupContext };
        }

        // Orientation has two named values. It cannot participate in numeric
        // arithmetic and does not depend on a particular printer's enum values.
        private Condition ReadOrientation() {
            bool? left = Value();
            string operation = Read(TokenKind.Symbol);
            Require(operation is "=" or "<>", "Orientation supports equality and inequality.");
            bool? right = Value();
            string name = _name;
            return new Condition(false, (scope, _) => {
                if ((left is null || right is null) && scope.Landscape is null)
                    throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", name, "The page orientation is unavailable.");
                return ((left ?? scope.Landscape) == (right ?? scope.Landscape)) == (operation == "=");
            }, 1, PrintFields.ExplicitPrint, null);

            bool? Value() {
                if (Take(TokenKind.Word, "crLandscape")) return true;
                if (Take(TokenKind.Word, "crPortrait")) return false;
                Expect(TokenKind.Word, "CurrentPageOrientation");
                return null;
            }
        }

        private Operand TimeZoneText(bool refresh) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.String, false, (scope, _) => {
                TimeSpan offset;
                if (refresh) {
                    offset = scope.RefreshedAt?.Offset ?? throw new ReportException("REPORT_DATA_REFRESH_MISSING",
                        nameof(ReportData.RefreshedAt), "Supply the refresh instant with its offset.");
                } else {
                    if (scope.PrintTimeZone is not { SupportsDaylightSavingTime: false } zone)
                        throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", name, "PrintTimeZone requires a fixed-offset time zone.");
                    offset = zone.BaseUtcOffset;
                }
                string label = offset == TimeSpan.Zero ? "UTC" :
                    "UTC" + (offset < TimeSpan.Zero ? "-" : "+") + offset.Duration().ToString(@"hh\:mm", CultureInfo.InvariantCulture);
                return label + "," + (-(int)offset.TotalMinutes).ToString(CultureInfo.InvariantCulture);
            }, PrintUsage: refresh ? PrintFields.DataRefresh : PrintFields.ExplicitPrint);
        }
    }
}
