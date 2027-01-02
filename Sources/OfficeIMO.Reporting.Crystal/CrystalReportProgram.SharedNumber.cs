using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private CrystalSharedNumberExpression? _sharedProgram;
    private string? SharedNumberName => _sharedProgram?.Symbol;
    private bool _readsSharedTotal;

    // Native flags describe the execution site. The common statement parser owns
    // declaration, expression and type checking in both dialects.
    private bool TryReadSharedNumber(int ordinal, string name, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata,
        CrystalRecordReader formula, CrystalRecordReader wrapper) {
        if (!IsSharedProgram(formula, name, source, out bool basic)) return false;
        const string feature = "Shared number formula";
        Require(_declaredVariables is null && name.Length > 0 && _computedNames.Add(name), feature);
        bool reset = !_isChild && metadata.Remaining == 12 && metadata.PeekByte(0) == (byte)CrystalSavedFieldType.String;
        var role = reset ? SharedNumberRole.Reset : _isChild ? SharedNumberRole.Update : SharedNumberRole.Total;
        var type = reset ? CrystalSavedFieldType.String : CrystalSavedFieldType.Number;
        Require(SharedAttributes(metadata, formula, wrapper, role, basic), feature);
        Require(_isChild ? references.Length > 0 : references.Length == 0, feature);
        var inputs = BindRowInputs(references, feature, caseSensitive: true);
        var program = CrystalDeclarativeFormula.CompileSharedNumber(name, source, basic, role, inputs.Read);
        inputs.CheckUsage();
        if (role == SharedNumberRole.Total) {
            Require(!_readsSharedTotal && string.Equals(SharedNumberName, program.Symbol, StringComparison.OrdinalIgnoreCase), feature);
            _readsSharedTotal = true;
        } else {
            Require(_sharedProgram is null, feature);
            _sharedProgram = program;
        }
        _computedFields.Add(ordinal, new CrystalComputedField(name, type, program));
        return true;
    }

    private static bool IsSharedProgram(CrystalRecordReader formula, string name, string source, out bool basic) {
        basic = false;
        if (formula.Remaining != 19 || formula.PeekByte(6) != 1) return false;
        basic = formula.PeekByte(15) == 1;
        var tokens = new CrystalFormulaTokens(source, name, basic);
        if (!IsWord(tokens.Read(), "WhilePrintingRecords")) return false;
        var separator = tokens.Read();
        if (basic ? separator.Kind != TokenKind.Separator : separator is not { Kind: TokenKind.Symbol, Text: ";" }) return false;
        var first = tokens.Read();
        while (basic && first.Kind == TokenKind.Separator) first = tokens.Read();
        return IsWord(first, "Shared");
    }

    private static bool SharedAttributes(CrystalRecordReader metadata, CrystalRecordReader formula, CrystalRecordReader wrapper,
        SharedNumberRole role, bool basic) {
        byte writes = role == SharedNumberRole.Total ? (byte)0 : (byte)1;
        return (role == SharedNumberRole.Reset ? metadata.Matches([11, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2])
                : metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]))
            && formula.Matches([0, 0, role == SharedNumberRole.Update ? (byte)1 : (byte)0, 0, 0, 0, 1, .. new byte[5],
                writes, 0, 0, basic ? (byte)1 : (byte)0, 0, 0, 0])
            && wrapper.Matches([0, 0, 0, writes]);
    }

    private void ValidateDetailLinks(Dictionary<int, CrystalSubreportInvocation>? invocations, bool versionFourteen) {
        bool selectionLink = _parameterLinks?.Values.Any(link => link.SelectionField.HasValue) == true
            || invocations?.Values.Any(child => child.Links.Any(link => link.SelectionField.HasValue)) == true;
        if (SharedNumberName is null) {
            if (!selectionLink) {
                // No child consumes the predicate in a standalone report. A placement must
                // still prove its selection link and source, even with no shared variables.
                Require(_integerSelectionField is null || invocations is null && !_isChild, "Integer selection without a qualified link");
                return;
            }
            // The same declared equality links active and expanded children.
            // Neither needs a shared variable to consume a parent field.
            if (_isChild) {
                Require(_childBand == ReportBandKind.Detail && _parameterLinks is { Count: 1 }
                    && _parameters.Count == 1 && _selection is ReportRecordSelection.LinkedIntegerEquals,
                    "Linked detail selection");
            } else {
                Require(versionFourteen && _integerSelectionField is not null && _parameters.Count == 0 && _group is null
                    && invocations is { Count: 1 } && invocations.Values.Single() is
                        { Site.Band: ReportBandKind.Detail, Links.Count: 1 } detail
                    && detail.Links[0] is { SourceKind: CrystalLinkSourceKind.Field, SourceType: CrystalSavedFieldType.Int32, SelectionField: not null }
                    && _selection is ReportRecordSelection.RowPredicate predicate
                    && predicate.Field == _integerSelectionField && _integerSelectionField == detail.Links[0].SourceReference,
                    "Integer detail link scope");
            }
            return;
        }
        const string feature = "Shared number detail link";
        Require(!_onDemandChild && invocations?.Values.Any(child => child.IsOnDemand) != true
            && selectionLink && _group is null && _sums.Count == 0 && _runningSumSources.Count == 0
            && _readPassPrograms.Count == 0 && _crossTabAxes.Count == 0 && _chartGrids.Count == 0 && _printConditions.Count == 0, feature);
        if (_isChild) {
            Require(_childBand == ReportBandKind.Detail && _sharedProgram is { Role: SharedNumberRole.Update } && _parameters.Count == 1
                && _selection is ReportRecordSelection.LinkedIntegerEquals && _computedFields.Count == 1, feature);
        } else {
            // The parent may have static captions. An alias of the total could otherwise
            // read the final value before the linked section is printed.
            Require(_computedFields.Values.All(field => field.Expression is CrystalSharedNumberExpression
                || field.Expression?.Definition is ReportExpressionDefinition.Literal), "Shared number formula dependency");
            Require(_readsSharedTotal && _parameters.Count == 0 && _selection is ReportRecordSelection.RowPredicate
                && invocations is { Count: 1 } && invocations.Values.Single() is { Site.Band: ReportBandKind.Detail, Links.Count: 1 } placement
                && placement.Links[0] is { SourceKind: CrystalLinkSourceKind.Field, SourceType: CrystalSavedFieldType.Int32, SelectionField: not null }, feature);
        }
    }
}

internal enum SharedNumberRole { Reset, Update, Total }

internal sealed class CrystalSharedNumberExpression(string source, string name, string symbol, SharedNumberRole role,
    Func<ReportScope, object?[], CancellationToken, object?> execute) : ReportExpression(source) {
    internal SharedNumberRole Role => role;
    internal string Symbol => symbol;

    internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return role switch {
            SharedNumberRole.Reset => scope.LinkedHeader,
            SharedNumberRole.Update => scope.LinkedRunningValue,
            _ => Advance(scope, scope.LinkedTotal, cancellationToken).Display
        };
    }

    internal (double State, string Display) Initialize(ReportScope scope, CancellationToken token) {
        object?[] state = [0d];
        if (execute(scope, state, token) is not string display || display.Length > 1) throw InvalidResult();
        return (CrystalDeclarativeFormula.Finite((double)state[0]!, name), display);
    }

    internal (double State, double Display) Advance(ReportScope scope, double previous, CancellationToken token) {
        object?[] state = [previous];
        try {
            if (execute(scope, state, token) is not double display) throw InvalidResult();
            return (CrystalDeclarativeFormula.Finite((double)state[0]!, name), CrystalDeclarativeFormula.Finite(display, name));
        } catch (ReportException error) when (error.Code == "CRYSTAL_FORMULA_RANGE") {
            throw InvalidResult(error);
        }
    }

    private ReportException InvalidResult(ReportException? inner = null) =>
        new("REPORT_SUBREPORT_TOTAL", name, "The linked formula requires a valid result and finite, non-null state.", inner);
}
