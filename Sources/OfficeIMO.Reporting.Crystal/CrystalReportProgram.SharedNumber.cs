using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private string? _sharedNumber;
    private string? _linkedSumField;
    private bool _readsSharedTotal;

    // Recognize a closed set of print statements. Evaluation uses the prepared
    // child rows, so measuring a band twice cannot repeat an assignment.
    private bool TryReadSharedNumber(int ordinal, string name, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata,
        CrystalRecordReader formula, CrystalRecordReader wrapper) {
        if (!source.StartsWith("WhilePrintingRecords", StringComparison.OrdinalIgnoreCase)) return false;
        var tokens = new CrystalFormulaTokens(source, name);
        if (!IsWord(tokens.Read(), "WhilePrintingRecords") || tokens.Read() is not { Kind: TokenKind.Symbol, Text: ";" } || !IsWord(tokens.Read(), "Shared")) return false;
        const string feature = "Shared number formula";
        Require(IsWord(tokens.Read(), "NumberVar") && _declaredVariables is null && name.Length > 0 && _computedNames.Add(name), feature);
        var variable = tokens.Read();
        Require(variable.Kind == TokenKind.Word && !CrystalFormulaTokens.IsReservedVariableWord(variable.Text)
            && (_sharedNumber is null || IsWord(variable, _sharedNumber)), feature);
        var next = tokens.Read();
        bool reset = next is { Kind: TokenKind.Symbol, Text: ":=" };
        var role = reset ? SharedNumberRole.Reset : _isChild ? SharedNumberRole.Add : SharedNumberRole.Total;
        var type = reset ? CrystalSavedFieldType.String : CrystalSavedFieldType.Number;
        Require(reset ? metadata.Matches([11, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2])
            : metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), feature);
        Require(formula.Matches([0, 0, _isChild ? (byte)1 : (byte)0, 0, 0, 0, 1, .. new byte[5],
                role == SharedNumberRole.Total ? (byte)0 : (byte)1, .. new byte[6]])
            && wrapper.Matches([0, 0, 0, role == SharedNumberRole.Total ? (byte)0 : (byte)1]), feature);
        if (reset) {
            Require(!_isChild && _sharedNumber is null && references.Length == 0
                && tokens.Read() is { Kind: TokenKind.Integer, Text: "0" }
                && tokens.Read() is { Kind: TokenKind.Symbol, Text: ";" }
                && tokens.Read() is { Kind: TokenKind.String, Text.Length: 0 }, feature);
        } else {
            Require(next is { Kind: TokenKind.Symbol, Text: ";" } && IsWord(tokens.Read(), variable.Text), feature);
            if (_isChild) {
                Require(_sharedNumber is null && references.Length == 1 && references[0].Pool == 0
                    && Resolve(references[0]).Type == CrystalSavedFieldType.Number
                    && tokens.Read() is { Kind: TokenKind.Symbol, Text: ":=" }
                    && IsWord(tokens.Read(), variable.Text) && tokens.Read() is { Kind: TokenKind.Symbol, Text: "+" }
                    && tokens.Read() is { Kind: TokenKind.Field } field && field.Text == references[0].Name
                    && tokens.Read() is { Kind: TokenKind.Symbol, Text: ";" } && IsWord(tokens.Read(), variable.Text), feature);
                _linkedSumField = references[0].Name;
            } else {
                Require(_sharedNumber is not null && !_readsSharedTotal && references.Length == 0, feature);
                _readsSharedTotal = true;
            }
        }
        Require(tokens.Read().Kind == TokenKind.End, feature);
        _sharedNumber ??= variable.Text;
        _computedFields.Add(ordinal, new CrystalComputedField(name, type, new CrystalSharedNumberExpression(source, role)));
        return true;
    }

    private void ValidateSharedNumber(Dictionary<int, CrystalSubreportInvocation>? invocations) {
        bool selectionLink = _parameterLinks?.Values.Any(link => link.SelectionField.HasValue) == true
            || invocations?.Values.Any(child => !child.IsOnDemand && child.Links.Any(link => link.SelectionField.HasValue)) == true;
        if (_sharedNumber is null && !selectionLink) return;
        const string feature = "Shared number detail link";
        Require(_sharedNumber is not null && selectionLink && _group is null && _sums.Count == 0 && _runningSumSources.Count == 0
            && _readPassNumbers.Count == 0 && _crossTabAxes.Count == 0 && _chartGrids.Count == 0 && _printConditions.Count == 0, feature);
        if (_isChild) {
            Require(_childBand == ReportBandKind.Detail && _linkedSumField is not null && _parameters.Count == 1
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

internal enum SharedNumberRole { Reset, Add, Total }

internal sealed class CrystalSharedNumberExpression(string source, SharedNumberRole role) : ReportExpression(source) {
    internal SharedNumberRole Role => role;

    internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return role switch {
            SharedNumberRole.Reset => string.Empty,
            SharedNumberRole.Add => scope.LinkedRunningValue,
            _ => scope.LinkedTotal
        };
    }
}
