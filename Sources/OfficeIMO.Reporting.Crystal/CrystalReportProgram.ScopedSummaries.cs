using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private void ReadStatisticSource(int ordinal, string name, string source, (string Name, int Pool, int Index)[] references,
        CrystalRecordReader metadata, CrystalRecordReader attributes, bool basic) {
        Require(ReadDeclarativeType(metadata) == CrystalSavedFieldType.Number
            && attributes.Matches([0, 0, 1, 0, 1, .. new byte[10], basic ? (byte)1 : (byte)0, 0, 0, 0]), "Report statistic attributes");
        _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, source, CrystalSavedFieldType.Number, references,
            null, true, false, IsBasicSyntax: basic, RequiresReportSummary: true, UsesStatistics: true));
    }

    private bool TryReadReportTotal(int ordinal, string name, string source, (string Name, int Pool, int Index)[] references,
        CrystalRecordReader metadata, CrystalRecordReader attributes, CrystalFormulaTokens.Token first) {
        if (attributes.Remaining != 19 || attributes.PeekByte(4) != 1) return false;
        if (IsWord(first, "Sum")) {
            bool declared = references.Length == 1 && references[0].Pool == 2
                && references[0].Name.StartsWith("Sum of @", StringComparison.Ordinal);
            if (!declared && references.Length != 0) return false;
            var tokens = new CrystalFormulaTokens(source, name);
            tokens.Read();
            if (tokens.Read() is not { Kind: CrystalFormulaTokens.TokenKind.Symbol, Text: "(" } || tokens.Read() is not { Kind: CrystalFormulaTokens.TokenKind.Field } input) return false;
            bool calculated = input.Text.StartsWith("@", StringComparison.Ordinal);
            if (!declared && calculated) return false;
            if (!declared) {
                ReadStatisticSource(ordinal, name, source, references, metadata, attributes, basic: false);
                return true;
            }
            Require(calculated
                && tokens.Read() is { Kind: CrystalFormulaTokens.TokenKind.Symbol, Text: ")" }
                && tokens.Read().Kind == CrystalFormulaTokens.TokenKind.End
                && ReadDeclarativeType(metadata) == CrystalSavedFieldType.Number
                && attributes.Matches([0, 0, 1, 0, 1, .. new byte[14]]), "Unqualified report sum");
            _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, source, CrystalSavedFieldType.Number, references,
                null, true, false, input.Text, RequiresReportSummary: true));
            return true;
        }

        if (references.Length == 0 && first.Kind == CrystalFormulaTokens.TokenKind.Word && CrystalDeclarativeFormula.Statistic(first.Text).HasValue) {
            ReadStatisticSource(ordinal, name, source, references, metadata, attributes, basic: false);
            return true;
        }

        if (references.Any(reference => reference.Pool != 1)
            || !(IsWord(first, "ToText") || first.Kind == CrystalFormulaTokens.TokenKind.Field)) return false;
        var type = ReadDeclarativeType(metadata);
        Require((type == CrystalSavedFieldType.String && IsWord(first, "ToText")
                || type == CrystalSavedFieldType.Number && first.Kind == CrystalFormulaTokens.TokenKind.Field)
            && attributes.Consume([0, 0, 1, 0, 1, .. new byte[11]]) && attributes.ReadNarrow() is 0 or 1
            && attributes.Matches([0, 0]), "Report total formula attributes");
        _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, source, type, references, null, true, false,
            RequiresReportSummary: true));
        return true;
    }

    internal static string SummaryName(ReportRecordSummary summary) {
        string prefix = summary.Operation switch {
            ReportSummaryOperation.Sum => summary.AsPercentageOfReport ? "Percentage of Sum of " : "Sum of ",
            ReportSummaryOperation.Average => "Avg of ",
            ReportSummaryOperation.SampleStandardDeviation => "StdDev of ",
            ReportSummaryOperation.Maximum => "Max of ",
            ReportSummaryOperation.Minimum => "Min of ",
            ReportSummaryOperation.Count => "Count of ",
            ReportSummaryOperation.DistinctCount => "DistinctCount of ",
            _ => throw Unsupported("Summary field operation")
        };
        return prefix + summary.Field;
    }

    private void ReadScopedFormula(int ordinal, string name, string originalSource,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata, CrystalRecordReader formula, bool basic) {
        bool mixed = references.Any(reference => reference.Pool == 0);
        Require(references.All(reference => reference.Pool is 0 or 2)
            && formula.Matches([0, 0, 1, 0, 1, .. new byte[5], mixed ? (byte)1 : (byte)0,
                .. new byte[4], basic ? (byte)1 : (byte)0, 0, 0, 0]), "Scoped summary formula attributes");
        _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, originalSource, ReadDeclarativeType(metadata),
            references, null, true, false, IsBasicSyntax: basic, UsesScopedSummaries: true));
    }

    private CrystalDeclarativeFormula BindScopedSummaryFormula(DeclarativeSource source) {
        var bound = new Dictionary<(ReportSummaryOperation Operation, string Field, bool InGroup), ReportRecordSummary>();
        var fields = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
        foreach (var reference in source.References) {
            if (reference.Pool == 0) {
                Require(!fields.ContainsKey(reference.Name), "Duplicate scoped formula field");
                fields.Add(reference.Name, DeclarativeOperand(reference, _ => throw Unsupported("Scoped formula field")));
                continue;
            }
            var summary = _sums.Find(item => item.Index == reference.Index);
            Require(summary is { AsPercentageOfReport: false }, "Unresolved scoped formula summary");
            var field = _fields.FirstOrDefault(item => item.Name == summary!.Field);
            bool count = summary!.Operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount;
            Require(reference.Name == SummaryName(summary)
                && (count || field?.Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency
                    || summary.SumIntegerAsNumber), "Conflicting scoped formula summary operand");
            var key = SummaryKey(summary.Operation, summary.Field, summary.InGroup);
            Require(!bound.ContainsKey(key), "Ambiguous scoped formula summary");
            bound.Add(key, summary);
        }
        if (bound.Values.Any(summary => summary.InGroup) && _group is { } group
            && fields.TryGetValue(group.Field, out var keyOperand) && keyOperand.Type == CrystalSavedFieldType.String) {
            // A group band has one key even when there is no ambient detail record.
            fields[group.Field] = new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, false,
                (scope, _) => scope.GroupKey ?? throw Unsupported("Missing group name"),
                Definition: new ReportExpressionDefinition.GroupKey());
        }
        var used = new HashSet<int>();
        var usedFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var expression = CrystalDeclarativeFormula.Compile(source.Name, source.Source, source.Type, (symbol, kind) => {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !fields.TryGetValue(symbol, out var operand))
                throw Unsupported("Scoped formula operands must name declared fields or summaries");
            usedFields.Add(symbol);
            return operand;
        }, basicSyntax: source.IsBasicSyntax, resolveSummary: Resolve);
        Require(usedFields.Count == fields.Count && used.Count == bound.Count && (expression.UsesGroupSummary || expression.UsesReportSummary),
            "Unused scoped formula summary");
        return expression;

        CrystalDeclarativeFormula.Operand Resolve(ReportSummaryOperation operation, string field, string? group) {
            bool inGroup = group is not null;
            Require(!inGroup || StringComparer.OrdinalIgnoreCase.Equals(group, _group?.Field), "Scoped formula group field");
            Require(bound.TryGetValue(SummaryKey(operation, field, inGroup), out var summary), "Undeclared scoped formula summary");
            used.Add(summary!.Index);
            ReportExpressionDefinition definition = operation == ReportSummaryOperation.Sum && !summary.SumIntegerAsNumber
                ? new ReportExpressionDefinition.Sum(summary.Field, inGroup)
                : new ReportExpressionDefinition.RecordAggregate(operation, new ReportExpressionDefinition.Field(summary.Field),
                    inGroup, IsCalculated: false, SumIntegerAsNumber: summary.SumIntegerAsNumber);
            bool count = operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount;
            var type = !count && _fields.Any(item => item.Name == summary.Field && item.Type == CrystalSavedFieldType.Currency)
                ? CrystalSavedFieldType.Currency : CrystalSavedFieldType.Number;
            return new CrystalDeclarativeFormula.Operand(type, false, Evaluate,
                PrintUsage: inGroup ? CrystalDeclarativeFormula.PrintFields.GroupSummary : CrystalDeclarativeFormula.PrintFields.ReportSummary,
                IsInteger: count, Definition: definition);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                var value = inGroup ? scope.GroupSummary(summary.Index) : scope.RecordSummary(CrystalLayoutReader.DatasetName, summary.Index);
                return value is int number ? (double)number : value;
            }
        }
    }

    private static (ReportSummaryOperation Operation, string Field, bool InGroup) SummaryKey(
        ReportSummaryOperation operation, string field, bool inGroup) => (operation, field.ToUpperInvariant(), inGroup);
}
