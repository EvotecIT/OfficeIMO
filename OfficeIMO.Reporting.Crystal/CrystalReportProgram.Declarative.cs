using OfficeIMO.Reporting.Model;
using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private sealed record DeclarativeSource(string Name, string Source, CrystalSavedFieldType Type,
        (string Name, int Pool, int Index)[] References, string? UnlistedDatabaseAlias);

    private readonly Dictionary<int, DeclarativeSource> _declarativeFormulas = new();
    private string? _printCounterVariable;
    private bool _printCounterDeclared;

    private bool ReadDeclarativeFormula(int ordinal, string name, string originalSource, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata, CrystalRecordReader formula,
        CrystalFormulaTokens tokens, Token first) {
        if (first.Kind == TokenKind.String && references.Length == 0) {
            Require(tokens.Read().Kind == TokenKind.End, "Constant text formula");
            int storedCharacters = first.Text.Length + 1;
            Require(ReadDeclarativeType(metadata, storedCharacters) == CrystalSavedFieldType.String
                && formula.Matches(new byte[19]), "Constant text formula attributes");
            _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.String, new CrystalStaticExpression(first.Text)));
            return true;
        }

        bool alias = first.Kind == TokenKind.Field && source.IndexOf('}') == source.Length - 1;
        bool conditional = IsWord(first, "If");
        bool choice = IsWord(first, "Switch");
        if (alias || conditional || choice) {
            var type = ReadDeclarativeType(metadata);
            Require(alias || type == CrystalSavedFieldType.String, "Conditional text formula value type");
            byte hasField = alias || conditional ? (byte)1 : (byte)0;
            Require(formula.Consume([0, 0, hasField, 0, 0, 0, 0, 0, 0, 0])
                && (alias ? formula.ReadNarrow() == 0 : formula.ReadNarrow() is 0 or 1)
                && formula.Matches(new byte[8]), "Declarative formula attributes");
            string? unlistedAlias = alias && references.Length == 0 &&
                !first.Text.StartsWith("@", StringComparison.Ordinal) && !first.Text.StartsWith("?", StringComparison.Ordinal)
                ? first.Text : null;
            _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, originalSource, type, references, unlistedAlias));
            return true;
        }

        if (IsWord(first, "WhilePrintingRecords")) {
            // This known stateful formula belongs to the print pass. The data program never evaluates it.
            Require(_printCounterVariable is null && references.Length == 0 && ReadDeclarativeType(metadata) == CrystalSavedFieldType.Number
                && formula.Matches([0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0]),
                "Print-time counter attributes");
            Require(tokens.Read() is { Kind: TokenKind.Symbol, Text: ";" } &&
                IsWord(tokens.Read(), "Global") && IsWord(tokens.Read(), "NumberVar"),
                "Print-time counter declaration");
            var variable = tokens.Read();
            Require(variable.Kind == TokenKind.Word && tokens.Read() is { Kind: TokenKind.Symbol, Text: ";" } &&
                IsWord(tokens.Read(), variable.Text) && tokens.Read() is { Kind: TokenKind.Symbol, Text: ":=" } &&
                IsWord(tokens.Read(), variable.Text) && tokens.Read() is { Kind: TokenKind.Symbol, Text: "+" } &&
                tokens.Read() is { Kind: TokenKind.Integer, Text: "1" } && tokens.Read().Kind == TokenKind.End,
                "Print-time counter assignment");
            _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.Number, null,
                "The formula requires a global counter evaluated while printing records."));
            _printCounterVariable = variable.Text;
            return true;
        }

        return false;
    }

    private void ReadPrintCounterDeclaration(CrystalRecordReader opening, CrystalRecordReader records) {
        Require(!_printCounterDeclared && opening.ReadUInt16() == 1 && opening.Remaining == 0, "Print-time variable directory");
        var variable = records.ReadRecord(0x0118, Schema);
        Require(string.Equals(ReadString(variable), _printCounterVariable, StringComparison.OrdinalIgnoreCase) &&
            variable.Matches([1, 1]) && records.ReadRecord(0x0117, Schema).Remaining == 0, "Print-time counter binding");
        _printCounterDeclared = true;
    }

    private static CrystalSavedFieldType ReadDeclarativeType(CrystalRecordReader metadata, int? stringLength = null) {
        var type = (CrystalSavedFieldType)metadata.ReadNarrow();
        int width = metadata.ReadUInt16();
        Require(metadata.ReadInt32() == 1 && metadata.ReadNarrow() == 0, "Declarative formula value metadata");
        int bytes = metadata.ReadInt32();
        Require(metadata.Remaining == 0 && (type switch {
            CrystalSavedFieldType.String => width > 0 && bytes == 2 * width && (stringLength is null || stringLength == width),
            CrystalSavedFieldType.Number or CrystalSavedFieldType.DateTime => width == 8 && bytes == 8,
            _ => false
        }), "Declarative formula value width");
        return type;
    }

    private static bool IsWord(Token token, string word) =>
        token.Kind == TokenKind.Word && string.Equals(token.Text, word, StringComparison.OrdinalIgnoreCase);

    private void BindDeclarativeFormulas(CancellationToken token) {
        if (_declarativeFormulas.Count == 0) return;
        var fields = _fields.Select((field, ordinal) => (field, ordinal))
            .ToLookup(item => item.field.Name, StringComparer.OrdinalIgnoreCase);
        var parameters = _parameters.Select((parameter, ordinal) => (parameter, ordinal))
            .ToDictionary(item => item.parameter.Name, item => item.ordinal, StringComparer.OrdinalIgnoreCase);
        var formulas = _computedFields.Select(item => (Name: item.Value.Name, Ordinal: item.Key))
            .Concat(_declarativeFormulas.Select(item => (Name: item.Value.Name, Ordinal: item.Key)))
            .ToDictionary(item => item.Name, item => item.Ordinal, StringComparer.OrdinalIgnoreCase);
        var active = new HashSet<int>();
        foreach (int ordinal in _declarativeFormulas.Keys) Bind(ordinal);

        CrystalComputedField Bind(int ordinal) {
            token.ThrowIfCancellationRequested();
            if (_computedFields.TryGetValue(ordinal, out var bound)) return bound;
            Require(_declarativeFormulas.ContainsKey(ordinal) && active.Count < CrystalDeclarativeFormula.MaximumEvaluationDepth && active.Add(ordinal),
                "Cyclic, deep, or unresolved formula dependency");
            var pending = _declarativeFormulas[ordinal];
            // Producers may retain aliases to deleted database fields. These cannot define a printed value or operand.
            if (pending.UnlistedDatabaseAlias is { } alias && !fields.Contains(alias)) {
                bound = new CrystalComputedField(pending.Name, pending.Type, null,
                    "The formula alias refers to a database field absent from the report dataset.");
                _computedFields.Add(ordinal, bound);
                active.Remove(ordinal);
                return bound;
            }
            var references = new Dictionary<string, (string Name, int Pool, int Index)>(StringComparer.OrdinalIgnoreCase);
            foreach (var reference in pending.References) {
                Require(!references.ContainsKey(reference.Name), "Duplicate declarative formula dependency");
                references.Add(reference.Name, reference);
            }
            var operands = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
            var expression = CrystalDeclarativeFormula.Compile(pending.Name, pending.Source, pending.Type, symbol => {
                if (operands.TryGetValue(symbol, out var operand)) return operand;
                var reference = BindReference(symbol, references);
                operand = DeclarativeOperand(reference, Bind);
                operands.Add(symbol, operand);
                return operand;
            });
            Require(references.Count == 0 || references.Count == operands.Count, "Unused declarative formula dependency");
            active.Remove(ordinal);
            bound = new CrystalComputedField(pending.Name, pending.Type, expression);
            _computedFields.Add(ordinal, bound);
            return bound;
        }

        (string Name, int Pool, int Index) BindReference(string symbol,
            IReadOnlyDictionary<string, (string Name, int Pool, int Index)> references) {
            token.ThrowIfCancellationRequested();
            if (references.TryGetValue(symbol, out var reference)) return reference;
            Require(references.Count == 0, "Undeclared declarative formula dependency");
            // Some producer variants omit the dependency directory. Resolve only unique local names.
            if (symbol.StartsWith("@", StringComparison.Ordinal) && formulas.TryGetValue(symbol.Substring(1), out int formula)) {
                return ("@" + (_computedFields.TryGetValue(formula, out var field) ? field.Name : _declarativeFormulas[formula].Name), 1, formula);
            }
            if (symbol.StartsWith("?", StringComparison.Ordinal) && parameters.TryGetValue(symbol.Substring(1), out int parameter)) {
                return ("?" + _parameters[parameter].Name, 5, parameter);
            }
            var candidates = fields[symbol].Take(2).ToArray();
            Require(candidates.Length == 1, "Unresolved declarative formula name");
            return (candidates[0].field.Name, 0, candidates[0].ordinal);
        }
    }

    private CrystalDeclarativeFormula.Operand DeclarativeOperand((string Name, int Pool, int Index) reference,
        Func<int, CrystalComputedField> bindFormula) {
        switch (reference.Pool) {
            case 0:
                var field = Resolve(reference);
                var type = field.Type is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 ? CrystalSavedFieldType.Number : field.Type;
                return new CrystalDeclarativeFormula.Operand(type, true, (scope, _) =>
                    ReportScope.Field(scope.Rows.SingleOrDefault(), field.Name) switch { short value => (double)value, int value => (double)value, var value => value });
            case 1:
                var calculated = bindFormula(reference.Index);
                Require(reference.Name == "@" + calculated.Name && calculated.Expression is not null,
                    "Unresolved declarative calculated field");
                bool detail = calculated.Expression is not CrystalDeclarativeFormula { RequiresDetailRows: false }
                    && calculated.Expression!.Definition is not ReportExpressionDefinition.Literal;
                int depth = calculated.Expression is CrystalDeclarativeFormula formula ? 1 + formula.Depth : 1;
                return new CrystalDeclarativeFormula.Operand(calculated.Type, detail, calculated.Expression!.Evaluate, depth);
            case 5:
                Require((uint)reference.Index < (uint)_parameters.Count, "Unresolved declarative parameter");
                var parameter = _parameters[reference.Index];
                Require(reference.Name == "?" + parameter.Name, "Conflicting declarative parameter name");
                return parameter.ValueType == typeof(double)
                    ? new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, (scope, _) => scope.Parameter<double>(parameter.Name))
                    : new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, false, (scope, _) => scope.Parameter<string>(parameter.Name));
            default:
                throw Unsupported("Declarative formula reference pool");
        }
    }
}
