using OfficeIMO.Reporting.Model;
using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private sealed record DeclarativeSource(string Name, string Source, CrystalSavedFieldType Type,
        (string Name, int Pool, int Index)[] References, string? UnlistedDatabaseAlias, bool UsesPrintPhase, bool UsesCurrentDate,
        string? ReportSumInput = null, bool CapturesPrintNumber = false, bool IsBasicSyntax = false,
        bool RequiresDatabaseField = false, bool UsesScopedSummaries = false, bool RequiresReportSummary = false, bool DetachedSwitch = false, bool RequiresMissingColumn = false,
        bool UsesStatistics = false);

    private string? _recordSelectionText;
    private string? _groupSelectionText;
    private readonly Dictionary<int, DeclarativeSource> _declarativeFormulas = new();
    private readonly Dictionary<int, HashSet<string>> _readPassVariables = new();
    private readonly List<ReportReadPassNumber> _readPassNumbers = new();
    private readonly HashSet<string> _printNumberTemporaries = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<int> _orderedPrograms = [];
    private readonly HashSet<string> _printVariables = new(StringComparer.OrdinalIgnoreCase);
    private HashSet<string>? _declaredVariables;
    private bool _hasPrintNumberCapture;
    private bool HasReportVariables => SharedNumberName is not null || _readPassVariables.Count != 0
        || _hasPrintNumberCapture || _orderedPrograms.Count != 0 || _textTemporaries.Count != 0;

    private bool ReadDeclarativeFormula(int ordinal, string name, string originalSource,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata, CrystalRecordReader formula,
        CrystalFormulaTokens tokens, Token first, bool isVersionFourteen) {
        if (isVersionFourteen && TryReadReportTotal(ordinal, name, originalSource, references, metadata, formula, first)) return true;
        if (isVersionFourteen && references.Any(reference => reference.Pool == 2)) {
            ReadScopedFormula(ordinal, name, originalSource, references, metadata, formula, basic: false);
            return true;
        }
        if (IsWord(first, "Sum") && formula.Remaining == 19 && formula.PeekByte(4) == 1) {
            Require(references.Length == 0 && ReadDeclarativeType(metadata) == CrystalSavedFieldType.Number
                && formula.Matches([0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
                "Report sum formula attributes");
            Require(tokens.Read() is { Kind: TokenKind.Symbol, Text: "(" }, "Report sum requires a calculated input");
            var input = tokens.Read();
            Require(input.Kind == TokenKind.Field && input.Text.StartsWith("@", StringComparison.Ordinal)
                && tokens.Read() is { Kind: TokenKind.Symbol, Text: ")" } && tokens.Read().Kind == TokenKind.End,
                "Report sum requires one calculated input and no group argument");
            _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, originalSource, CrystalSavedFieldType.Number,
                references, null, false, false, input.Text));
            return true;
        }
        if (IsWord(first, "Global") || IsWord(first, "WhileReadingRecords") && formula.Remaining == 19 && formula.PeekByte(12) == 1) {
            ReadRecurringNumber(ordinal, name, originalSource, references, ReadDeclarativeType(metadata), formula, basicSyntax: false);
            return true;
        }
        bool declarativeValue = first.Kind == TokenKind.Word &&
            (CrystalFormulaTokens.IsScalarFunction(first.Text) || IsWord(first, "Local") || IsWord(first, "Option")
                || IsWord(first, "BeforeReadingRecords") || IsWord(first, "WhileReadingRecords") || IsWord(first, "EvaluateAfter")
                || IsWord(first, "WhilePrintingRecords") && formula.Remaining == 19 && formula.PeekByte(12) == 0);
        if (first.Kind == TokenKind.String && references.Length == 0) {
            var next = tokens.Read();
            if (next.Kind == TokenKind.End) {
                int storedCharacters = first.Text.Length + 1;
                Require(ReadDeclarativeType(metadata, storedCharacters) == CrystalSavedFieldType.String
                    && formula.Matches(new byte[19]), "Constant text formula attributes");
                _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.String, new CrystalStaticExpression(first.Text)));
                return true;
            }
            Require(next is { Kind: TokenKind.Symbol, Text: "+" or "&" or "=" or "<>" or "<" or ">" or "<=" or ">=" }
                || IsWord(next, "In") || IsWord(next, "Like"), "Constant text formula");
        }

        bool alias = false;
        bool fieldProduct = false;
        if (first.Kind == TokenKind.Field) {
            var following = tokens.Read();
            alias = following.Kind == TokenKind.End;
            fieldProduct = !isVersionFourteen && metadata.PeekByte(0) == (byte)CrystalSavedFieldType.Number
                && following is { Kind: TokenKind.Symbol, Text: "*" };
            declarativeValue = following is { Kind: TokenKind.Symbol, Text: "+" or "-" or "&" or "=" or "<>" or "<" or "<=" or ">" or ">=" }
                || following is { Kind: TokenKind.Symbol, Text: "/" or "*" or "%" or "^" or "\\" }
                || following.Kind == TokenKind.Word && following.Text.ToUpperInvariant() is "MOD" or "LIKE" or "XOR" or "IMP" or "EQV"
                || IsWord(following, "And") || IsWord(following, "Or") || IsWord(following, "In");
        }
        bool adjacentNullProbe = IsWord(first, "PreviousIsNull") || IsWord(first, "NextIsNull");
        declarativeValue |= first.Kind is TokenKind.String or TokenKind.Integer or TokenKind.Decimal or TokenKind.Calendar
            || first is { Kind: TokenKind.Symbol, Text: "(" or "+" or "-" or "$" }
            || IsWord(first, "If") || IsWord(first, "IIf") || IsWord(first, "Select") || IsWord(first, "Switch") || IsWord(first, "Chr") || IsWord(first, "ToText")
            || IsWord(first, "CDbl") || IsWord(first, "ToNumber") || IsWord(first, "Abs") || IsWord(first, "Truncate")
            || IsWord(first, "DateDiff") || IsWord(first, "Date") || IsWord(first, "DateTime") || IsWord(first, "CurrentDate")
            || IsWord(first, "Previous") || IsWord(first, "Next") || adjacentNullProbe
            || IsWord(first, "OnFirstRecord") || IsWord(first, "OnLastRecord") || IsWord(first, "RecordNumber")
            || IsWord(first, "PageNofM") || IsWord(first, "PageNumber") || IsWord(first, "TotalPageCount")
            || first.Kind == TokenKind.Word && (CrystalFormulaTokens.DocumentProperty(first.Text) is not null
                || CrystalFormulaTokens.IsPrintFunction(first.Text))
            || IsWord(first, "PrintDate") || IsWord(first, "PrintTime") || IsWord(first, "DataDate") || IsWord(first, "DataTime")
            || IsWord(first, "True") || IsWord(first, "False") || IsWord(first, "IsNull") || IsWord(first, "Not");
        if (formula.Remaining == 19 && formula.PeekByte(12) == 1 && formula.PeekByte(6) == 0
            && metadata.Remaining == 12 && metadata.PeekByte(0) == (byte)CrystalSavedFieldType.String) {
            ReadInitializedText(ordinal, name, originalSource, references, metadata, formula);
            return true;
        }

        bool detachedText = isVersionFourteen && references.Length == 0 && metadata.Remaining == 12
            && metadata.PeekByte(0) == (byte)CrystalSavedFieldType.String && metadata.PeekByte(1) == 0 && metadata.PeekByte(2) == 255
            && formula.Remaining == 19 && formula.PeekByte(2) == 0;
        if (detachedText && (alias || IsWord(first, "ToText"))) {
            string? detached = alias ? first.Text : ReadFormattedColumn(tokens);
            if (detached is not null && IsSimpleQualifiedField(detached)) {
                Require(ReadDeclarativeType(metadata) == CrystalSavedFieldType.String && formula.Matches(new byte[19]),
                    "Unbound text field attributes");
                _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, originalSource, CrystalSavedFieldType.String,
                    references, detached, false, false, RequiresMissingColumn: alias));
                return true;
            }
        }
        if (alias || declarativeValue) {
            // A deleted DateTime binding may retain its source text in an otherwise empty slot.
            // Keep the slot for ordinal resolution, but never synthesize an executable date.
            if (alias && references.Length == 0 && IsSimpleQualifiedField(first.Text) && metadata.Remaining == 12
                && metadata.PeekByte(0) == (byte)CrystalSavedFieldType.DateTime && metadata.PeekByte(2) == 255) {
                Require(metadata.Matches([15, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]) && formula.Matches(new byte[19]),
                    "Unbound DateTime field attributes");
                _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.DateTime, null));
                return true;
            }
            var type = ReadDeclarativeType(metadata);
            bool dateParameterAlias = alias && type == CrystalSavedFieldType.Date && references.Length == 1 && references[0].Pool == 5;
            bool usesRunningSum = references.Any(reference => reference.Pool == 9);
            Require(!usesRunningSum || (type == CrystalSavedFieldType.Number && (!alias || references.Length == 1)), "Running sum formula result type");
            bool usesPrintPhase = false;
            bool usesCurrentDate = false;
            bool capturesPrintNumber = false;
            bool ordinaryBoolean = type == CrystalSavedFieldType.Boolean && !adjacentNullProbe
                && !(formula.Remaining == 19 && formula.PeekByte(6) == 1);
            bool fieldBoolean = ordinaryBoolean && isVersionFourteen && formula.Remaining == 19 && formula.PeekByte(2) == 1;
            Require(ordinaryBoolean ? formula.Matches([0, 0, fieldBoolean ? (byte)1 : (byte)0, .. new byte[16]])
                : ReadDeclarativeAttributes(formula, alias && !dateParameterAlias, AllowsClockResult(type), usesRunningSum,
                    out usesPrintPhase, out usesCurrentDate, out capturesPrintNumber), "Declarative formula attributes");
            if (capturesPrintNumber) {
                Require(_declaredVariables is null && type == CrystalSavedFieldType.Number && IsWord(first, "If") && references.Length > 0,
                    "Print number capture attributes");
                _hasPrintNumberCapture = true;
            }
            string? unlistedAlias = alias && references.Length == 0 &&
                !first.Text.StartsWith("@", StringComparison.Ordinal) && !first.Text.StartsWith("?", StringComparison.Ordinal)
                ? first.Text : null;
            _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, originalSource, type, references, unlistedAlias,
                usesPrintPhase, usesCurrentDate, CapturesPrintNumber: capturesPrintNumber, RequiresDatabaseField: fieldBoolean || fieldProduct,
                DetachedSwitch: detachedText && IsWord(first, "Switch") && !usesPrintPhase && !usesCurrentDate));
            return true;
        }

        if (IsWord(first, "WhilePrintingRecords")) {
            ReadOrderedNumber(ordinal, name, originalSource, ReadDeclarativeType(metadata), references, formula, basicSyntax: false);
            return true;
        }

        return false;
    }

    private void ReadOrderedNumber(int ordinal, string name, string source, CrystalSavedFieldType type,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader attributes, bool basicSyntax) {
        bool readsRows = references.Any(reference => reference.Pool == 0);
        Require(_declaredVariables is null && type == CrystalSavedFieldType.Number && (references.Length == 0 || readsRows)
            && attributes.Matches([0, 0, readsRows ? (byte)1 : (byte)0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
                basicSyntax ? (byte)1 : (byte)0, 0, 0, 0]), "Print-time counter attributes");
        // A print program can precede its parameters in the definition.
        // Resolve its inputs with the other expressions once all slots are known.
        _orderedPrograms.Add(ordinal);
        _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, source, type, references, null, true, false,
            IsBasicSyntax: basicSyntax, RequiresDatabaseField: readsRows));
    }

    private CrystalComputedField BindOrderedNumber(DeclarativeSource pending) {
        CrystalDeclarativeFormula program;
        try {
            var inputs = BindRowInputs(pending.References, "print variable dependency", allowParameters: true);
            program = CrystalDeclarativeFormula.CompileOrderedNumber(pending.Name, pending.Source, pending.IsBasicSyntax, _printVariables, inputs.Read);
            inputs.CheckUsage();
            Require(program.RequiresDetailRows == pending.RequiresDatabaseField, "Print-time row dependency");
        } catch (ReportException error) when (error.Code == "CRYSTAL_DATA_UNSUPPORTED") {
            string feature = pending.IsBasicSyntax ? "Basic print counter result" : "Print-time counter declaration";
            throw new ReportException(error.Code, error.Location, feature + ": " + error.Message, error);
        }
        return new CrystalComputedField(pending.Name, pending.Type, null,
            program.Definition is ReportExpressionDefinition.DetailRecordNumber
                ? "The formula requires a global counter evaluated while printing records."
                : "The formula requires a global variable evaluated while printing records.") { OrderedNumber = program };
    }

    private void ReadBasicCalculatedField(int ordinal, string name, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata, CrystalRecordReader formula) {
        var type = ReadDeclarativeType(metadata);
        if (formula.PeekByte(6) == 1 && formula.PeekByte(12) == 1) {
            ReadOrderedNumber(ordinal, name, source, type, references, formula, basicSyntax: true);
            return;
        }
        if (formula.PeekByte(12) == 1) {
            ReadRecurringNumber(ordinal, name, source, references, type, formula, basicSyntax: true);
            return;
        }
        bool usesRunningSum = references.Any(reference => reference.Pool == 9);
        bool usesPrintPhase = false;
        bool usesCurrentDate = false;
        Require((!usesRunningSum || type == CrystalSavedFieldType.Number)
            && ReadDeclarativeAttributes(formula, alias: false, allowsCurrentDate: AllowsClockResult(type), usesRunningSum,
                out usesPrintPhase, out usesCurrentDate, out _, basicSyntax: true), "Basic calculated field attributes");
        _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, source, type, references, null,
            usesPrintPhase, usesCurrentDate, IsBasicSyntax: true));
    }

    private static bool AllowsClockResult(CrystalSavedFieldType type) =>
        type is CrystalSavedFieldType.Date or CrystalSavedFieldType.String or CrystalSavedFieldType.DateTime or CrystalSavedFieldType.Number;

    private static bool ReadDeclarativeAttributes(CrystalRecordReader formula, bool alias, bool allowsCurrentDate, bool usesRunningSum,
        out bool usesPrintPhase, out bool usesCurrentDate, out bool capturesPrintNumber, bool basicSyntax = false) {
        usesPrintPhase = usesCurrentDate = capturesPrintNumber = false;
        if (!formula.Consume([0, 0])) return false;
        int field = formula.ReadNarrow();
        if (field is not (0 or 1) || (alias && field != 1) || !formula.Consume([0, 0, 0])) return false;
        int printPhase = formula.ReadNarrow();
        if (printPhase is not (0 or 1) || formula.ReadNarrow() != 0) return false;
        int currentDate = formula.ReadNarrow();
        if (currentDate is not (0 or 1) || (currentDate == 1 && (!allowsCurrentDate || printPhase == 1 || alias))
            || formula.ReadNarrow() != 0) return false;
        usesPrintPhase = printPhase == 1;
        usesCurrentDate = currentDate == 1;
        int dependency = formula.ReadNarrow();
        if (dependency is not (0 or 1) || formula.ReadNarrow() != 0) return false;
        int variable = formula.ReadNarrow();
        if (variable is not (0 or 1) || !formula.Consume([0, usesRunningSum ? (byte)1 : (byte)0, basicSyntax ? (byte)1 : (byte)0])) return false;
        capturesPrintNumber = variable == 1;
        if (basicSyntax && capturesPrintNumber) return false;
        if (capturesPrintNumber && (alias || field != 1 || !usesPrintPhase || dependency != 1 || usesRunningSum)) return false;
        int fieldEvaluation = formula.ReadNarrow();
        return fieldEvaluation is 0 or 1 && (!usesRunningSum || (field == 1 && printPhase == 0 && fieldEvaluation == 1))
            && (!alias || dependency == 0) && formula.Matches([0, 0]);
    }

    private void ReadRecurringNumber(int ordinal, string name, string source,
        (string Name, int Pool, int Index)[] references, CrystalSavedFieldType type, CrystalRecordReader formula, bool basicSyntax) {
        Require(_declaredVariables is null && references.Length > 0 && references.All(reference => reference.Pool is 0 or 1)
            && type == CrystalSavedFieldType.Number && formula.Matches(
                [0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, basicSyntax ? (byte)1 : (byte)0, 1, 0, 0]),
            "Read-pass accumulator attributes");
        _readPassVariables.Add(ordinal, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        _declarativeFormulas.Add(ordinal, new DeclarativeSource(name, source, type, references,
            null, false, false, IsBasicSyntax: basicSyntax));
    }

    private void ReadVariableDirectory(CrystalRecordReader opening, CrystalRecordReader records, CancellationToken token) {
        int count = opening.ReadUInt16();
        Require(_declaredVariables is null && count > 0 && count <= _limits.MaxItems && opening.Remaining == 0,
            "Report variable directory");
        var declared = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            var variable = records.ReadRecord(0x0118, Schema);
            string name = ReadString(variable);
            byte type = _textTemporaries.Contains(name) ? (byte)7 : (byte)1;
            Require(declared.Add(name) && variable.Matches([type, SharedNumberName is null ? (byte)1 : (byte)0]), VariableBindingDiagnostic);
        }
        Require(records.ReadRecord(0x0117, Schema).Remaining == 0, VariableBindingDiagnostic);
        _declaredVariables = declared;
    }

    private string VariableBindingDiagnostic =>
        _readPassVariables.Count == 0 && !_hasPrintNumberCapture && _printVariables.Count <= 1 && _textTemporaries.Count == 0
            ? "Print-time counter binding" : "Report variable binding";

    private void ValidateVariableDirectory() {
        if (_declaredVariables is null) return;
        var expected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var names in _readPassVariables.Values) {
            foreach (string variable in names) Require(expected.Add(variable), VariableBindingDiagnostic);
        }
        foreach (string temporary in _printNumberTemporaries) Require(expected.Add(temporary), VariableBindingDiagnostic);
        foreach (string variable in _printVariables) Require(expected.Add(variable), VariableBindingDiagnostic);
        foreach (string variable in _textTemporaries) Require(expected.Add(variable), VariableBindingDiagnostic);
        if (SharedNumberName is not null) Require(expected.Count == 0 && expected.Add(SharedNumberName), VariableBindingDiagnostic);
        Require(expected.SetEquals(_declaredVariables), VariableBindingDiagnostic);
    }

    private static CrystalSavedFieldType ReadDeclarativeType(CrystalRecordReader metadata, int? stringLength = null) {
        var type = (CrystalSavedFieldType)metadata.ReadNarrow();
        int width = metadata.ReadUInt16();
        Require(metadata.ReadInt32() == 1 && metadata.ReadNarrow() == 0, "Declarative formula value metadata");
        int bytes = metadata.ReadInt32();
        Require(metadata.Remaining == 0 && (type switch {
            CrystalSavedFieldType.String => IsTextFormulaWidth(width, bytes, stringLength),
            CrystalSavedFieldType.Date => width == 4 && bytes == 4,
            CrystalSavedFieldType.Boolean => width == 2 && bytes == 2,
            CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency or CrystalSavedFieldType.DateTime => width == 8 && bytes == 8,
            _ => false
        }), "Declarative formula value width");
        return type;
    }

    private static bool IsTextFormulaWidth(int width, int bytes, int? literalWidth) {
        // The text capacity includes the terminator. Some writers cap the short width at 255.
        int characters = bytes / 2;
        return (bytes & 1) == 0 && characters >= 1 && characters <= CrystalFormulaTokens.MaximumStringCharacters + 1
            && (width == characters || (width == byte.MaxValue && characters > byte.MaxValue))
            && (literalWidth is null || characters == literalWidth);
    }

    private static bool IsWord(Token token, string word) =>
        token.Kind == TokenKind.Word && string.Equals(token.Text, word, StringComparison.OrdinalIgnoreCase);

    private IReadOnlyList<CrystalRunningSum> BindDeclarativeFormulas(CancellationToken token, bool isVersionFourteen, bool isVersionEleven) {
        int gridCount = _chartGridSources.Count + _mapAxes.Count;
        Require(gridCount == _chartGridNames.Count && gridCount == _chartGridOrder.Count,
            "Unmatched detail value grid declarations");
        if (_declarativeFormulas.Count == 0 && _runningSumSources.Count == 0 && _calculatedSummaries.Count == 0
            && _numericGroupSource is null && gridCount == 0) {
            return Array.Empty<CrystalRunningSum>();
        }
        var fields = _fields.Select((field, ordinal) => (field, ordinal))
            .ToLookup(item => item.field.Name, StringComparer.OrdinalIgnoreCase);
        var parameters = _parameters.Select((parameter, ordinal) => (parameter, ordinal))
            .ToDictionary(item => item.parameter.Name, item => item.ordinal, StringComparer.OrdinalIgnoreCase);
        var formulas = _computedFields.Select(item => (Name: item.Value.Name, Ordinal: item.Key))
            .Concat(_declarativeFormulas.Select(item => (Name: item.Value.Name, Ordinal: item.Key)))
            .ToDictionary(item => item.Name, item => item.Ordinal, StringComparer.OrdinalIgnoreCase);
        var active = new HashSet<int>();
        var summaryDependencies = new HashSet<int>();
        var calculatedByIndex = _calculatedSummaries.ToDictionary(item => item.Summary.Index);
        var readPassDependencies = new HashSet<int>();
        var runningSums = new Dictionary<int, CrystalRunningSum>();
        foreach (int ordinal in _declarativeFormulas.Keys) Bind(ordinal);
        if (_numericGroupSource is { } groupOperand) {
            const string reason = "Unresolved calculated Number group key";
            var input = BindSummableFormula(groupOperand.Name, groupOperand.Index, reason);
            Require(!readPassDependencies.Contains(groupOperand.Index), reason);
            _group = _group! with { NumericKey = input.Expression! };
        }
        foreach (var (summary, inputOrdinal) in _calculatedSummaries) {
            var calculation = BindSummableFormula(summary.Field, inputOrdinal, currency: summary.SumCalculatedCurrency);
            Require(!summary.SumCalculatedCurrency || !readPassDependencies.Contains(inputOrdinal),
                "Read-pass Currency sum");
            _sums.Add(summary with { Calculation = calculation.Expression! });
        }
        if (_mapCurrencyFormula is { } measure) {
            BindSummableFormula(measure.Name, measure.Ordinal, "Map Currency summary operand", currency: true);
            Require(!readPassDependencies.Contains(measure.Ordinal), "Map read-pass summary");
        }
        BindChartGrids((name, ordinal) => {
            const string reason = "Unresolved detail value grid Number formula";
            var input = BindSummableFormula(name, ordinal, reason);
            Require(!readPassDependencies.Contains(ordinal), reason);
            return input.Expression!;
        }, token);
        _sums.Sort((left, right) => left.Index.CompareTo(right.Index));
        return Enumerable.Range(0, _runningSumSources.Count).Select(BindRunningSum).ToArray();

        CrystalComputedField BindSummableFormula(string name, int ordinal, string reason = "Unresolved calculated summary operand",
            bool allowMissingField = false, bool currency = false) {
            var input = Bind(ordinal);
            var expected = currency ? CrystalSavedFieldType.Currency : CrystalSavedFieldType.Number;
            Require(StringComparer.Ordinal.Equals(name, "@" + input.Name) && input.Type == expected
                && !summaryDependencies.Contains(ordinal), reason);
            if (input.MissingField is { } missing) {
                if (!allowMissingField || missing.PrintUsage != CrystalDeclarativeFormula.PrintFields.None) {
                    throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", input.Name, missing.Reason);
                }
            } else {
                Require(input.Expression is { DependsOnPage: false } and not CrystalDeclarativeFormula { RequiresPrintPass: true }, reason);
            }
            return input;
        }

        CrystalRunningSum BindRunningSum(int index) {
            token.ThrowIfCancellationRequested();
            if (runningSums.TryGetValue(index, out var cached)) return cached;
            Require((uint)index < (uint)_runningSumSources.Count, "Unresolved running sum reference");
            var source = _runningSumSources[index];
            ReportExpression expression;
            int depth = 1;
            if (source.Type == CrystalSavedFieldType.Currency) {
                expression = ReportRunningSum.OnIntegerChange(source.Name, CrystalLayoutReader.DatasetName, source.Value.Name, source.ChangeField!);
            } else {
                ReportExpression? input = null;
                if (source.Value.Pool == 1) {
                    input = BindSummableFormula(source.Value.Name, source.Value.Index, "Unresolved or ordered running total operand").Expression!;
                    depth += input is CrystalDeclarativeFormula formula ? formula.Depth : 1;
                    Require(depth <= CrystalDeclarativeFormula.MaximumEvaluationDepth, "Running sum evaluation depth");
                }
                expression = ReportRunningSum.ForNumber(source.Name, CrystalLayoutReader.DatasetName, source.Operation,
                    source.Value.Name, input, source.ChangeField);
            }
            var result = new CrystalRunningSum(source.Type, expression, depth);
            runningSums.Add(index, result);
            return result;
        }

        CrystalComputedField Bind(int ordinal) {
            token.ThrowIfCancellationRequested();
            if (_computedFields.TryGetValue(ordinal, out var bound)) return bound;
            Require(_declarativeFormulas.TryGetValue(ordinal, out var pending), "Unresolved formula dependency");
            string name = pending!.Name;
            try {
                Require(active.Count < CrystalDeclarativeFormula.MaximumEvaluationDepth && active.Add(ordinal),
                    "Cyclic or deep formula dependency");
                return BindFormula(ordinal, pending);
            } catch (ReportException ex) when (ex.Code == "CRYSTAL_DATA_UNSUPPORTED" && ex.Location == "Contents") {
                throw new ReportException(ex.Code, name, ex.Message, ex);
            }
        }

        CrystalComputedField BindFormula(int ordinal, DeclarativeSource pending) {
            if (_orderedPrograms.Contains(ordinal)) return Remember(ordinal, BindOrderedNumber(pending));
            if (pending.UsesScopedSummaries) {
                var scopedFormula = BindScopedSummaryFormula(pending);
                summaryDependencies.Add(ordinal);
                return Remember(ordinal, new CrystalComputedField(pending.Name, pending.Type, scopedFormula));
            }
            if (_readPassVariables.TryGetValue(ordinal, out var variables)) {
                var inputs = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
                foreach (var reference in pending.References) {
                    var operand = DeclarativeOperand(reference, Bind);
                    Require(!inputs.ContainsKey(reference.Name) && operand.RequiresDetailRows &&
                        operand.PrintUsage == CrystalDeclarativeFormula.PrintFields.None &&
                        (reference.Pool == 0 || !summaryDependencies.Contains(reference.Index) && !readPassDependencies.Contains(reference.Index)),
                        "Read-pass accumulator operand or evaluation order");
                    inputs.Add(reference.Name, operand);
                }
                var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var number = CrystalDeclarativeFormula.CompileReadNumber(pending.Name, pending.Source, pending.IsBasicSyntax, variables,
                    (symbol, kind) => {
                        token.ThrowIfCancellationRequested();
                        if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !inputs.TryGetValue(symbol, out var value))
                            throw Unsupported("Read-pass formula dependency");
                        used.Add(symbol);
                        return value;
                    });
                Require(inputs.Count == used.Count, "Unused read-pass formula dependency");
                _readPassNumbers.Add(number);
                readPassDependencies.Add(ordinal);
                return Remember(ordinal, new CrystalComputedField(pending.Name, pending.Type, number));
            }
            if (pending.ReportSumInput is { } source) {
                Require(formulas.TryGetValue(source.Substring(1), out int inputOrdinal), "Unresolved report sum formula name");
                // Check the direct summary slot when present. Earlier profiles carry only the formula name.
                string inputName = "@" + (_computedFields.TryGetValue(inputOrdinal, out var boundInput)
                    ? boundInput.Name : _declarativeFormulas[inputOrdinal].Name);
                bool declared = pending.References.Length == 1;
                if (declared) {
                    var reference = pending.References[0];
                    Require(reference.Name == "Sum of " + inputName && calculatedByIndex.TryGetValue(reference.Index, out var item)
                        && item.InputOrdinal == inputOrdinal
                        && item.Summary is { Operation: ReportSummaryOperation.Sum, InGroup: false, AsPercentageOfReport: false }
                        && item.Summary.Field == inputName, "Unresolved calculated report sum");
                }
                var input = BindSummableFormula(inputName, inputOrdinal, allowMissingField: !declared);
                int depth = 1 + (input.MissingField?.Depth ?? (input.Expression as CrystalDeclarativeFormula)?.Depth ?? 1);
                Require(depth <= CrystalDeclarativeFormula.MaximumEvaluationDepth, "Report sum evaluation depth");
                summaryDependencies.Add(ordinal);
                if (input.MissingField is { } missing) {
                    return RememberMissing(ordinal, pending, missing with { Depth = depth, IsInteger = false });
                }
                return RememberTotal(input.Expression!, depth, declared);
            }
            CrystalComputedField RememberTotal(ReportExpression input, int depth, bool scoped) {
                var sum = ReportNumericSum.ForDataset(pending.Name, CrystalLayoutReader.DatasetName, input);
                var aggregate = new CrystalDeclarativeFormula(pending.Source,
                    new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, sum.Evaluate, depth,
                        PrintUsage: scoped ? CrystalDeclarativeFormula.PrintFields.ReportSummary : default, Definition: sum.Definition));
                return Remember(ordinal, new CrystalComputedField(pending.Name, pending.Type, aggregate));
            }
            // Producers may retain aliases to deleted database fields. These cannot define a printed value or operand.
            if (pending.UnlistedDatabaseAlias is { } alias && !fields.Contains(alias)) {
                Require(!pending.RequiresDatabaseField, "Boolean formula field binding");
                Require(!pending.UsesPrintPhase, "Declarative formula print scope");
                return RememberMissing(ordinal, pending, new CrystalMissingFormulaField(alias));
            }
            Require(!pending.RequiresMissingColumn, "Unbound text expression names a declared column");
            var references = new Dictionary<string, (string Name, int Pool, int Index)>(StringComparer.OrdinalIgnoreCase);
            foreach (var reference in pending.References) {
                Require(!references.ContainsKey(reference.Name), "Duplicate declarative formula dependency");
                references.Add(reference.Name, reference);
            }
            var operands = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
            CrystalMissingFormulaField? missingField = null;
            bool boundCapture = false;
            var expression = CrystalDeclarativeFormula.Compile(pending.Name, pending.Source, pending.Type, (symbol, kind) => {
                if (pending.UsesStatistics) {
                    Require(kind == CrystalDeclarativeFormula.ReferenceKind.Statistic && IsSimpleQualifiedField(symbol),
                        "A report statistic can only read a qualified column through a summary.");
                    if (operands.TryGetValue(symbol, out var known)) return known;
                    var columns = fields[symbol].Take(2).ToArray();
                    if (columns.Length == 0) {
                        missingField ??= new CrystalMissingFormulaField(symbol, PrintUsage: CrystalDeclarativeFormula.PrintFields.ReportSummary);
                        return UnavailableOperand(pending.Name, CrystalSavedFieldType.Number, missingField, 1)
                            with { IsUnboundDatabaseField = true };
                    }
                    Require(columns.Length == 1 && columns[0].field.Type == CrystalSavedFieldType.Number, "Unresolved report statistic column");
                    var input = DeclarativeOperand((columns[0].field.Name, 0, columns[0].ordinal), Bind);
                    operands.Add(symbol, input);
                    return input;
                }
                if (kind == CrystalDeclarativeFormula.ReferenceKind.GroupLevel) {
                    Require(references.TryGetValue(symbol, out var key), "Undeclared grouping field");
                    string field = Resolve(key).Name;
                    int level = 0, match = 0;
                    for (var group = _group; group is not null; group = group.Child) {
                        token.ThrowIfCancellationRequested();
                        ++level;
                        if (group.Field != field) continue;
                        Require(match == 0, "Ambiguous grouping field");
                        match = level;
                    }
                    Require(match > 0, "Field does not identify a group");
                    // Register the original field separately. A value reference to
                    // the same column still needs a row, unlike its group level.
                    if (!operands.ContainsKey(symbol)) operands.Add(symbol, DeclarativeOperand(key, Bind));
                    return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, (_, _) => (double)match,
                        PrintUsage: CrystalDeclarativeFormula.PrintFields.ExplicitPrint, IsInteger: true);
                }
                if (kind == CrystalDeclarativeFormula.ReferenceKind.Selection) {
                    string? selected = symbol == "RecordSelection" ? _recordSelectionText : _groupSelectionText;
                    Require(selected is not null, "Missing selection formula");
                    // XI can store selection text as a constant. Capture the source
                    // only after validating the corresponding selection record.
                    var usage = pending.UsesPrintPhase ? CrystalDeclarativeFormula.PrintFields.ExplicitPrint
                        : CrystalDeclarativeFormula.PrintFields.None;
                    Require(pending.UsesPrintPhase || isVersionEleven, "Selection text evaluation phase");
                    return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, false,
                        (_, _) => selected, PrintUsage: usage);
                }
                if (kind == CrystalDeclarativeFormula.ReferenceKind.Document) {
                    if (operands.TryGetValue(symbol, out var property)) return property;
                    Require(references.Count == 0 || references.TryGetValue(symbol, out var storage)
                        && storage is ("Report Title", 3, 6) or ("Report Comments", 3, 7)
                            or ("Modification Date", 3, 2) or ("Modification Time", 3, 3),
                        "Unresolved report property");
                    property = BindDocumentProperty(symbol);
                    operands.Add(symbol, property);
                    return property;
                }
                bool declaredCounter = references.TryGetValue(symbol, out var declared) && declared.Pool == 3;
                Require(declaredCounter == (kind == CrystalDeclarativeFormula.ReferenceKind.Counter),
                    "Declarative formula page counter reference syntax");
                if (declaredCounter && declared.Name == "Record Number")
                    Require(declared.Index == (isVersionEleven ? 8 : 13), "Unqualified record number reference");
                if (operands.TryGetValue(symbol, out var operand)) return operand;
                if (FindReference(symbol, references) is not { } reference) {
                    if (pending.DetachedSwitch && symbol.StartsWith("?", StringComparison.Ordinal) && symbol.Length > 1) {
                        var parameter = new CrystalMissingFormulaField(symbol);
                        missingField ??= parameter;
                        operand = UnavailableOperand(pending.Name, CrystalSavedFieldType.Number, parameter, parameter.Depth);
                        operands.Add(symbol, operand);
                        return operand;
                    }
                    // Detached formulas can retain names after the source columns are removed.
                    // Type the placeholder only to check the expression; a consumer still needs the real column.
                    Require(pending.Type is CrystalSavedFieldType.String or CrystalSavedFieldType.Number
                        && !pending.UsesPrintPhase && !pending.UsesCurrentDate
                        && IsSimpleQualifiedField(symbol), "Unresolved declarative formula name");
                    var missing = new CrystalMissingFormulaField(symbol);
                    missingField ??= missing;
                    operand = UnavailableOperand(pending.Name, pending.Type, missing, missing.Depth) with { IsUnboundDatabaseField = true };
                } else if (reference.Pool == 9) {
                    var total = BindRunningSum(reference.Index);
                    Require(reference.Name == total.Expression.Source && total.Type == CrystalSavedFieldType.Number,
                        "Unqualified running sum reference");
                    operand = new CrystalDeclarativeFormula.Operand(total.Type, true, total.Expression.Evaluate, total.Depth);
                    summaryDependencies.Add(ordinal);
                } else {
                    operand = DeclarativeOperand(reference, Bind, missing => missingField ??= missing);
                    if (reference.Pool == 1 && summaryDependencies.Contains(reference.Index)) {
                        summaryDependencies.Add(ordinal);
                        // A directory-free Sum can also feed an ordinary expression. Only
                        // the consumer with a report-total flag needs print-time scope.
                        if (pending.RequiresReportSummary && _declarativeFormulas.TryGetValue(reference.Index, out var input)
                            && input.ReportSumInput is not null) {
                            operand = operand with { PrintUsage = CrystalDeclarativeFormula.PrintFields.ReportSummary };
                        }
                    }
                    if (reference.Pool == 1 && readPassDependencies.Contains(reference.Index)) readPassDependencies.Add(ordinal);
                }
                operands.Add(symbol, operand);
                return operand;
            }, pending.UsesCurrentDate, pending.CapturesPrintNumber ? BindNumberCapture : null, basicSyntax: pending.IsBasicSyntax,
                allowVersionFourteenFunctions: isVersionFourteen && !pending.IsBasicSyntax, allowReportStatistics: pending.UsesStatistics,
                printContext: pending.UsesPrintPhase);
            // A constant expression can retain the original database binding. Validate the
            // serialized name and slot even though the expression reads no field at runtime.
            if (references.Count == 1 && operands.Count == 0 && !expression.RequiresDetailRows
                && !pending.UsesCurrentDate && !pending.UsesPrintPhase && !pending.RequiresDatabaseField
                && pending.Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.String) {
                Resolve(pending.References[0]);
            } else {
                Require(references.Count == 0 || references.Count == operands.Count, "Unused declarative formula dependency");
            }
            Require(!pending.RequiresDatabaseField || operands.Values.Any(operand => operand.IsDatabaseField),
                pending.Type == CrystalSavedFieldType.Boolean ? "Boolean formula field binding" : "Numeric formula field binding");
            Require(!pending.CapturesPrintNumber || boundCapture, "Missing declared print number capture");
            // Placement binds any required record scope for a print-time expression.
            Require(!pending.RequiresReportSummary || (expression.PrintUsage == CrystalDeclarativeFormula.PrintFields.ReportSummary
                && references.Values.All(reference => reference.Pool == 1)), "Unqualified report total dependency");
            Require(expression.RequiresPrintPass == pending.UsesPrintPhase, "Declarative formula print scope");
            if (pending.UsesStatistics) summaryDependencies.Add(ordinal);
            return missingField is { } missingDependency
                ? RememberMissing(ordinal, pending, missingDependency with {
                    Depth = expression.Depth, PrintUsage = expression.PrintUsage, IsInteger = expression.IsInteger
                })
                : Remember(ordinal, new CrystalComputedField(pending.Name, pending.Type, expression));

            void BindNumberCapture(CrystalDeclarativeFormula.PrintNumberCapture capture) {
                Require(references.TryGetValue(capture.Reference, out var reference) && reference.Pool == 1 &&
                    _readPassVariables.TryGetValue(reference.Index, out var names) && names.Count == 1 && names.Contains(capture.ResetVariable) &&
                    _printNumberTemporaries.Add(capture.Temporary), "Print number capture and reset binding");
                boundCapture = true;
            }
        }

        CrystalComputedField RememberMissing(int ordinal, DeclarativeSource source, CrystalMissingFormulaField missing) =>
            Remember(ordinal, new CrystalComputedField(source.Name, source.Type, null, missing.Reason) { MissingField = missing });

        CrystalComputedField Remember(int ordinal, CrystalComputedField field) {
            active.Remove(ordinal);
            _computedFields.Add(ordinal, field);
            return field;
        }

        (string Name, int Pool, int Index)? FindReference(string symbol,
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
            Require(candidates.Length <= 1, "Unresolved declarative formula name");
            return candidates.Length == 0 ? null : (candidates[0].field.Name, 0, candidates[0].ordinal);
        }
    }

    private CrystalDeclarativeFormula.Operand BindDocumentProperty(string symbol) {
        var properties = ReadProperties?.Invoke() ?? throw Unsupported("Missing report properties");
        object? value = symbol switch {
            "Report Title" => properties.Title,
            "Report Comments" => properties.Comments,
            "File Author" => properties.Author,
            "File Creation Date" => properties.Created?.Date,
            "Modification Date" => properties.Modified?.Date,
            "Modification Time" when properties.Modified is { } time => CrystalDeclarativeFormula.TimeValue(time),
            _ => null
        };
        if (value is null) {
            string label = symbol.StartsWith("Report ", StringComparison.Ordinal) ? symbol.Substring(7) : symbol;
            throw CrystalPrintResources.MissingProperty(label.ToLowerInvariant());
        }
        if (value is string text) {
            if (text.Length > CrystalFormulaTokens.MaximumStringCharacters)
                throw Unsupported("A report property exceeds the maximum formula string length");
            if (text.Length > _remainingCharacters)
                throw OfficeInspectionLimit.Exceeded("crystal-report-properties", nameof(_limits.MaxTextCharacters), _limits.MaxTextCharacters);
            _remainingCharacters -= text.Length;
        }
        var type = value is string ? CrystalSavedFieldType.String
            : symbol == "Modification Time" ? CrystalSavedFieldType.Time : CrystalSavedFieldType.Date;
        return new CrystalDeclarativeFormula.Operand(type, false, (_, _) => value,
            PrintUsage: CrystalDeclarativeFormula.PrintFields.ExplicitPrint);
    }

    private static string? ReadFormattedColumn(CrystalFormulaTokens tokens) =>
        tokens.Read() is { Kind: TokenKind.Symbol, Text: "(" }
        && tokens.Read() is { Kind: TokenKind.Field } field && tokens.Read() is { Kind: TokenKind.Symbol, Text: "," }
        && tokens.Read() is { Kind: TokenKind.String, Text: "#" } && tokens.Read() is { Kind: TokenKind.Symbol, Text: ")" }
        && tokens.Read().Kind == TokenKind.End ? field.Text : null;

    private static bool IsSimpleQualifiedField(string name) {
        int separator = name.IndexOf('.');
        return separator > 0 && separator < name.Length - 1 && name.LastIndexOf('.') == separator
            && name.All(character => character is >= 'A' and <= 'Z' or >= 'a' and <= 'z' or >= '0' and <= '9' or '_' or '.');
    }

    private static CrystalDeclarativeFormula.Operand UnavailableOperand(string name, CrystalSavedFieldType type,
        CrystalMissingFormulaField missing, int depth) =>
        new(type, true, (_, _) => throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", name, missing.Reason),
            depth, missing.PrintUsage, IsInteger: missing.IsInteger);

    private CrystalDeclarativeFormula.Operand DeclarativeOperand((string Name, int Pool, int Index) reference,
        Func<int, CrystalComputedField> bindFormula, Action<CrystalMissingFormulaField>? recordMissingField = null) {
        switch (reference.Pool) {
            case 0:
                var field = Resolve(reference);
                var type = field.Type switch {
                    CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 => CrystalSavedFieldType.Number,
                    CrystalSavedFieldType.Memo => CrystalSavedFieldType.String,
                    _ => field.Type
                };
                return new CrystalDeclarativeFormula.Operand(type, true, (scope, _) =>
                    scope.CurrentRecordField(field.Name) switch {
                        short value => (double)value,
                        int value => (double)value,
                        DateTime date when field.Type == CrystalSavedFieldType.Date => date.Date,
                        var value => value
                    },
                    IsInteger: field.Type is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32,
                    Definition: field.Type switch {
                        CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 => new ReportExpressionDefinition.Field(field.Name),
                        CrystalSavedFieldType.Number => new ReportExpressionDefinition.FormulaNumberField(field.Name),
                        CrystalSavedFieldType.String or CrystalSavedFieldType.Memo or CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime =>
                            new ReportExpressionDefinition.FormulaField(field.Name, field.Type == CrystalSavedFieldType.Date),
                        _ => null
                    }, IsDatabaseField: true);
            case 1:
                var calculated = bindFormula(reference.Index);
                Require(reference.Name == "@" + calculated.Name, "Unresolved declarative calculated field");
                if (calculated.MissingField is { } missing) {
                    if (recordMissingField is null) throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", calculated.Name, missing.Reason);
                    recordMissingField(missing);
                    return UnavailableOperand(calculated.Name, calculated.Type, missing, 1 + missing.Depth);
                }
                Require(calculated.Expression is not null, "Unresolved declarative calculated field");
                bool detail = calculated.Expression is not CrystalDeclarativeFormula { RequiresDetailRows: false }
                    && calculated.Expression!.Definition is not ReportExpressionDefinition.Literal;
                var formula = calculated.Expression as CrystalDeclarativeFormula;
                int depth = formula is null ? 1 : 1 + formula.Depth;
                return new CrystalDeclarativeFormula.Operand(calculated.Type, detail, calculated.Expression!.Evaluate, depth,
                    formula?.PrintUsage ?? CrystalDeclarativeFormula.PrintFields.None, IsInteger: formula?.IsInteger == true,
                    Definition: formula?.Definition ?? calculated.Expression.Definition as ReportExpressionDefinition.Literal,
                    UsesRandom: formula?.UsesRandom == true);
            case 3 when reference is ("Record Number", 3, 13 or 8):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, true,
                    (scope, _) => (double)(scope.CurrentRecordNumber() ?? throw new ReportException("REPORT_ADJACENT_RECORD_SCOPE",
                        reference.Name, "RecordNumber requires the current detail row.")),
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.AdjacentRecord, IsInteger: true,
                    Definition: new ReportExpressionDefinition.DetailRecordNumber());
            case 3 when reference is ("Print Date", 3, 0):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Date, false,
                    (scope, _) => CrystalLayoutReader.PrintDate(scope).Date,
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.PrintDate,
                    Definition: new ReportExpressionDefinition.PrintDate(AsText: false));
            case 3 when reference is ("Print Time", 3, 1):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Time, false,
                    (scope, _) => CrystalDeclarativeFormula.TimeValue(CrystalLayoutReader.PrintDate(scope)),
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.PrintDate);
            case 3 when reference is ("Data Date", 3, 4):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Date, false,
                    (scope, _) => CrystalLayoutReader.DataRefresh(scope).Date,
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.DataRefresh);
            case 3 when reference is ("Data Time", 3, 5):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Time, false,
                    (scope, _) => CrystalDeclarativeFormula.TimeValue(CrystalLayoutReader.DataRefresh(scope)),
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.DataRefresh);
            case 3 when reference is ("Page N of M", 3, 16):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, false,
                    (scope, _) => CrystalLayoutReader.PageLabel(scope),
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.PageNumber | CrystalDeclarativeFormula.PrintFields.PageCount,
                    Definition: new ReportExpressionDefinition.PageNumber(IncludeTotal: true));
            case 3 when reference is ("Page Number", 3, 17):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, (scope, _) => (double)scope.PageNumber,
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.PageNumber, IsInteger: true,
                    Definition: new ReportExpressionDefinition.PageCounter(Total: false));
            case 3 when reference is ("Total Page Count", 3, 15):
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, (scope, _) => (double)(scope.PageCount
                    ?? throw new ReportException("REPORT_PAGE_TOTAL_MISSING", reference.Name, "The final page count is not available.")),
                    PrintUsage: CrystalDeclarativeFormula.PrintFields.PageCount, IsInteger: true,
                    Definition: new ReportExpressionDefinition.PageCounter(Total: true));
            case 5:
                Require((uint)reference.Index < (uint)_parameters.Count, "Unresolved declarative parameter");
                var parameter = _parameters[reference.Index];
                Require(reference.Name == "?" + parameter.Name, "Conflicting declarative parameter name");
                if (parameter.ValueType == typeof(DateTime)) {
                    return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Date, false,
                        (scope, _) => scope.Parameter<DateTime>(parameter.Name).Date,
                        Definition: new ReportExpressionDefinition.DateParameter(parameter.Name), Parameter: parameter);
                }
                return parameter.ValueType == typeof(double)
                    ? new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, (scope, _) => scope.Parameter<double>(parameter.Name),
                        Definition: new ReportExpressionDefinition.NumberParameter(parameter.Name), Parameter: parameter)
                    : new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, false, (scope, _) => scope.Parameter<string>(parameter.Name),
                        Definition: new ReportExpressionDefinition.TextParameter(parameter.Name), Parameter: parameter);
            default:
                throw Unsupported("Declarative formula reference pool");
        }
    }
}
