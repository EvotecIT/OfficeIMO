using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Model;
using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates bound Crystal and Basic formulas using state owned by the current run.</summary>
internal sealed partial class CrystalDeclarativeFormula(string source, CrystalDeclarativeFormula.Operand result, bool usesCurrentField = false)
    : ReportExpression(source) {
    internal const int MaximumEvaluationDepth = 64;

    internal static double Finite(double value, string location) =>
        double.IsNaN(value) || double.IsInfinity(value)
            ? throw new ReportException("CRYSTAL_FORMULA_RANGE", location, "The formula requires a finite number.")
            : value;

    [Flags]
    internal enum PrintFields { None = 0, PageNumber = 1, PageCount = 2, AdjacentRecord = 4, NumberCapture = 8, GroupSummary = 16, ReportSummary = 32, PrintDate = 64, DataRefresh = 128, ExplicitPrint = 256,
        RepeatedHeader = 512, GroupContext = 1024 }
    private const PrintFields PaginationFields = PrintFields.PageNumber | PrintFields.PageCount;
    internal enum ReferenceKind { Field, Counter, ReportSummary, GroupName, Statistic, Document, Selection, GroupLevel }

    internal sealed record Operand(CrystalSavedFieldType Type, bool RequiresDetailRows,
        Func<ReportScope, CancellationToken, object?> Value, int Depth = 1, PrintFields PrintUsage = PrintFields.None,
        bool IsInteger = false, ReportExpressionDefinition? Definition = null, bool IsDatabaseField = false,
        bool IsUnboundDatabaseField = false, int? IncrementedSlot = null, ReportParameter? Parameter = null, bool UsesRandom = false);

    internal bool RequiresFreshRows { get; private init; }
    internal bool UsesRandom => result.UsesRandom;
    internal bool RequiresDetailRows => result.RequiresDetailRows;
    internal int Depth => result.Depth;
    internal bool IsInteger => result.IsInteger;
    internal PrintFields PrintUsage => result.PrintUsage;
    internal bool RequiresPrintPass => PrintUsage != PrintFields.None;
    internal bool UsesAdjacentRecords => (PrintUsage & PrintFields.AdjacentRecord) != 0;
    internal bool UsesPrintNumberCapture => (PrintUsage & PrintFields.NumberCapture) != 0;
    internal override bool DependsOnPage => (PrintUsage & PaginationFields) != 0;
    internal override bool DependsOnPageCount => RequiresPageCount;
    internal override bool DependsOnCurrentField => usesCurrentField;
    internal override ReportExpressionDefinition? Definition => result.Definition;
    internal bool RequiresPageCount => (PrintUsage & PrintFields.PageCount) != 0;

    internal static CrystalDeclarativeFormula Compile(string name, string source, CrystalSavedFieldType type,
        Func<string, ReferenceKind, Operand> resolve, bool declaresCurrentDate = false,
        Action<PrintNumberCapture>? bindNumberCapture = null, bool basicSyntax = false,
        Func<ReportSummaryOperation, string, string?, Operand>? resolveSummary = null, bool allowVersionFourteenFunctions = false,
        bool allowReportStatistics = false, bool printContext = false) {
        var parser = new Parser(name, source, resolve, bindNumberCapture: bindNumberCapture, basicSyntax: basicSyntax,
            resolveSummary: resolveSummary, allowVersionFourteenFunctions: allowVersionFourteenFunctions)
            { AllowReportStatistics = allowReportStatistics, PrintContext = printContext };
        var operand = parser.Compile(type, declaresCurrentDate);
        return new CrystalDeclarativeFormula(source, operand) { RequiresFreshRows = parser.RequiresFreshRows };
    }

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        return _ordered is null ? result.Value(scope, cancellationToken) : OrderedValue(scope, cancellationToken);
    }

    internal bool TryComparePageNumber(int pageNumber, out bool outcome) {
        outcome = false;
        if (PrintUsage != PrintFields.PageNumber) return false;
        var predicate = Definition;
        bool negated = false;
        while (predicate is ReportExpressionDefinition.LogicalNegation negation) {
            negated = !negated;
            predicate = negation.Operand;
        }
        if (predicate is not ReportExpressionDefinition.Comparison {
            Kind: ReportComparisonKind.Number
        } comparison || Resolve(comparison.Left) is not double left || Resolve(comparison.Right) is not double right) {
            return false;
        }
        outcome = Compare(left, right, comparison.Operator) != negated;
        return true;

        double? Resolve(ReportExpressionDefinition value) => value switch {
            ReportExpressionDefinition.PageCounter { Total: false } => pageNumber,
            ReportExpressionDefinition.IntegerLiteral integer => integer.Value,
            ReportExpressionDefinition.NumberLiteral number => number.Value,
            _ => null
        };
    }

    private sealed partial class Parser {
        private const int MaximumSyntaxDepth = 16;
        private readonly string _name;
        private readonly CrystalFormulaTokens _tokens;
        private readonly Func<string, ReferenceKind, Operand> _resolve;
        private readonly CrystalPrintProperty? _printProperty;
        private readonly CrystalSavedFieldType? _currentFieldType;
        private readonly Action<PrintNumberCapture>? _bindNumberCapture;
        private readonly Func<ReportSummaryOperation, string, string?, Operand>? _resolveSummary;
        private readonly bool _basicSyntax;
        private readonly bool _allowVersionFourteenFunctions;
        private readonly List<Token> _lookahead = new();
        private int _tokenIndex;
        private bool _expectsNumber;
        private bool _usesRandom;
        private Token _current;

        internal Parser(string name, string source, Func<string, ReferenceKind, Operand> resolve, CrystalPrintProperty? printProperty = null,
            CrystalSavedFieldType? currentFieldType = null, Action<PrintNumberCapture>? bindNumberCapture = null, bool basicSyntax = false,
            Func<ReportSummaryOperation, string, string?, Operand>? resolveSummary = null, bool allowVersionFourteenFunctions = false) {
            _allowVersionFourteenFunctions = allowVersionFourteenFunctions;
            _name = name;
            _tokens = new CrystalFormulaTokens(source, name, basicSyntax);
            // Track the whole program, including dependencies inside branches and local assignments.
            _resolve = (symbol, kind) => {
                var operand = resolve(symbol, kind);
                _usesRandom |= operand.UsesRandom;
                return operand;
            };
            _printProperty = printProperty;
            _currentFieldType = currentFieldType;
            _bindNumberCapture = bindNumberCapture;
            _resolveSummary = resolveSummary;
            _basicSyntax = basicSyntax;
            _current = TokenAt(0);
        }

        internal Operand Compile(CrystalSavedFieldType type, bool declaresCurrentDate) {
            _expectsNumber = type == CrystalSavedFieldType.Number && !_basicSyntax && _printProperty is null;
            Operand value;
            if (OrderedGlobals is not null || TextVariables is not null || _basicSyntax || AtWord("Local") || AtWord("Option") || AtWord("EvaluateAfter")
                || AtWord("WhileReadingRecords") || AtWord("BeforeReadingRecords") || AtWord("WhilePrintingRecords")) {
                value = ReadProgram(type);
            } else {
                value = type == CrystalSavedFieldType.Boolean ? ReadBoolean() : ReadValue(0);
            }
            if (_expectsNumber && value.Type == CrystalSavedFieldType.Currency) value = CurrencyNumber(value);
            if (!_basicSyntax && (_printProperty is CrystalPrintProperty.FontColor or CrystalPrintProperty.SectionBackgroundColor ||
                _printProperty is null && TokenAt(0).Text.Equals("ToText", StringComparison.OrdinalIgnoreCase)))
                Take(TokenKind.Symbol, ";");
            Require(value.Type == type && _current.Kind == TokenKind.End, "The formula result or trailing syntax is unsupported.");
            Require(declaresCurrentDate == _usesCurrentDate, "The CurrentDate operand differs from the native formula attributes.");
            Require(value.Depth <= MaximumEvaluationDepth, "The formula exceeds the evaluation depth limit.");
            return _usesRandom ? value with { UsesRandom = true } : value;
        }

        private Operand ReadValue(int depth) {
            Require(depth < MaximumSyntaxDepth, "The formula exceeds the conditional nesting limit.");
            return ReadArithmetic(depth);
        }

        private Operand ReadArithmetic(int depth) {
            var value = ReadAdditive(ReadIntegerProduct(depth, modulo: true), depth);
            if (!Take(TokenKind.Symbol, "&")) return value;
            var parts = new List<Operand> { AsText(value) };
            do {
                parts.Add(AsText(ReadAdditive(ReadIntegerProduct(depth, modulo: true), depth)));
            } while (Take(TokenKind.Symbol, "&"));
            return Concatenated(parts);
        }

        private Operand ReadAdditive(Operand first, int depth) {
            bool text = first.Type == CrystalSavedFieldType.String;
            if (!TakeAdditiveOperator(out bool subtract)) return first;
            Require(depth < MaximumSyntaxDepth, "The formula exceeds the conditional nesting limit.");
            if (first.Type == CrystalSavedFieldType.Date && subtract) {
                var difference = SubtractCalendarDates(first, ReadPrimary(depth));
                return ReadAdditive(difference, depth + 1);
            }
            var terms = new List<(Operand Value, bool Subtract)> { (first, false) };
            do {
                terms.Add((ReadIntegerProduct(depth, modulo: true), subtract));
            } while (TakeAdditiveOperator(out subtract));
            int money = terms.FindIndex(term => term.Value.Type == CrystalSavedFieldType.Currency);
            if (money >= 0) {
                Require(terms.All(term => term.Value.Type is CrystalSavedFieldType.Currency or CrystalSavedFieldType.Number),
                    "Currency sums require Currency or Number operands.");
                // Evaluate the Number prefix first. After the first Currency term, every
                // addition or subtraction converts its Number operand to four places.
                if (money > 1) terms = [(AddNumbers(terms.GetRange(0, money)), false), .. terms.Skip(money)];
                for (int i = 0; i < terms.Count; i++) {
                    if (terms[i].Value.Type == CrystalSavedFieldType.Number)
                        terms[i] = (ConvertNumberToCurrency(terms[i].Value), terms[i].Subtract);
                }
                return CurrencyArithmetic(terms, product: false);
            }
            Require(first.Type == CrystalSavedFieldType.Number || text, "Addition and subtraction require Number operands or text concatenation.");
            Require(terms.All(term => term.Value.Type == first.Type && (!text || !term.Subtract)),
                "Addition requires matching scalar operands and subtraction requires Number operands.");
            return text ? Concatenated(terms.Select(term => term.Value).ToList()) : AddNumbers(terms);
        }

        private Operand AddNumbers(List<(Operand Value, bool Subtract)> terms) {
            var first = terms[0].Value;
            string name = _name;
            var definition = terms.All(term => term.Value.Definition is not null)
                ? new ReportExpressionDefinition.NumberArithmetic(terms.Select(term => (term.Value.Definition!, term.Subtract)).ToArray()) : null;
            return new Operand(first.Type, terms.Any(term => term.Value.RequiresDetailRows), Evaluate,
                1 + terms.Max(term => term.Value.Depth), terms.Aggregate(PrintFields.None, (usage, term) => usage | term.Value.PrintUsage),
                Definition: definition, IncrementedSlot: terms.Count == 2 && !terms[1].Subtract
                    && terms[1].Value.Definition is ReportExpressionDefinition.IntegerLiteral { Value: 1 }
                    ? _variables.Values.FirstOrDefault(variable => variable.Global && ReferenceEquals(variable.Load, first))?.Slot : null);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                if (first.Value(scope, token) is not double result) return null;
                for (int i = 1; i < terms.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    var term = terms[i];
                    if (term.Value.Value(scope, token) is not double number) return null;
                    result = term.Subtract ? result - number : result + number;
                    if (double.IsInfinity(result) || double.IsNaN(result)) {
                        throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The arithmetic result must be finite.");
                    }
                }
                return result;
            }
        }

        private Operand Concatenated(List<Operand> parts) {
            string name = _name;
            var definition = parts.All(part => part.Definition is not null)
                ? new ReportExpressionDefinition.TextConcatenation(parts.Select(part => part.Definition!).ToArray()) : null;
            return new Operand(CrystalSavedFieldType.String, parts.Any(part => part.RequiresDetailRows), (scope, token) => {
                var result = new StringBuilder();
                foreach (var part in parts) {
                    token.ThrowIfCancellationRequested();
                    if (part.Value(scope, token) is not string value) return null;
                    if (value.Length > CrystalFormulaTokens.MaximumStringCharacters - result.Length) throw StringTooLong(name);
                    scope.SpendWork(value.Length + 1L);
                    result.Append(value);
                }
                return result.ToString();
            }, 1 + parts.Max(part => part.Depth), parts.Aggregate(PrintFields.None, (usage, part) => usage | part.PrintUsage),
                Definition: definition);
        }

        private bool TakeAdditiveOperator(out bool subtract) {
            subtract = Take(TokenKind.Symbol, "-");
            return subtract || Take(TokenKind.Symbol, "+");
        }

        private Operand ReadScalar(int depth) {
            if (Take(TokenKind.Symbol, "$")) return CurrencyLiteral();
            if (_current.Kind == TokenKind.Calendar) return DateLiteral();
            if (Take(TokenKind.Word, "True")) return Constant(CrystalSavedFieldType.Boolean, true);
            if (Take(TokenKind.Word, "False")) return Constant(CrystalSavedFieldType.Boolean, false);
            if (AtWord("HasValue") || AtWord("GetValueDescriptions")) return ReadParameterFunction();
            if (Take(TokenKind.Word, "IsNull")) return ReadNullCheck();
            if (Take(TokenKind.Word, _basicSyntax ? "PreviousValue" : "Previous")) return ReadAdjacentRecord(-1, checkNull: false);
            if (Take(TokenKind.Word, _basicSyntax ? "NextValue" : "Next")) return ReadAdjacentRecord(1, checkNull: false);
            if (Take(TokenKind.Word, "OnFirstRecord")) return RecordBoundary(-1);
            if (Take(TokenKind.Word, "OnLastRecord")) return RecordBoundary(1);
            if (_printProperty is null or CrystalPrintProperty.SectionVisibility && Take(TokenKind.Word, "InRepeatedGroupHeader"))
                return new Operand(CrystalSavedFieldType.Boolean, false, (scope, _) => scope.RepeatedHeader,
                    PrintUsage: PrintFields.RepeatedHeader);
            if (_printProperty is CrystalPrintProperty.FontColor or CrystalPrintProperty.SectionBackgroundColor && _current.Kind == TokenKind.Word &&
                ReadColorValue(depth) is { } color) return color;
            if (_printProperty is null or CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionBackgroundColor
                && Take(TokenKind.Word, "RecordNumber"))
                return ResolveReference("Record Number", ReferenceKind.Counter);
            if (_printProperty is null) {
                if (Take(TokenKind.Word, "PageNofM")) return ResolveReference("Page N of M", ReferenceKind.Counter);
                if (Take(TokenKind.Word, "GroupNumber"))
                    return new Operand(CrystalSavedFieldType.Number, false, (scope, _) => (double)scope.GroupNumber,
                        PrintUsage: PrintFields.GroupContext, IsInteger: true);
                if (Take(TokenKind.Word, "GroupingLevel")) return ReadGroupingLevel();
                if (Take(TokenKind.Word, "CountHierarchicalChildren")) return ReadHierarchy(depth, countChildren: true);
                if (Take(TokenKind.Word, "HierarchyLevel")) return ReadHierarchy(depth, countChildren: false);
                if (Take(TokenKind.Word, "RecordSelection")) return ResolveReference("RecordSelection", ReferenceKind.Selection);
                if (Take(TokenKind.Word, "GroupSelection")) return ResolveReference("GroupSelection", ReferenceKind.Selection);
                if (Take(TokenKind.Word, "DrillDownGroupLevel"))
                    return new Operand(CrystalSavedFieldType.Number, false, (_, _) => 0d, PrintUsage: PrintFields.ExplicitPrint, IsInteger: true);
                if (Take(TokenKind.Word, "Filename")) return ContextText(nameof(ReportData.FileName), c => c.FileName);
                if (Take(TokenKind.Word, "SelectionLocale")) return ContextText(nameof(ReportData.SelectionLocale), c => c.SelectionLocale);
                if (Take(TokenKind.Word, "CurrentCEUserName")) return ContextText(nameof(ReportData.EnterpriseUser), c => c.EnterpriseUser?.Name);
                if (Take(TokenKind.Word, "CurrentCEUserTimeZone"))
                    return ContextText(nameof(ReportData.EnterpriseUser), c => c.EnterpriseUser?.TimeZone, timeZone: true);
                if (Take(TokenKind.Word, "CurrentCEUserID"))
                    return new Operand(CrystalSavedFieldType.Number, false, (scope, _) =>
                        (double)(scope.Context.EnterpriseUser?.Id ?? throw MissingContext(nameof(ReportData.EnterpriseUser))),
                        PrintUsage: UseHostContext(), IsInteger: true);
                if (Take(TokenKind.Word, "ContentLocale"))
                    return new Operand(CrystalSavedFieldType.String, false, (scope, _) => scope.Culture.Name, PrintUsage: PrintFields.ExplicitPrint);
                if (Take(TokenKind.Word, "PrintTimeZone")) return TimeZoneText(refresh: false);
                if (Take(TokenKind.Word, "DataTimeZone")) return TimeZoneText(refresh: true);
                if (_current.Kind == TokenKind.Word && CrystalFormulaTokens.DocumentProperty(_current.Text) is { } property) {
                    Advance();
                    return ResolveReference(property, ReferenceKind.Document);
                }
                if (Take(TokenKind.Word, "PrintDate")) return ResolveReference("Print Date", ReferenceKind.Counter);
                if (Take(TokenKind.Word, "PrintTime")) return ResolveReference("Print Time", ReferenceKind.Counter);
                if (Take(TokenKind.Word, "DataDate")) return ResolveReference("Data Date", ReferenceKind.Counter);
                if (Take(TokenKind.Word, "DataTime")) return ResolveReference("Data Time", ReferenceKind.Counter);
                if (AtWord("PageNumber") || AtWord("TotalPageCount")) return ReadPageCounter();
            }
            if (Take(TokenKind.Word, "PreviousIsNull")) return ReadAdjacentRecord(-1, checkNull: true);
            if (Take(TokenKind.Word, "NextIsNull")) return ReadAdjacentRecord(1, checkNull: true);
            if (!_basicSyntax && Take(TokenKind.Word, "Select")) return ReadCrystalSelect(depth);
            if (Take(TokenKind.Word, "Switch")) return ReadSwitch(depth);
            if (Take(TokenKind.Word, "IIf")) return ReadImmediateConditional(depth);
            if (!_basicSyntax && Take(TokenKind.Word, "If")) return ReadIf(depth);
            if (Take(TokenKind.Word, "Abs")) return NumberFunction(ReadNumberArgument(depth), ReportNumberFunction.Absolute);
            if (AtWord("CurrentDate") || AtWord("CurrentTime") || AtWord("CurrentDateTime") || AtWord("Timer") || AtWord("Now"))
                return ReadClock(Read(TokenKind.Word).ToUpperInvariant());
            if (_current.Kind == TokenKind.Word && WeekConstant(_current.Text) is int constant) {
                Advance();
                return IntegerConstant(constant);
            }
            if (Grid is { } grid && _current.Kind == TokenKind.Word && ReadGridFunction(grid, depth) is { } cell)
                return cell;
            if (_currentFieldType is { } currentType && Take(TokenKind.Word, "CurrentFieldValue")) {
                UsesCurrentField = true;
                string name = _name;
                return new Operand(currentType, false, (scope, _) => CheckedScalar(scope.CurrentFieldValue switch {
                    short value => (double)value,
                    int value => (double)value,
                    // Integer sums use Decimal storage even when the field binds as a Number.
                    decimal value when currentType == CrystalSavedFieldType.Number => ExactNumber(value, name),
                    DateTime date when currentType == CrystalSavedFieldType.Date => date.Date,
                    var other => other
                }, name), Definition: currentType switch {
                    CrystalSavedFieldType.Number => new ReportExpressionDefinition.CurrentNumber(),
                    CrystalSavedFieldType.Currency when _printProperty == CrystalPrintProperty.ObjectVisibility =>
                        new ReportExpressionDefinition.CurrentCurrency(),
                    CrystalSavedFieldType.String => new ReportExpressionDefinition.CurrentText(),
                    _ => null
                });
            }
            if (_printProperty == CrystalPrintProperty.ObjectVisibility && Take(TokenKind.Word, "Sum")) return ReadPrintSummary();
            if (_resolveSummary is not null && _current.Kind == TokenKind.Word) {
                bool percentage = _current.Text.StartsWith("PercentOf", StringComparison.OrdinalIgnoreCase);
                string operation = percentage ? _current.Text.Substring(9) : _current.Text;
                if (Statistic(operation) is { } summary && (percentage
                    || TokenAt(_tokenIndex + 1) is { Kind: TokenKind.Symbol, Text: "(" }
                        && TokenAt(_tokenIndex + 2).Kind == TokenKind.Field)) {
                    Advance();
                    return ReadScopedSummary(summary, _resolveSummary, percentage);
                }
            }
            if (_printProperty == CrystalPrintProperty.SectionVisibility && Take(TokenKind.Word, "GroupName")) {
                Expect(TokenKind.Symbol, "(");
                string key = Read(TokenKind.Field);
                Expect(TokenKind.Symbol, ")");
                return ResolveReference(key, ReferenceKind.GroupName);
            }
            if (_printProperty == CrystalPrintProperty.SectionVisibility && _current.Kind == TokenKind.Word
                && _current.Text.Equals("PageNumber", StringComparison.OrdinalIgnoreCase)) return ReadPageCounter();
            if (Take(TokenKind.Word, "ToText") || Take(TokenKind.Word, "CStr")) return ReadToText(depth);
            if (_current.Kind == TokenKind.Word && (CrystalFormulaTokens.IsScalarFunction(_current.Text)
                || AllowReportStatistics && Statistic(_current.Text).HasValue
                || AtWord("DateDiff") || AtWord("Date") || AtWord("DateTime")))
                return ReadFunction(depth);
            if (_current.Kind == TokenKind.Field) return ReadReference();
            if (Take(TokenKind.Symbol, "(")) {
                if (!_basicSyntax && Take(TokenKind.Word, "NumberVar")) return ReadNumberCapture();
                var grouped = ReadValue(depth + 1);
                Expect(TokenKind.Symbol, ")");
                return grouped;
            }
            if (Take(TokenKind.Word, "Chr")) {
                Expect(TokenKind.Symbol, "(");
                int code = ReadInteger();
                Require(code is >= 1 and <= 127, "The character is outside the qualified ASCII Chr range.");
                Expect(TokenKind.Symbol, ")");
                return Constant(CrystalSavedFieldType.String, ((char)code).ToString());
            }
            return _current.Kind == TokenKind.String ? Constant(CrystalSavedFieldType.String, Read(TokenKind.String)) : ReadNumberLiteral();
        }

        private Operand ReadIf(int depth) {
            var test = ReadCondition(depth + 1);
            Expect(TokenKind.Word, "Then");
            var positive = ReadArgumentValue(depth + 1);
            var negative = Take(TokenKind.Word, "Else") ? ReadArgumentValue(depth + 1) : DefaultConditionalResult(positive.Type);
            return Conditional(test, positive, negative);
        }

        private Operand ReadArgumentValue(int depth) => BooleanArgument() ? ReadBoolean(depth) : ReadValue(depth);

        private Operand ReadImmediateConditional(int depth) {
            Expect(TokenKind.Symbol, "(");
            var test = ReadCondition(depth + 1);
            Expect(TokenKind.Symbol, ",");
            var positive = ReadArgumentValue(depth + 1);
            Expect(TokenKind.Symbol, ",");
            var negative = ReadArgumentValue(depth + 1);
            Expect(TokenKind.Symbol, ")");
            return Conditional(test, positive, negative, evaluateBoth: true);
        }

        private Operand Conditional(Condition test, Operand positive, Operand negative, bool evaluateBoth = false) {
            if (_expectsNumber && positive.Type != negative.Type) {
                if (positive.Type == CrystalSavedFieldType.Currency && negative.Type == CrystalSavedFieldType.Number)
                    positive = CurrencyNumber(positive);
                else if (negative.Type == CrystalSavedFieldType.Currency && positive.Type == CrystalSavedFieldType.Number)
                    negative = CurrencyNumber(negative);
            }
            Require(positive.Type == negative.Type, "The conditional branches have different types.");
            ReportExpressionDefinition? definition = test.Definition is { } predicate &&
                positive.Definition is { } whenTrue && negative.Definition is { } whenFalse
                ? positive.Type switch {
                    CrystalSavedFieldType.Number => new ReportExpressionDefinition.ConditionalNumber(predicate, whenTrue, whenFalse, evaluateBoth),
                    CrystalSavedFieldType.String => new ReportExpressionDefinition.ConditionalText(predicate, whenTrue, whenFalse, evaluateBoth),
                    CrystalSavedFieldType.Boolean => new ReportExpressionDefinition.ConditionalBoolean(predicate, whenTrue, whenFalse, evaluateBoth),
                    _ => null
                }
                : null;
            return new Operand(positive.Type, test.RequiresDetailRows || positive.RequiresDetailRows || negative.RequiresDetailRows,
                evaluateBoth ? EvaluateBoth : EvaluateSelected, 1 + Math.Max(test.Depth, Math.Max(positive.Depth, negative.Depth)),
                test.PrintUsage | positive.PrintUsage | negative.PrintUsage, IsInteger: positive.IsInteger && negative.IsInteger,
                Definition: definition);

            object? EvaluateSelected(ReportScope scope, CancellationToken token) => test.Evaluate(scope, token) switch {
                true => positive.Value(scope, token),
                false => negative.Value(scope, token),
                null => null
            };

            object? EvaluateBoth(ReportScope scope, CancellationToken token) {
                if (test.Evaluate(scope, token) is not bool selectPositive || positive.Value(scope, token) is not { } whenTrue) return null;
                var whenFalse = negative.Value(scope, token);
                return whenFalse is null ? null : selectPositive ? whenTrue : whenFalse;
            }
        }

        private Operand ReadNullCheck() {
            Expect(TokenKind.Symbol, "(");
            var input = _resolve(Read(TokenKind.Field), ReferenceKind.Field);
            bool dateAlias = _printProperty == CrystalPrintProperty.ObjectVisibility && input.Type == CrystalSavedFieldType.DateTime
                && input.Definition is ReportExpressionDefinition.FormulaField && input.RequiresDetailRows && input.PrintUsage == PrintFields.None;
            Require(input.IsDatabaseField || dateAlias, "The null check requires a bound database field.");
            Expect(TokenKind.Symbol, ")");
            return new Operand(CrystalSavedFieldType.Boolean, true, (scope, token) => input.Value(scope, token) is null, 1 + input.Depth,
                Definition: input.Definition is { } field ? new ReportExpressionDefinition.IsNull(field) : null);
        }

        private Operand RecordBoundary(int offset) =>
            new(CrystalSavedFieldType.Boolean, true, (scope, _) => scope.AdjacentRecord(CrystalLayoutReader.DatasetName, offset) is null,
                PrintUsage: PrintFields.AdjacentRecord,
                Definition: _printProperty == CrystalPrintProperty.NewPageBefore && offset == -1
                    ? new ReportExpressionDefinition.FirstRecord() : null);

        private Operand ReadAdjacentRecord(int offset, bool checkNull) {
            Expect(TokenKind.Symbol, "(");
            var input = checkNull ? _resolve(Read(TokenKind.Field), ReferenceKind.Field) : ReadReference();
            Require(input.IsDatabaseField, "An adjacent-record function requires a bound database field.");
            Expect(TokenKind.Symbol, ")");
            return new Operand(checkNull ? CrystalSavedFieldType.Boolean : input.Type, true, Evaluate,
                1 + input.Depth, PrintFields.AdjacentRecord, IsInteger: !checkNull && input.IsInteger);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                var row = scope.AdjacentRecord(CrystalLayoutReader.DatasetName, offset);
                var value = row is null ? null : input.Value(scope.WithRecord(row), token);
                return checkNull ? value is null : value;
            }
        }

        private Operand DefaultConditionalResult(CrystalSavedFieldType type) => type switch {
            CrystalSavedFieldType.Number => IntegerConstant(0),
            CrystalSavedFieldType.Currency => Constant(type, 0m),
            CrystalSavedFieldType.String => Constant(type, string.Empty),
            _ => throw _tokens.Unsupported(_current.Offset, "This conditional result type requires an explicit default value.")
        };

        private Operand ReadToText(int depth) {
            Require(depth < MaximumSyntaxDepth, "The formula exceeds the conditional nesting limit.");
            Expect(TokenKind.Symbol, "(");
            var input = BooleanArgument() ? ReadBoolean(depth + 1) : ReadArithmetic(depth + 1);
            if (Take(TokenKind.Symbol, ")")) {
                if (input.Type is CrystalSavedFieldType.Time or CrystalSavedFieldType.DateTime or CrystalSavedFieldType.Boolean)
                    return AsText(input, explicitConversion: true);
                if (input.Type == CrystalSavedFieldType.Date) {
                    string location = _name;
                    return new Operand(CrystalSavedFieldType.String, input.RequiresDetailRows,
                        (scope, token) => input.Value(scope, token) is DateTime day ? ReportScope.FormatDate(day, "d", scope.Culture, location) : null,
                        1 + input.Depth, input.PrintUsage);
                }
                return ReadNumberText(input, depth, defaults: true);
            }

            if (IsDateType(input.Type)) return ReadFormattedDate(input);
            Expect(TokenKind.Symbol, ",");
            return ReadNumberText(input, depth, defaults: false);
        }

        private Operand ReadPageCounter() {
            string function = Read(TokenKind.Word);
            bool usesTotal = function.Equals("TotalPageCount", StringComparison.OrdinalIgnoreCase);
            Require(usesTotal || function.Equals("PageNumber", StringComparison.OrdinalIgnoreCase),
                "The special field is outside the qualified page counter binding.");
            var input = _resolve(usesTotal ? "Total Page Count" : "Page Number", ReferenceKind.Counter);
            Require(input.PrintUsage == (usesTotal ? PrintFields.PageCount : PrintFields.PageNumber) && input.Type == CrystalSavedFieldType.Number,
                "The formula requires the declared Crystal page counter.");
            return input;
        }

        private Operand ReadSwitch(int depth) {
            Expect(TokenKind.Symbol, "(");
            var cases = new List<(Condition Test, Operand Value)>();
            Operand fallback;
            while (true) {
                bool unconditional = Take(TokenKind.Word, "True");
                var test = unconditional ? null : ReadCondition(depth + 1);
                Expect(TokenKind.Symbol, ",");
                var value = ReadValue(depth + 1);
                if (test is null) {
                    Expect(TokenKind.Symbol, ")");
                    fallback = value;
                    break;
                }
                cases.Add((test, value));
                if (Take(TokenKind.Symbol, ")")) {
                    fallback = DefaultConditionalResult(value.Type);
                    break;
                }
                Expect(TokenKind.Symbol, ",");
            }
            Require(cases.All(item => item.Value.Type == fallback.Type), "Switch results have different types.");
            ReportExpressionDefinition? definition = null;
            if (fallback.Type is CrystalSavedFieldType.String or CrystalSavedFieldType.Number
                && fallback.Definition is { } otherwiseDefinition
                && cases.All(item => item.Test.Definition is not null && item.Value.Definition is not null)) {
                var branches = cases.Select(item => (item.Test.Definition!, item.Value.Definition!)).ToArray();
                definition = fallback.Type == CrystalSavedFieldType.String
                    ? new ReportExpressionDefinition.TextSwitch(branches, otherwiseDefinition)
                    : new ReportExpressionDefinition.NumberSwitch(branches, otherwiseDefinition);
            }
            return new Operand(fallback.Type, fallback.RequiresDetailRows || cases.Any(item => item.Test.RequiresDetailRows || item.Value.RequiresDetailRows),
                Evaluate, 1 + cases.Aggregate(fallback.Depth, (current, item) => Math.Max(current, Math.Max(item.Test.Depth, item.Value.Depth))),
                cases.Aggregate(fallback.PrintUsage, (usage, item) => usage | item.Test.PrintUsage | item.Value.PrintUsage),
                IsInteger: fallback.IsInteger && cases.All(item => item.Value.IsInteger), Definition: definition);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                object? selected = null;
                // Crystal evaluates the arguments in order, even after finding the first matching expression.
                foreach (var item in cases) {
                    bool? matches = item.Test.Evaluate(scope, token);
                    if (matches is null) return null;
                    object? value = item.Value.Value(scope, token);
                    if (value is null) return null;
                    if (matches == true && selected is null) selected = value;
                }
                object? otherwise = fallback.Value(scope, token);
                return otherwise is null ? null : selected ?? otherwise;
            }
        }

        private Condition ReadCondition(int depth) => ReadLogical(depth, 0);

        private Condition ReadDisjunction(int depth) {
            var first = ReadConjunction(depth);
            if (!Take(TokenKind.Word, "Or")) return first;
            var terms = new List<Condition> { first };
            do {
                terms.Add(ReadConjunction(depth));
            } while (Take(TokenKind.Word, "Or"));
            return CombineConditions(terms, stopOn: true);
        }

        private Condition ReadConjunction(int depth) {
            var first = ReadNegation(depth);
            if (!Take(TokenKind.Word, "And")) return first;
            var terms = new List<Condition> { first };
            do {
                terms.Add(ReadNegation(depth));
            } while (Take(TokenKind.Word, "And"));
            return CombineConditions(terms, stopOn: false);
        }

        private Condition ReadNegation(int depth) {
            if (!Take(TokenKind.Word, "Not")) return ReadComparison(depth);
            Require(depth < MaximumSyntaxDepth, "The formula exceeds the conditional nesting limit.");
            var condition = ReadNegation(depth + 1);
            return condition with {
                Evaluate = (scope, token) => !condition.Evaluate(scope, token),
                Depth = condition.Depth + 1,
                Definition = condition.Definition is { } predicate ? new ReportExpressionDefinition.LogicalNegation(predicate) : null
            };
        }

        private static Condition CombineConditions(IReadOnlyList<Condition> terms, bool stopOn) {
            var definition = terms.All(term => term.Definition is not null)
                ? new ReportExpressionDefinition.LogicalCondition(terms.Select(term => term.Definition!).ToArray(), stopOn)
                : null;
            return new Condition(terms.Any(term => term.RequiresDetailRows), Evaluate, 1 + terms.Max(term => term.Depth),
                terms.Aggregate(PrintFields.None, (usage, term) => usage | term.PrintUsage), definition);

            bool? Evaluate(ReportScope scope, CancellationToken token) {
                foreach (var term in terms) {
                    bool? value = term.Evaluate(scope, token);
                    if (value is null || value == stopOn) return value;
                }
                return !stopOn;
            }
        }

        private Condition ReadComparison(int depth) {
            Require(depth < 16, "The formula exceeds the conditional nesting limit.");
            if (_current is { Kind: TokenKind.Symbol, Text: "(" } && !StartsGroupedOperand()) {
                Advance();
                var grouped = ReadCondition(depth + 1);
                Expect(TokenKind.Symbol, ")");
                return grouped;
            }
            if (AtWord("CurrentPageOrientation") || AtWord("crLandscape") || AtWord("crPortrait")) return ReadOrientation();
            var left = ReadValue(depth);
            if (Take(TokenKind.Word, "In")) return ReadMembership(left, depth);
            if (Take(TokenKind.Word, "Like")) return StringPattern(left, ReadValue(depth + 1), like: true);
            if (left.Type == CrystalSavedFieldType.Boolean && (_current.Kind != TokenKind.Symbol || _current.Text is ")" or "," or ";")) {
                var test = left.Definition switch {
                    ReportExpressionDefinition.Comparison or ReportExpressionDefinition.LogicalCondition
                        or ReportExpressionDefinition.LogicalNegation => left.Definition,
                    { } operand => new ReportExpressionDefinition.Comparison(operand, new ReportExpressionDefinition.BooleanLiteral(true),
                        ReportComparisonOperator.Equal, ReportComparisonKind.Boolean),
                    _ => null
                };
                return new Condition(left.RequiresDetailRows, (scope, token) => (bool?)left.Value(scope, token),
                    left.Depth, left.PrintUsage, test);
            }
            string operation = Read(TokenKind.Symbol);
            var comparison = ComparisonOperator(left.Type, operation);
            var right = ReadValue(depth);
            if (left.Type == CrystalSavedFieldType.Currency || right.Type == CrystalSavedFieldType.Currency) {
                left = CurrencyOperand(left);
                right = CurrencyOperand(right);
            }
            Require(left.Type == right.Type || (_printProperty == CrystalPrintProperty.FontColor && operation == "<" &&
                left.Type == CrystalSavedFieldType.DateTime && right.Type == CrystalSavedFieldType.Date),
                "The comparison operands have different types.");
            var definition = left.Definition is { } leftValue && right.Definition is { } rightValue
                ? new ReportExpressionDefinition.Comparison(leftValue, rightValue, comparison, ComparisonKind(left.Type))
                : null;
            return new Condition(left.RequiresDetailRows || right.RequiresDetailRows,
                (scope, token) => EvaluateComparison(left, right, comparison, scope, token), Math.Max(left.Depth, right.Depth),
                left.PrintUsage | right.PrintUsage, definition);
        }

        private Operand CurrencyOperand(Operand operand) {
            if (operand.Type == CrystalSavedFieldType.Currency) {
                // A visibility test compares the actual Decimal from the host.
                // Arithmetic and conversions still validate the four-place Currency range.
                if (operand.Definition is ReportExpressionDefinition.CurrentCurrency or ReportExpressionDefinition.CurrencyLiteral)
                    return operand;
                string name = _name;
                return operand with {
                    Definition = _printProperty == CrystalPrintProperty.FontColor &&
                        operand.Definition is ReportExpressionDefinition.Sum { InGroup: true } ? operand.Definition : null,
                    Value = (scope, token) => operand.Value(scope, token) is { } amount ? RequireCurrency(amount, name) : null
                };
            }
            Require(operand.Type == CrystalSavedFieldType.Number, "Currency comparisons require a Currency or Number operand.");
            var converted = ConvertNumberToCurrency(operand);
            return _printProperty == CrystalPrintProperty.FontColor && operand.Definition is ReportExpressionDefinition.IntegerLiteral
                ? converted with { Definition = operand.Definition } : converted;
        }

        private ReportComparisonOperator ComparisonOperator(CrystalSavedFieldType type, string operation) {
            Require(type is CrystalSavedFieldType.String or CrystalSavedFieldType.Number or CrystalSavedFieldType.Boolean
                or CrystalSavedFieldType.Currency || IsDateType(type),
                "A comparison requires a text, numeric, Boolean or date operand.");
            Require(operation is "=" or "<>" || (type != CrystalSavedFieldType.Boolean
                && operation is ("<" or "<=" or ">" or ">=")),
                "The comparison operator is unsupported for this operand type.");
            return operation switch {
                "=" => ReportComparisonOperator.Equal,
                "<>" => ReportComparisonOperator.NotEqual,
                "<" => ReportComparisonOperator.LessThan,
                "<=" => ReportComparisonOperator.LessThanOrEqual,
                ">" => ReportComparisonOperator.GreaterThan,
                ">=" => ReportComparisonOperator.GreaterThanOrEqual,
                _ => throw new InvalidOperationException("The compiled Crystal comparison has an unknown operator.")
            };
        }

        private static ReportComparisonKind ComparisonKind(CrystalSavedFieldType type) => type switch {
            CrystalSavedFieldType.String => ReportComparisonKind.OrdinalText,
            CrystalSavedFieldType.Number => ReportComparisonKind.Number,
            CrystalSavedFieldType.Boolean => ReportComparisonKind.Boolean,
            CrystalSavedFieldType.Currency => ReportComparisonKind.Decimal,
            _ => ReportComparisonKind.Date
        };

        private bool StartsGroupedOperand() {
            int level = 1;
            for (int index = _tokenIndex + 1; ; index++) {
                var token = TokenAt(index);
                if (token.Kind == TokenKind.End) return false;
                if (token is { Kind: TokenKind.Symbol, Text: "(" }) level++;
                if (token is { Kind: TokenKind.Symbol, Text: ")" } && --level == 0) {
                    var next = TokenAt(index + 1);
                    return next.Kind == TokenKind.Word && next.Text.ToUpperInvariant() is "IN" or "LIKE" or "MOD"
                        || next is { Kind: TokenKind.Symbol, Text: "=" or "<>" or "<" or "<=" or ">" or ">=" or "+" or "-" or "*" or "/" or "&" or "\\" or "^" or "%" };
                }
            }
        }

        private Operand ReadNumberLiteral() {
            bool negative = Take(TokenKind.Symbol, "-");
            if (!negative) Take(TokenKind.Symbol, "+");
            var token = _current;
            Require(token.Kind is TokenKind.Integer or TokenKind.Decimal, "The formula contains an unexpected operand.");
            Advance();
            string digits = negative ? "-" + token.Text : token.Text;
            if (token.Kind == TokenKind.Integer && int.TryParse(digits, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int integer)) {
                return IntegerConstant(integer);
            }
            if (!OfficeRoundTripNumberText.TryParse(digits, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out double number)
                || double.IsNaN(number) || double.IsInfinity(number) || (number == 0 && digits.Any(ch => ch is >= '1' and <= '9'))) {
                throw _tokens.Unsupported(token.Offset, "The numeric literal exceeds the finite Number range.");
            }
            return Constant(CrystalSavedFieldType.Number, number);
        }

        private static double? NumericLiteral(ReportExpressionDefinition? expression) => expression switch {
            ReportExpressionDefinition.IntegerLiteral integer => integer.Value,
            ReportExpressionDefinition.NumberLiteral number => number.Value,
            _ => null
        };

        private int ReadInteger() {
            bool negative = Take(TokenKind.Symbol, "-");
            string digits = Read(TokenKind.Integer);
            Require(int.TryParse(negative ? "-" + digits : digits, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture,
                out int number), "The integer literal exceeds the signed integer range.");
            return number;
        }

        private static Operand Constant(CrystalSavedFieldType type, object value) => new(type, false, (_, _) => value,
            Definition: value switch {
                string text => new ReportExpressionDefinition.Literal(text),
                bool boolean => new ReportExpressionDefinition.BooleanLiteral(boolean),
                double number when type == CrystalSavedFieldType.Number => new ReportExpressionDefinition.NumberLiteral(number),
                DateTime date when type == CrystalSavedFieldType.Date => new ReportExpressionDefinition.CalendarDate(date),
                _ => null
            });

        private static Operand IntegerConstant(int value) => new(CrystalSavedFieldType.Number, false, (_, _) => (double)value,
            IsInteger: true, Definition: new ReportExpressionDefinition.IntegerLiteral(value));

        private Operand ReadReference() => ResolveReference(Read(TokenKind.Field));

        private Operand ResolveReference(string symbol, ReferenceKind kind = ReferenceKind.Field) {
            var reference = _resolve(symbol, kind);
            if (reference is { IsDatabaseField: true, Type: CrystalSavedFieldType.String,
                Definition: ReportExpressionDefinition.FormulaField field }) _textBinding = field.Name;
            if (reference.Type is not (CrystalSavedFieldType.String or CrystalSavedFieldType.Number)) return reference;
            string name = _name;
            return reference with { Value = (scope, token) => CheckedScalar(reference.Value(scope, token), name) };
        }

        private static object? CheckedScalar(object? value, string name) {
            if (value is string text && text.Length > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
            if (value is double number) Finite(number, name);
            return value;
        }

        private static ReportException StringTooLong(string name) =>
            new("CRYSTAL_FORMULA_RANGE", name, "The text exceeds the Crystal formula length limit.");

        private string Read(TokenKind kind) {
            Require(_current.Kind == kind, "The formula contains an unexpected operand.");
            string text = _current.Text;
            Advance();
            return text;
        }

        private void Expect(TokenKind kind, string text) =>
            Require(Take(kind, text), $"The formula requires '{text}'.");

        private bool Take(TokenKind kind, string text) {
            if (_current.Kind != kind || !string.Equals(_current.Text, text, StringComparison.OrdinalIgnoreCase)) return false;
            Advance();
            return true;
        }

        private void Advance() => _current = TokenAt(++_tokenIndex);

        private Token TokenAt(int index) {
            if (index == _lookahead.Count) _lookahead.Add(_tokens.Read());
            return _lookahead[index];
        }

        private void Require(bool accepted, string message) {
            if (!accepted) throw _tokens.Unsupported(_current.Offset, message);
        }
    }

    private sealed record Condition(bool RequiresDetailRows, Func<ReportScope, CancellationToken, bool?> Evaluate,
        int Depth, PrintFields PrintUsage, ReportExpressionDefinition? Definition = null);

    private static bool? EvaluateComparison(Operand leftOperand, Operand rightOperand, ReportComparisonOperator operation,
        ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        object? left = leftOperand.Value(scope, token);
        return left is null ? null : EvaluateComparison(left, rightOperand, operation, scope, token);
    }

    private static bool? EvaluateComparison(object left, Operand rightOperand, ReportComparisonOperator operation,
        ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        object? right = rightOperand.Value(scope, token);
        scope.SpendWork(left is string text ? Math.Min(text.Length, (right as string)?.Length ?? 0) + 1L : 1);
        if (right is null) return null;
        return Compare(left, right, operation);
    }

    private static int Order(object left, object right) =>
        left is string text ? string.CompareOrdinal(text, (string)right) : ((IComparable)left).CompareTo(right);

    private static bool Compare(object left, object right, ReportComparisonOperator operation) => operation switch {
        ReportComparisonOperator.Equal => Equals(left, right),
        ReportComparisonOperator.NotEqual => !Equals(left, right),
        ReportComparisonOperator.LessThan => Order(left, right) < 0,
        ReportComparisonOperator.LessThanOrEqual => Order(left, right) <= 0,
        ReportComparisonOperator.GreaterThan => Order(left, right) > 0,
        ReportComparisonOperator.GreaterThanOrEqual => Order(left, right) >= 0,
        _ => throw new InvalidOperationException("The compiled Crystal comparison has an unknown operator.")
    };
}
