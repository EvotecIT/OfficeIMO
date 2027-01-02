namespace OfficeIMO.Reporting.Model;

/// <summary>Producer-independent operations whose bound meaning is available without evaluating a report.</summary>
internal abstract record ReportExpressionDefinition {
    internal sealed record Literal(string Text) : ReportExpressionDefinition;
    internal sealed record Field(string Name) : ReportExpressionDefinition;
    internal sealed record FormulaField(string Name, bool CalendarDay = false) : ReportExpressionDefinition;
    internal sealed record FormulaNumberField(string Name) : ReportExpressionDefinition;
    internal sealed record RequiredNumberField(string Name, bool IntegerOnly) : ReportExpressionDefinition;
    internal sealed record DateParameter(string Name) : ReportExpressionDefinition;
    internal sealed record NumberParameter(string Name) : ReportExpressionDefinition;
    internal sealed record TextParameter(string Name) : ReportExpressionDefinition;
    internal sealed record CurrentNumber : ReportExpressionDefinition;
    internal sealed record CurrentCurrency : ReportExpressionDefinition;
    internal sealed record CurrencyLiteral(decimal Value) : ReportExpressionDefinition;
    internal sealed record CurrentText : ReportExpressionDefinition;
    internal sealed record CalendarDate(DateTime Value) : ReportExpressionDefinition;
    internal sealed record CurrentDate : ReportExpressionDefinition;
    internal sealed record MonthText(ReportExpressionDefinition Input) : ReportExpressionDefinition {
        internal const string Format = "MMMM yyyy";
    }
    internal sealed record IntegerLiteral(int Value) : ReportExpressionDefinition;
    internal sealed record NumberLiteral(double Value) : ReportExpressionDefinition;
    internal sealed record BooleanLiteral(bool Value) : ReportExpressionDefinition;
    internal sealed record Comparison(ReportExpressionDefinition Left, ReportExpressionDefinition Right,
        ReportComparisonOperator Operator, ReportComparisonKind Kind) : ReportExpressionDefinition;
    internal sealed record LogicalCondition(IReadOnlyList<ReportExpressionDefinition> Terms, bool StopOn)
        : ReportExpressionDefinition;
    internal sealed record LogicalNegation(ReportExpressionDefinition Operand) : ReportExpressionDefinition;
    internal sealed record IsNull(ReportExpressionDefinition Operand) : ReportExpressionDefinition;
    internal sealed record TextPattern(ReportExpressionDefinition Input, ReportExpressionDefinition Pattern) : ReportExpressionDefinition;
    internal sealed record ConditionalNumber(ReportExpressionDefinition Test, ReportExpressionDefinition WhenTrue,
        ReportExpressionDefinition WhenFalse, bool EvaluateBoth = false) : ReportExpressionDefinition;
    internal sealed record ConditionalBoolean(ReportExpressionDefinition Test, ReportExpressionDefinition WhenTrue,
        ReportExpressionDefinition WhenFalse, bool EvaluateBoth = false) : ReportExpressionDefinition;
    internal sealed record NumberArithmetic(IReadOnlyList<(ReportExpressionDefinition Value, bool Subtract)> Terms)
        : ReportExpressionDefinition;
    internal sealed record NumberProduct(IReadOnlyList<(ReportExpressionDefinition Value, bool Divide)> Factors)
        : ReportExpressionDefinition;
    internal sealed record DateDayDifference(ReportExpressionDefinition Left, ReportExpressionDefinition Right) : ReportExpressionDefinition;
    internal sealed record NumberFunction(ReportNumberFunction Function, ReportExpressionDefinition Input) : ReportExpressionDefinition;
    internal sealed record DefaultNumberText(ReportExpressionDefinition Input, int DecimalPlaces = 2) : ReportExpressionDefinition;
    internal sealed record IntegerNumberText(ReportExpressionDefinition Input) : ReportExpressionDefinition;
    internal sealed record ConditionalText(ReportExpressionDefinition Test, ReportExpressionDefinition WhenTrue,
        ReportExpressionDefinition WhenFalse, bool EvaluateBoth = false) : ReportExpressionDefinition;
    internal sealed record TextConcatenation(IReadOnlyList<ReportExpressionDefinition> Terms) : ReportExpressionDefinition;
    internal sealed record TextSwitch(IReadOnlyList<(ReportExpressionDefinition Test, ReportExpressionDefinition Value)> Cases,
        ReportExpressionDefinition Fallback) : ReportExpressionDefinition;
    internal sealed record NumberSwitch(IReadOnlyList<(ReportExpressionDefinition Test, ReportExpressionDefinition Value)> Cases,
        ReportExpressionDefinition Fallback) : ReportExpressionDefinition;
    internal sealed record SelectCase(ReportExpressionDefinition Selector, ReportComparisonKind Kind,
        IReadOnlyList<SelectArm> Cases, ReportExpressionDefinition Fallback, ReportComparisonKind ResultKind)
        : ReportExpressionDefinition;
    internal sealed record SelectArm(IReadOnlyList<SelectMatch> Matches, ReportExpressionDefinition Value);
    internal sealed record SelectMatch(ReportExpressionDefinition Value, ReportComparisonOperator Operator,
        ReportExpressionDefinition? UpperBound);
    // Bind scalar assignments once, in source order. The same slot may be
    // assigned repeatedly. A null initializer stops the entire expression.
    internal sealed record LocalNumber(int Slot) : ReportExpressionDefinition;
    internal sealed record NumberBindings(IReadOnlyList<(int Slot, ReportExpressionDefinition Value)> Assignments,
        ReportExpressionDefinition Body) : ReportExpressionDefinition;
    internal sealed record ConditionalColor(ReportExpressionDefinition Condition, int? TrueRgb, int? FalseRgb) : ReportExpressionDefinition;
    internal sealed record ColorLiteral(int? Rgb) : ReportExpressionDefinition;
    internal sealed record RecordNumberColor(int Divisor, int Remainder, bool Negate, int? TrueRgb, int? FalseRgb)
        : ReportExpressionDefinition;
    internal sealed record NonNegativeIntegerField(string Name) : ReportExpressionDefinition;
    internal sealed record Sum(string FieldName, bool InGroup) : ReportExpressionDefinition;
    internal sealed record RecordAggregate(ReportSummaryOperation Operation, ReportExpressionDefinition Input,
        bool InGroup, bool IsCalculated, bool SumIntegerAsNumber = false)
        : ReportExpressionDefinition;
    internal sealed record GroupPercentageOfReport(string FieldName) : ReportExpressionDefinition;
    internal sealed record CalculatedSum(string Dataset, ReportExpressionDefinition Input) : ReportExpressionDefinition;
    internal sealed record ScaledNumber(string FieldName, double Multiplier, double Divisor) : ReportExpressionDefinition;
    internal sealed record CharacterCount(string FieldName, char Character, int MaximumInputCodeUnits) : ReportExpressionDefinition;
    internal sealed record GroupKey : ReportExpressionDefinition;
    internal sealed record NumericGroupKey : ReportExpressionDefinition;
    internal sealed record PageNumber(bool IncludeTotal) : ReportExpressionDefinition;
    internal sealed record PageCounter(bool Total) : ReportExpressionDefinition;
    internal sealed record PrintDate(bool AsText) : ReportExpressionDefinition;
    internal sealed record DataRefresh(bool AsTime) : ReportExpressionDefinition;
    internal sealed record FirstRecord : ReportExpressionDefinition;
    internal sealed record DetailRecordNumber : ReportExpressionDefinition;
}

internal enum ReportComparisonOperator { Equal, NotEqual, LessThan, LessThanOrEqual, GreaterThan, GreaterThanOrEqual }
internal enum ReportComparisonKind { Date, OrdinalText, Number, Boolean, Decimal }
internal enum ReportNumberFunction { Absolute, Truncate, Negate }
