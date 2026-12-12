using System.Globalization;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessExpressionTests {
        private static readonly DateTime Clock = new DateTime(2024, 2, 29, 15, 30, 45);
        private static readonly AccessExpressionContext Context = new(CultureInfo.InvariantCulture, Clock);

        [Fact]
        public void ReusableControlExpressionReadsOnlyCapturedFieldsParametersAndCulture() {
            const string source = @"=IIf([Units] > [Limit], Trim([Item Name]) & "" : "" & Format([Units] * 2, ""0.00""), ""OK"")";
            var expression = AccessExpression.Parse(source);
            var fields = new AccessRowValues { ["units"] = (short)4, ["Item Name"] = "  Łódź " };
            var parameters = new AccessRowValues { ["Limit"] = 3 };
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberDecimalSeparator = ",";
            var context = new AccessExpressionContext(culture, Clock, fields, parameters);
            fields["Units"] = 1;
            culture.NumberFormat.NumberDecimalSeparator = ".";
            Assert.Equal(source, expression.Source);
            Assert.Equal("Łódź : 8,00", expression.Evaluate(context));
            Assert.Equal("OK", expression.Evaluate(new AccessExpressionContext(culture, Clock, fields, parameters)));
            parameters["UNITS"] = 5;
            Assert.Throws<ArgumentException>(() => new AccessExpressionContext(culture, Clock, fields, parameters));
        }

        [Theory]
        [InlineData(@"=Null & Null", null)]
        [InlineData(@"=Null & ""x""", "x")]
        [InlineData(@"=Null + 2", null)]
        [InlineData(@"=Len(Null)", null)]
        [InlineData(@"=IIf(Null, 1, 2)", 2)]
        [InlineData(@"=IIf(IsNull(Null), 1, 2)", 1)]
        [InlineData(@"=1 + 2 * 3", 7)]
        [InlineData(@"=(5-2) * -3", -9)]
        [InlineData(@"=10-3-2", 5)]
        [InlineData(@"=Year(Date()) + Month(Now()) + Day(Date())", 2055)]
        [InlineData(@"=Format(Date(), ""yyyy-mm-dd"")", "2024-02-29")]
        [InlineData(@"=True & ""!""", "-1!")]
        [InlineData(@"=""say """"hello""""""", "say \"hello\"")]
        public void ExplicitEvaluationPreservesAccessValues(string source, object? expected) =>
            Assert.Equal(expected, AccessExpression.Parse(source).Evaluate(Context));

        [Fact]
        public void MissingFieldsAreDistinctFromNullAndBothConditionalBranchesAreChecked() {
            var values = new AccessRowValues { ["MissingValue"] = DBNull.Value };
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, values);
            Assert.Null(AccessExpression.Parse("=[MissingValue]").Evaluate(context));
            Assert.Throws<KeyNotFoundException>(() => AccessExpression.Parse("=IIf(True,1,[Unknown])").Evaluate(context));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=IIf(False,UserFunction(),1)"));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=DLookup(1,2)"));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=[Forms]![Customers]![Id]"));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=1; SELECT 2"));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=\"1\" + 1").Evaluate(context));
            Assert.Throws<OverflowException>(() => AccessExpression.Parse("=2147483647+1").Evaluate(context));
            Assert.Equal(Clock, AccessExpression.Parse("=Now()").Evaluate(context));
            Assert.Equal(Clock.Date, AccessExpression.Parse("=Date()").Evaluate(context));
        }

        [Fact]
        public void GroupAndReportScopesAreExplicitSnapshotsWithTypedSummaries() {
            var a = new AccessRowValues { ["Units"] = (short)5 };
            var b = new AccessRowValues { ["Units"] = -2 };
            var c = new AccessRowValues { ["Units"] = DBNull.Value };
            var group = new AccessAggregateScope(new[] { "Units" }, new[] { a, b, c });
            var report = new AccessAggregateScope(new[] { "Units" }, new[] { a, b, c, a });
            a["Units"] = 100;
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, a, scope: group);
            var total = AccessExpression.Parse("=Sum([units])");
            Assert.Equal(3d, Assert.IsType<double>(total.Evaluate(context)));
            Assert.Equal(8d, total.Evaluate(new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: report)));
            Assert.Equal(3, AccessExpression.Parse("=Count(*)").Evaluate(context));
            Assert.Equal(2, AccessExpression.Parse("=Count([Units])").Evaluate(context));
            Assert.Equal(-2, AccessExpression.Parse("=Min([Units])").Evaluate(context));
            Assert.Equal(5, AccessExpression.Parse("=Max([Units])").Evaluate(context));
            Assert.Equal(1.5d, AccessExpression.Parse("=Avg([Units])").Evaluate(context));
            Assert.Equal(103d, AccessExpression.Parse("=[Units]+Sum([Units])").Evaluate(context));
            Assert.Equal("1.50", AccessExpression.Parse("=Format(Avg([Units]), \"0.00\")").Evaluate(context));
            Assert.True((bool)AccessExpression.Parse("=Sum([Units])>Count([Units])").Evaluate(context)!);
            Assert.Throws<InvalidOperationException>(() => total.Evaluate(Context));
        }

        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        public void NullAndEmptyScopesReturnZeroCountsAndNullNumericResults(int count) {
            var rows = Enumerable.Repeat(new AccessRowValues { ["Units"] = null }, count);
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock,
                scope: new AccessAggregateScope(new[] { "Units" }, rows));
            Assert.Equal(count, AccessExpression.Parse("=Count(*)").Evaluate(context));
            Assert.Equal(0, AccessExpression.Parse("=Count([Units])").Evaluate(context));
            foreach (string function in new[] { "Sum", "Avg", "Min", "Max" })
                Assert.Null(AccessExpression.Parse($"={function}([Units])").Evaluate(context));
            Assert.Throws<KeyNotFoundException>(() => AccessExpression.Parse("=Sum([Unknown])").Evaluate(context));
        }

        [Fact]
        public void AggregateScopesRejectMissingFieldsAmbiguousInputsAndUnsupportedCalls() {
            var fields = new[] { "Units" };
            Assert.Throws<KeyNotFoundException>(() => new AccessAggregateScope(fields, new[] { new AccessRowValues() }));
            var rows = new[] { new AccessRowValues { ["Units"] = "One" } };
            var scope = new AccessAggregateScope(fields, rows);
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: scope);
            Assert.Equal(1, AccessExpression.Parse("=Count([Units])").Evaluate(context));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=Sum([Units])").Evaluate(context));
            Assert.Throws<ArgumentException>(() => new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, parameters: rows[0], scope: scope));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=Sum(Count(*))"));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=Sum(*)"));
            Assert.Throws<OperationCanceledException>(() => new AccessAggregateScope(fields, rows, new System.Threading.CancellationToken(true)));
        }

        [Fact]
        public void ExpressionLimitsApplyBeforeUnboundedExpansion() {
            Assert.Throws<ArgumentException>(() => AccessExpression.Parse("=" + new string('1', 4096)));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=" + new string('(', 33) + "0" + new string(')', 33)));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=" + string.Join("+", Enumerable.Repeat("1", 129))));
            var values = new AccessRowValues { ["Text"] = new string('x', 32768) };
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, values);
            Assert.Throws<InvalidOperationException>(() => AccessExpression.Parse("=[Text] & [Text]").Evaluate(context));
        }
    }
}
