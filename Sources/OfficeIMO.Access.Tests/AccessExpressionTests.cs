using System.Globalization;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessExpressionTests {
        private static readonly DateTime Clock = new DateTime(2024, 2, 29, 15, 30, 45);
        private static readonly AccessExpressionContext Context = new(CultureInfo.InvariantCulture, Clock);

        [Fact]
        public void TextFunctionsRespectCultureSpacesAndUtf16Boundaries() {
            var context = new AccessExpressionContext(CultureInfo.GetCultureInfo("tr-TR"), Clock,
                new AccessRowValues { ["Title"] = "A\U0001F6B2B" });
            object? Evaluate(string source) => AccessExpression.Parse(source).Evaluate(context);
            Assert.Equal("\u0130", Evaluate("=UCase(\"i\")"));
            Assert.Equal("\ttext\t", Evaluate("=Trim(\" \ttext\t \")"));
            Assert.Equal(4, Evaluate("=Len([Title])"));
            Assert.Equal("\U0001F6B2", Evaluate("=Mid([Title],2,2)"));
            Assert.Equal("B", Evaluate("=Mid([Title],4,100)"));
            Assert.Equal("", Evaluate("=Mid([Title],5)"));
            Assert.Equal("", Evaluate("=Right([Title],0)"));
            Assert.Null(Evaluate("=Left(Null,1)"));
            Assert.Throws<NotSupportedException>(() => Evaluate("=Left([Title],2)"));
            Assert.Throws<NotSupportedException>(() => Evaluate("=Right([Title],2)"));
            Assert.Throws<NotSupportedException>(() => Evaluate("=Mid([Title],0)"));
            Assert.Throws<NotSupportedException>(() => Evaluate("=Left([Title],-1)"));
        }

        [Theory]
        [InlineData("=3/2*5", 7.5d)]
        [InlineData("=True/2", -0.5d)]
        [InlineData(@"=5\2*3", 0)]
        [InlineData(@"=5 Mod 3\2", 0)]
        [InlineData("=1+7 mOd 4", 4)]
        [InlineData("=-5 Mod 3", -2)]
        [InlineData("=5 Mod -3", 2)]
        [InlineData(@"=-5\3", -1)]
        [InlineData(@"=(5/2)\2", 1)]
        [InlineData(@"=(7/2)\2", 2)]
        [InlineData("=-2147483648 Mod -1", 0)]
        [InlineData("=Null/0", null)]
        [InlineData("=Null Mod 0", null)]
        public void DivisionPreservesAccessPrecedenceSignsAndResultTypes(string source, object? expected) {
            Assert.Equal(expected, AccessExpression.Parse(source).Evaluate(Context));
        }

        [Fact]
        public void DivisionRejectsRoundedZeroOverflowAndInvalidOperands() {
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, new AccessRowValues {
                ["Cost"] = 3.5m, ["Half"] = 0.5m, ["Large"] = double.MaxValue
            });
            object? Evaluate(string source) => AccessExpression.Parse(source).Evaluate(context);
            Assert.Equal(7d, Evaluate("=[Cost]/[Half]"));
            Assert.Equal(1, Evaluate("=[Cost] Mod 3"));
            Assert.Throws<DivideByZeroException>(() => Evaluate("=1/0"));
            Assert.Throws<DivideByZeroException>(() => Evaluate(@"=5\[Half]"));
            Assert.Throws<DivideByZeroException>(() => Evaluate("=5 Mod (1/2)"));
            Assert.Throws<OverflowException>(() => Evaluate(@"=-2147483648\-1"));
            Assert.Throws<OverflowException>(() => Evaluate("=[Large]/[Half]"));
            Assert.Throws<OverflowException>(() => Evaluate("=[Large] Mod 2"));
            Assert.Throws<NotSupportedException>(() => Evaluate("=Date()/2"));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=5 Mod3"));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=5%3"));
        }

        [Fact]
        public void FirstAndLastPreserveNullRowsAndNeverExposeOpaqueObjects() {
            AccessExpressionContext Scope(params object?[] values) => new(CultureInfo.InvariantCulture, Clock,
                scope: new AccessAggregateScope(new[] { "Value" }, values.Select(v => new AccessRowValues { ["Value"] = v })));
            var first = AccessExpression.Parse("=First([Value])");
            var last = AccessExpression.Parse("=Last([Value])");
            Assert.Null(first.Evaluate(Scope()));
            Assert.Null(last.Evaluate(Scope()));
            Assert.Null(first.Evaluate(Scope(DBNull.Value, 42)));
            Assert.Null(last.Evaluate(Scope(42, null)));
            Assert.Equal(-1, first.Evaluate(Scope(true, false)));
            Assert.Equal(0, last.Evaluate(Scope(true, false)));
            var opaque = Scope(new byte[] { 1 }, (short)9);
            Assert.Equal(2, AccessExpression.Parse("=Count([Value])").Evaluate(opaque));
            Assert.Throws<NotSupportedException>(() => first.Evaluate(opaque));
            Assert.Equal(9, last.Evaluate(opaque));
        }

        [Fact]
        public void DoubleOverflowDoesNotCorruptIndependentCountsOrExtrema() {
            AccessRowValues Row(object value) => new() { ["Value"] = value };
            AccessExpressionContext Summarize(params AccessRowValues[] rows) =>
                new(CultureInfo.InvariantCulture, Clock, scope: new AccessAggregateScope(new[] { "Value" }, rows));
            var high = Row(double.MaxValue);
            var context = Summarize(high, high);
            Assert.Equal(2, AccessExpression.Parse("=Count([Value])").Evaluate(context));
            Assert.Equal(double.MaxValue, AccessExpression.Parse("=Max([Value])").Evaluate(context));
            var sum = AccessExpression.Parse("=Sum([Value])");
            Assert.Throws<OverflowException>(() => sum.Evaluate(context));
            Assert.Throws<NotSupportedException>(() => sum.Evaluate(Summarize(Row(1.25d), Row(1.25m))));
            Assert.Throws<OverflowException>(() => Summarize(Row(double.NaN)));
            Assert.Throws<OverflowException>(() => new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, Row(double.PositiveInfinity)));
            Assert.Throws<OverflowException>(() => AccessExpression.Parse("=[Value]*2")
                .Evaluate(new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, high)));
        }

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
        [InlineData("=1 + 2 * 3 <= 7", true)]
        [InlineData("=7 >= 8", false)]
        [InlineData("=-5 <> -5", false)]
        [InlineData("=Null <> 1", null)]
        [InlineData("=IIf(3 >= 3, 5, 6)", 5)]
        [InlineData("=IIf(3 <= Null, 5, 6)", 6)]
        [InlineData(@"=(5-2) * -3", -9)]
        [InlineData(@"=10-3-2", 5)]
        [InlineData(@"=Year(Date()) + Month(Now()) + Day(Date())", 2055)]
        [InlineData(@"=Format(Date(), ""yyyy-mm-dd"")", "2024-02-29")]
        [InlineData(@"=Format(DateAdd(""yyyy"",1,Date()),""yyyy-mm-dd"")", "2025-02-28")]
        [InlineData(@"=Format(DateSerial(2024,3,0),""dd.mm.yyyy"")", "29.02.2024")]
        [InlineData(@"=Format(TimeSerial(12,65,75),""hh:nn:ss"")", "13:06:15")]
        [InlineData(@"=Format(DateAdd(""s"",-1,Date()),""yyyy-mm-dd hh:nn:ss"")", "2024-02-28 23:59:59")]
        [InlineData(@"=DateDiff(""h"",DateAdd(""n"",-1,Date()),Date())", 1)]
        [InlineData(@"=DateDiff(""q"",DateSerial(2024,4,1),Date())", -1)]
        [InlineData(@"=DateDiff(""d"",Null,Date())", null)]
        [InlineData(@"=DateAdd(""m"",1,Null)", null)]
        [InlineData(@"=Weekday(DateSerial(2024,1,7))", 1)]
        [InlineData(@"=Weekday(DateSerial(2024,1,7),2)", 7)]
        [InlineData(@"=Weekday(Null)", null)]
        [InlineData(@"=DatePart(""ww"",Null,2,2)", null)]
        [InlineData(@"=DatePart(""ww"",DateSerial(2012,12,31),2,1)", 54)]
        [InlineData(@"=DatePart(""ww"",DateSerial(2012,12,31),2,2)", 1)]
        [InlineData(@"=DatePart(""ww"",DateSerial(2012,12,31),2,3)", 53)]
        [InlineData(@"=DatePart(""ww"",DateSerial(2021,1,1),2,2)", 53)]
        [InlineData(@"=DatePart(""ww"",DateSerial(2021,1,1),2,3)", 52)]
        [InlineData(@"=DatePart(""ww"",DateSerial(9999,12,31),7,2)", 52)]
        [InlineData(@"=DatePart(""y"",DateSerial(2024,12,31))", 366)]
        [InlineData(@"=DatePart(""q"",DateSerial(2024,9,30))", 3)]
        [InlineData(@"=DatePart(""w"",DateSerial(2024,1,7),2)", 7)]
        [InlineData(@"=DateDiff(""ww"",DateSerial(2012,12,31),DateSerial(2013,1,1),2,2)", 0)]
        [InlineData(@"=DateDiff(""w"",DateSerial(2024,1,1),DateSerial(2023,12,26))", 0)]
        [InlineData(@"=DateDiff(""w"",DateSerial(2024,1,8),DateSerial(2023,12,31))", -1)]
        [InlineData(@"=DateDiff(""ww"",DateSerial(2024,1,7),DateSerial(2024,1,8))", 0)]
        [InlineData(@"=DateDiff(""ww"",DateSerial(2024,1,7),DateSerial(2024,1,8),2)", 1)]
        [InlineData(@"=DateDiff(""ww"",DateSerial(2024,1,1),DateSerial(2023,12,31),2)", -1)]
        [InlineData(@"=Day(DateAdd(""w"",1,DateSerial(2024,1,5)))", 6)]
        [InlineData(@"=Day(DateAdd(""ww"",-1,DateSerial(2024,3,7)))", 29)]
        [InlineData(@"=Format(Null,""0.00"")", "")]
        [InlineData(@"=Format(12,""00000"")", "00012")]
        [InlineData(@"=Format(1,""0.00%"")", "100.00%")]
        [InlineData(@"=Hour(Now())*3600+Minute(Now())*60+Second(Now())", 55845)]
        [InlineData("=True < False", true)]
        [InlineData("=True = -1", true)]
        [InlineData("=-(True + False)*5", 5)]
        [InlineData("=- 2 * -True", -2)]
        [InlineData("=-Null", null)]
        [InlineData(@"=True & ""!""", "-1!")]
        [InlineData(@"=""say """"hello""""""", "say \"hello\"")]
        public void ExplicitEvaluationPreservesAccessValues(string source, object? expected) =>
            Assert.Equal(expected, AccessExpression.Parse(source).Evaluate(Context));

        [Fact]
        public void NamedFormatsUseCapturedCultureAndAccessRounding() {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberDecimalSeparator = ",";
            culture.NumberFormat.NumberGroupSeparator = "_";
            culture.NumberFormat.CurrencySymbol = "USD";
            culture.NumberFormat.CurrencyDecimalDigits = 2;
            culture.NumberFormat.CurrencyPositivePattern = 0;
            culture.DateTimeFormat.ShortDatePattern = "dd.MM.yyyy";
            culture.DateTimeFormat.LongTimePattern = "HH:mm:ss";
            var context = new AccessExpressionContext(culture, Clock,
                new AccessRowValues { ["Value"] = 1.125d, ["Small"] = -0.0001m,
                    ["Large"] = 100000000000000.25d, ["Tie"] = 1000000000000000.125d });
            culture.NumberFormat.NumberDecimalSeparator = ".";
            culture.DateTimeFormat.ShortDatePattern = "yyyy-MM-dd";
            object? Display(string input, string mask) =>
                AccessExpression.Parse($@"=Format({input},""{mask}"")").Evaluate(context);
            Assert.Equal("1,13", Display("[Value]", "fiXed"));
            Assert.Equal("-1,13", Display("-[Value]", "Fixed"));
            Assert.Equal("0,00", Display("[Small]", "Fixed"));
            Assert.Equal("USD1.13", Display("[Value]", "Currency"));
            Assert.Equal("USD100,000,000,000,000.25", Display("[Large]", "Currency"));
            Assert.Equal("USD1,000,000,000,000,000.13", Display("[Tie]", "Currency"));
            Assert.Equal("12_345,00", Display("12345", "Standard"));
            Assert.Equal("1234500,00%", Display("12345", "Percent"));
            Assert.Equal("-1,00E-04", Display("[Small]", "Scientific"));
            Assert.Equal("-1,00", Display("True", "Fixed"));
            Assert.Equal("29.02.2024 15:30:45", Display("Now()", "General Date"));
            Assert.Equal("29.02.2024", Display("Date()", "General Date"));
            Assert.Equal("00:00:00", Display("TimeSerial(0,0,0)", "General Date"));
            Assert.Equal("30.12.1899", Display("TimeSerial(0,0,0)", "Short Date"));
            Assert.Equal("15:30", Display("Now()", "Short Time"));
            Assert.Equal("15:30:45", Display("Now()", "Long Time"));
            Assert.Equal("", Display("Null", "Short Date"));
            Assert.Equal("", Display("Null", "Currency"));
            Assert.Throws<NotSupportedException>(() => Display("12345", "Short Date"));
            Assert.Throws<NotSupportedException>(() => Display("Date()", "Fixed"));
        }

        [Fact]
        public void NumericMasksSelectSectionsAfterRoundingAndKeepOptionalDecimalSeparators() {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberDecimalSeparator = ",";
            culture.NumberFormat.NumberGroupSeparator = "_";
            var context = new AccessExpressionContext(culture, Clock, new AccessRowValues {
                ["Negative"] = -0.049m, ["Rate"] = 0.0125m, ["Minimum"] = int.MinValue
            });
            object? Display(string input, string mask) =>
                AccessExpression.Parse($"=Format({input},\"{mask.Replace("\"", "\"\"")}\")").Evaluate(context);
            Assert.Equal("zero", Display("[Negative]", "0.00;(0.0);\"zero\""));
            Assert.Equal("(0,05)", Display("[Negative]", "0.00;(0.00);\"zero\""));
            Assert.Equal("-0,05", Display("[Negative]", "0.00;;\"zero\""));
            Assert.Equal("1,25%", Display("[Rate]", "0.0##%"));
            Assert.Equal("12_345,", Display("12345", "#,##0.###"));
            Assert.Equal("EUR 001,00", Display("1", "\"EUR \"000.00"));
            Assert.Equal("(1)", Display("True", "0;(0)"));
            Assert.Equal("2147483648-", Display("[Minimum]", "0;0-"));
            Assert.Equal("missing", Display("Null", "0;;;\"missing\""));
            Assert.Equal("", Display("0", "0;;\"\""));
            foreach (string invalid in new[] { "0.##0", "0;0;0;0;0", "0.00;[Red]0", "0.00\"bad", "0.0,0", "0.00E+00" }) {
                Assert.Throws<NotSupportedException>(() => Display("Null", invalid));
            }
        }

        [Fact]
        public void CustomDateMasksDistinguishMinutesMonthFormsAndClockPeriods() {
            var culture = new CultureInfo("pl-PL", false);
            culture.DateTimeFormat.DateSeparator = ".";
            culture.DateTimeFormat.TimeSeparator = "-";
            var context = new AccessExpressionContext(culture, Clock);
            object? Display(string input, string mask) =>
                AccessExpression.Parse($"=Format({input},\"{mask.Replace("\"", "\"\"")}\")").Evaluate(context);

            Assert.Equal("29 lutego 2024", Display("Date()", "d mmmm yyyy"));
            Assert.Equal("luty 29, 2024", Display("Date()", "mmmm d, yyyy"));
            Assert.Equal("29.02.2024 15-30-45", Display("Now()", "dd/mm/yyyy hh:mm:ss"));
            Assert.Equal("20240229T153045", Display("Now()", "yyyymmdd\"T\"hhnnss"));
            Assert.Equal("60 1 5 9", Display("Date()", "y q w ww"));
            Assert.Equal("12-00 am", Display("TimeSerial(0,0,0)", "h:nn am/pm"));
            Assert.Equal("12-05 PM", Display("TimeSerial(12,5,0)", "h:mm AM/PM"));
            Assert.Equal("03-30 p", Display("Now()", "hh:nn a/p"));
            Assert.Equal("", Display("Null", "ddd, dd mmm yyyy"));
            foreach (string invalid in new[] { "yyy", "m/d/yyyy z", "h:nn;0", "AM/PM", "hh:nn \"unterminated" })
                Assert.Throws<NotSupportedException>(() => Display("Null", invalid));
            Assert.Throws<NotSupportedException>(() => Display("42", "mmmm"));
        }

        [Fact]
        public void NamedDateFormatsUseStandaloneMonthsAndTwelveHourMediumTime() {
            var culture = new CultureInfo("pl-PL", false);
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            var context = new AccessExpressionContext(culture, Clock);
            object? Display(string input, string mask) =>
                AccessExpression.Parse($@"=Format({input},""{mask}"")").Evaluate(context);
            Assert.Equal("czwartek, 29 luty 2024", Display("Date()", "Long Date"));
            Assert.Equal("04-maj-24", Display("DateSerial(2024,5,4)", "Medium Date"));
            Assert.Equal("03:30 PM", Display("Now()", "Medium Time"));
            Assert.Equal("12:00 AM", Display("Date()", "Medium Time"));
            Assert.Equal("", Display("Null", "Long Date"));
            Assert.Throws<NotSupportedException>(() => Display("1", "Medium Time"));
        }

        [Theory]
        [InlineData("pl-PL", "Tak", "Nie", "Prawda", "Fałsz", "Wł", "Wył")]
        [InlineData("en-US", "Yes", "No", "True", "False", "On", "Off")]
        [InlineData("", "Yes", "No", "True", "False", "On", "Off")]
        public void BooleanFormatsUseTheExplicitCultureAndNonzeroNumericValues(
            string language, string yes, string no, string positive, string negative, string on, string off) {
            var context = new AccessExpressionContext(new CultureInfo(language), Clock,
                new AccessRowValues { ["Small"] = 0.0001m, ["Zero"] = 0d });
            object? Display(string input, string mask) =>
                AccessExpression.Parse($@"=Format({input},""{mask}"")").Evaluate(context);
            Assert.Equal(yes, Display("-2", "yEs/No"));
            Assert.Equal(no, Display("[Zero]", "Yes/No"));
            Assert.Equal(positive, Display("True", "True/False"));
            Assert.Equal(negative, Display("False", "True/False"));
            Assert.Equal(on, Display("[Small]", "On/Off"));
            Assert.Equal(off, Display("0", "On/Off"));
            Assert.Equal("", Display("Null", "On/Off"));
            Assert.Throws<NotSupportedException>(() => Display("Date()", "On/Off"));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse(@"=Format(True,""Yes/No"")")
                .Evaluate(new AccessExpressionContext(new CultureInfo("fr-FR"), Clock)));
        }

        [Fact]
        public void UnsupportedDateCoercionsAndFormatMasksAreRejected() {
            foreach (var input in new[] { "=DateSerial(24,1,1)", "=TimeSerial(-1,0,0)",
                @"=DateAdd(""week"",1,Date())", "=Weekday(Date(),0)", "=Weekday(Date(),8)",
                @"=DatePart(""ww"",Date(),2,0)", @"=DatePart(""ww"",Date(),2,4)", @"=DatePart(""q"",1)",
                @"=DateDiff(""ww"",Date(),Date(),1,4)", @"=DateDiff(""ww"",Date(),Date(),Null)", @"=DateDiff(""m"",1,Date())", @"=Format(Date(),""Custom Date"")" })
                Assert.Throws<NotSupportedException>(() => AccessExpression.Parse(input).Evaluate(Context));
            Assert.Throws<OverflowException>(() => AccessExpression.Parse(@"=DateDiff(""s"",DateSerial(1900,1,1),Date())").Evaluate(Context));
        }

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
            foreach (var invalid in new[] { "=1 < > 2", "=1==2", "=1 !=", "=1>=", "=1=>2", "=1<==2" })
                Assert.Throws<FormatException>(() => AccessExpression.Parse(invalid));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=\"1\" + 1").Evaluate(context));
            Assert.Throws<OverflowException>(() => AccessExpression.Parse("=2147483647+1").Evaluate(context));
            Assert.Equal(Clock, AccessExpression.Parse("=Now()").Evaluate(context));
            Assert.Equal(Clock.Date, AccessExpression.Parse("=Date()").Evaluate(context));
        }

        [Theory]
        [InlineData(1, 1)]
        [InlineData(3, 1)]
        [InlineData(5, 3)]
        [InlineData(-5, -3)]
        [InlineData(11237, 5618)]
        [InlineData(-11237, -5618)]
        public void CurrencyAverageMatchesDaoNearHalfUnits(int total, int expected) {
            var rows = new[] {
                new AccessRowValues { ["Price"] = total / 10000m },
                new AccessRowValues { ["Price"] = 0m },
                new AccessRowValues { ["Price"] = null }
            };
            var scope = new AccessAggregateScope(new[] { "Price" }, rows);
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: scope);
            Assert.Equal(expected / 10000m, Assert.IsType<decimal>(AccessExpression.Parse("=Avg([Price])").Evaluate(context)));
        }

        [Fact]
        public void CurrencyProductsAndAggregatesKeepFourPlacesAndEnforceSignedLimits() {
            const decimal maximum = 922337203685477.5807m;
            var fields = new AccessRowValues {
                ["Price"] = 0.0005m, ["Factor"] = 0.5m, ["Limit"] = maximum, ["Below"] = maximum - 0.0001m
            };
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, fields);
            Assert.Equal(0.0002m, AccessExpression.Parse("=[Price]*[Factor]").Evaluate(context));
            Assert.Equal(true, AccessExpression.Parse("=[Limit]>[Below]").Evaluate(context));
            Assert.Throws<OverflowException>(() => AccessExpression.Parse("=[Limit]+[Price]").Evaluate(context));
            Assert.Throws<OverflowException>(() => new AccessExpressionContext(CultureInfo.InvariantCulture, Clock,
                new AccessRowValues { ["Price"] = 0.00001m }));
            var total = AccessExpression.Parse("=Sum([Units]*[Price])");
            var rows = new[] {
                new AccessRowValues { ["Units"] = 3, ["Price"] = 1.1234m },
                new AccessRowValues { ["Units"] = null, ["Price"] = 2m },
                new AccessRowValues { ["Units"] = -2, ["Price"] = 1.0001m }
            };
            var scope = AccessAggregateScope.ForExpressions(new[] { total }, rows);
            var group = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: scope);
            Assert.Equal(1.37m, Assert.IsType<decimal>(total.Evaluate(group)));
            Assert.Equal("1.3700", AccessExpression.Parse("=Format(Sum([Units]*[Price]), \"0.0000\")").Evaluate(group));
            var tooMuch = new AccessAggregateScope(new[] { "Limit" }, new[] { fields, fields });
            var overflow = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: tooMuch);
            Assert.Throws<OverflowException>(() => AccessExpression.Parse("=Sum([Limit])").Evaluate(overflow));
            Assert.Equal(maximum, AccessExpression.Parse("=Max([Limit])").Evaluate(overflow));
        }

        [Fact]
        public void SignedBooleanArithmeticPreservesNullAndChecksNegation() {
            var scope = new AccessAggregateScope(new[] { "Ready" }, new[] {
                new AccessRowValues { ["Ready"] = true }, new AccessRowValues { ["Ready"] = null }
            });
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: scope);
            Assert.Equal(1d, AccessExpression.Parse("=-Sum([Ready])").Evaluate(context));
            Assert.Equal(-1d, AccessExpression.Parse("=Avg([Ready])").Evaluate(context));
            Assert.Equal(-1, AccessExpression.Parse("=Max([Ready])").Evaluate(context));
            Assert.Throws<OverflowException>(() => AccessExpression.Parse("=-(-2147483648)").Evaluate(context));
            Assert.Throws<NotSupportedException>(() => AccessExpression.Parse("=" + new string('-', 33) + "True"));
        }

        [Fact]
        public void TextComparisonsUseGeneralLegacyWeightsIndependentOfDisplayCulture() {
            var values = new AccessRowValues { ["Code"] = "i ", ["Other"] = "I", ["Unknown"] = null };
            var input = new AccessExpressionContext(new CultureInfo("tr-TR"), Clock, values);
            object? Read(string source) => AccessExpression.Parse(source).Evaluate(input);
            Assert.Equal(true, Read("=([Code])=([Other])"));
            Assert.Equal(false, Read("=\"I\"<>[Code]"));
            Assert.Equal(true, Read("=\"_\"<\"0\""));
            Assert.Equal(true, Read("=[Code]>\"1\""));
            Assert.Null(Read("=[Code]<=[Unknown]"));
            Assert.Throws<NotSupportedException>(() => Read("=[Code]=\"Ł\""));
            Assert.Throws<NotSupportedException>(() => Read("=[Code]=1"));
            Assert.Throws<NotSupportedException>(() => Read("=Trim([Code])=\"i\""));
        }

        [Fact]
        public void DateComparisonsRespectTheEpochAndDoNotCoerceStringsOrNumbers() {
            var day = new DateTime(1899, 12, 29);
            var values = new AccessRowValues { ["Earlier"] = day, ["Later"] = day.AddTicks(1), ["Missing"] = null };
            var input = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, values);
            object? Read(string source) => AccessExpression.Parse(source).Evaluate(input);
            Assert.Equal(true, Read("=[Earlier]>[Later]"));
            Assert.Equal(true, Read("=[Later]<DateSerial(1899,12,30)"));
            Assert.Equal(true, Read("=TimeValue([Earlier])<TimeValue([Later])"));
            Assert.Equal(true, Read("=DateValue([Earlier])=DateValue([Later])"));
            Assert.Equal(false, Read("=Date()>Now()"));
            Assert.Null(Read("=DateValue([Missing])"));
            Assert.Null(Read("=TimeValue([Missing])<=Now()"));
            Assert.Throws<NotSupportedException>(() => Read("=Date()=0"));
            Assert.Throws<NotSupportedException>(() => Read("=DateValue(\"01/02/2024\")"));
        }

        [Fact]
        public void StatisticsDistinguishSamplesFromPopulationsAndSkipNulls() {
            object? Statistic(string function, params object?[] values) {
                var rows = values.Select(value => new AccessRowValues { ["X"] = value });
                var scope = new AccessAggregateScope(new[] { "X" }, rows);
                return AccessExpression.Parse($"={function}([X])").Evaluate(
                    new AccessExpressionContext(CultureInfo.InvariantCulture, DateTime.MinValue, scope: scope));
            }

            foreach (string function in new[] { "Var", "VarP", "StDev", "StDevP" }) {
                Assert.Null(Statistic(function));
                Assert.Null(Statistic(function, null, DBNull.Value));
                Assert.Throws<NotSupportedException>(() => Statistic(function, "1", "2"));
                Assert.Throws<NotSupportedException>(() => Statistic(function, 1, 2d));
            }
            Assert.Null(Statistic("Var", 7, null));
            Assert.Null(Statistic("StDev", null, 7));
            Assert.Equal(0d, Statistic("VarP", 7));
            Assert.Equal(0d, Statistic("StDevP", 7));
            Assert.Equal(24.5d, Statistic("Var", 5, null, -2));
            Assert.Equal(12.25d, Statistic("VarP", 5, DBNull.Value, -2));
            Assert.Equal(Math.Sqrt(24.5d), Statistic("StDev", 5, -2));
            Assert.Equal(3.5d, Statistic("stdevp", 5, -2));
            Assert.Equal(0.63065d, Statistic("Var", 1.1234m, 0.0003m));
            Assert.Equal(0.25d, Statistic("VarP", true, false));
            Assert.Equal(0d, Statistic("Var", 1000000005, 999999998, 1000000008));
        }

        [Fact]
        public void TextExtremaKeepFirstTiesAndRejectUnqualifiedOrderingOnly() {
            object? Evaluate(string function, params string?[] values) {
                var rows = values.Select(value => new AccessRowValues { ["X"] = value });
                var scope = new AccessAggregateScope(new[] { "X" }, rows);
                var context = new AccessExpressionContext(CultureInfo.InvariantCulture, DateTime.MinValue, scope: scope);
                return AccessExpression.Parse($"={function}([X])").Evaluate(context);
            }
            Assert.Equal("i ", Evaluate("Min", null, "i ", "I", "J"));
            Assert.Equal("i ", Evaluate("Max", "i ", "I", "_", null));
            Assert.Null(Evaluate("Max", null, null));
            Assert.Throws<NotSupportedException>(() => Evaluate("Min", "A", "Ł"));
            Assert.Equal(2, Evaluate("Count", "A", "Ł"));
            Assert.Equal("Ł", Evaluate("Last", "A", "Ł"));
            Assert.Equal(2, Evaluate("Count", "", " "));
            Assert.Equal(" ", Evaluate("Min", "", " "));
            Assert.Null(Evaluate("Max", "", null));
            Assert.Null(Evaluate("First", "", "x"));
            Assert.Null(Evaluate("Last", "x", ""));
        }

        [Fact]
        public void OverflowInStatisticalMomentsDoesNotInvalidateOtherSummaries() {
            foreach (object value in new object[] { 1e200d, 100000000m }) {
                var row = new AccessRowValues { ["X"] = value };
                var scope = new AccessAggregateScope(new[] { "X" }, new[] { row, row });
                var context = new AccessExpressionContext(CultureInfo.InvariantCulture, DateTime.MinValue, scope: scope);
                Assert.Throws<OverflowException>(() => AccessExpression.Parse("=Var([X])").Evaluate(context));
                Assert.Equal(value, AccessExpression.Parse("=Min([X])").Evaluate(context));
                Assert.Equal(2, AccessExpression.Parse("=Count([X])").Evaluate(context));
            }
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
            Assert.True((bool)AccessExpression.Parse("=Avg([Units])<=2").Evaluate(context)!);
            Assert.False((bool)AccessExpression.Parse("=Sum([Units])<>3").Evaluate(context)!);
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
        public void CalculatedAggregatesShareOnePassAndKeepRowAndGroupInputsSeparate() {
            var total = AccessExpression.Parse("=Sum([Units]*[Price])");
            var count = AccessExpression.Parse("=Count([units]*[price])");
            var mixed = AccessExpression.Parse("=[Units]+Max(([Units]+2)*[Price])-Min([Price]-[Units])");
            var average = AccessExpression.Parse("=Avg([Units]*[Price])");
            int passes = 0;
            IEnumerable<AccessRowValues> Rows() {
                passes++;
                var row = new AccessRowValues { ["Units"] = 2, ["Price"] = 3 };
                yield return row;
                row["Units"] = -1;
                row["Price"] = 5;
                yield return row;
                row["Price"] = null;
                yield return row;
            }
            var scope = AccessAggregateScope.ForExpressions(new[] { total, count, mixed, average }, Rows());
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock,
                fields: new AccessRowValues { ["Units"] = 10 }, scope: scope);
            Assert.Equal(1d, total.Evaluate(context));
            Assert.Equal(2, count.Evaluate(context));
            Assert.Equal(21, mixed.Evaluate(context));
            Assert.Equal(0.5d, average.Evaluate(context));
            Assert.Equal(1, passes);
            Assert.Equal(3, scope.RowCount);
            var empty = AccessAggregateScope.ForExpressions(new[] { total, count }, Array.Empty<AccessRowValues>());
            var emptyContext = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: empty);
            Assert.Null(total.Evaluate(emptyContext));
            Assert.Equal(0, count.Evaluate(emptyContext));
        }

        [Fact]
        public void NumericFunctionsPreserveCurrencyAndDistinguishFloorFromTruncation() {
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, new AccessRowValues {
                ["Cost"] = -2.125m, ["Reading"] = -1.75f, ["Flag"] = true, ["Missing"] = null,
                ["Low"] = int.MinValue, ["Title"] = "2", ["Limit"] = -922337203685477.5808m
            });
            object? Evaluate(string source) => AccessExpression.Parse(source).Evaluate(context);
            Assert.Equal(2.125d, Evaluate("=Abs([Cost])"));
            Assert.Equal(2147483648d, Evaluate("=Abs([Low])"));
            Assert.Equal(-2m, Evaluate("=Fix([Cost])"));
            Assert.Equal(-3m, Evaluate("=Int([Cost])"));
            Assert.Equal(-1d, Evaluate("=Fix([Reading])"));
            Assert.Equal(-2d, Evaluate("=Int([Reading])"));
            Assert.Equal(-1, Evaluate("=Sgn([Flag])"));
            Assert.Equal(0, Evaluate("=Sgn(0)"));
            Assert.Null(Evaluate("=Sgn(Abs(Int(Fix([Missing]))))"));
            Assert.Throws<OverflowException>(() => Evaluate("=Int([Limit])"));
            Assert.Throws<NotSupportedException>(() => Evaluate("=Abs([Title])"));
        }

        [Fact]
        public void AggregateProjectionsSkipNullsAndCancelOppositeSignsToPositiveZero() {
            var rows = new[] { new AccessRowValues { ["N"] = -2 }, new AccessRowValues { ["N"] = null },
                new AccessRowValues { ["N"] = 8 } };
            var expressions = new[] { "=Sum(Sgn([N]-5))", "=Avg(Sgn([N]-5))", "=Sum(Abs(Int([N]/3)))", "=Count(Fix([N]))" }
                .Select(s => AccessExpression.Parse(s)).ToArray();
            var scope = AccessAggregateScope.ForExpressions(expressions, rows);
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: scope);
            foreach (var expression in expressions.Take(2))
                Assert.Equal(0L, BitConverter.DoubleToInt64Bits(Assert.IsType<double>(expression.Evaluate(context))));
            Assert.Equal(3d, expressions[2].Evaluate(context));
            Assert.Equal(2, expressions[3].Evaluate(context));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=Sum(Abs(First([N])))"));
            Assert.Throws<FormatException>(() => AccessExpression.Parse("=Sum(Sgn(HostCall()))"));
        }

        [Fact]
        public void AggregateCasingUsesTheCultureAtCollectionTime() {
            var expressions = new[] { "=First(UCase(Trim([Title])))", "=Last(LCase(Left([Title],1)))",
                "=Sum(Len(UCase([Title])))", "=Count(LCase([Title]))" }.Select(s => AccessExpression.Parse(s)).ToArray();
            var rows = new[] { new AccessRowValues { ["Title"] = " izmir " }, new AccessRowValues { ["Title"] = null },
                new AccessRowValues { ["Title"] = "I" } };
            var turkish = CultureInfo.GetCultureInfo("tr-TR");
            var context = new AccessExpressionContext(CultureInfo.InvariantCulture, Clock,
                scope: AccessAggregateScope.ForExpressions(expressions, rows, turkish));
            Assert.Equal("İZMİR", expressions[0].Evaluate(context));
            Assert.Equal("ı", expressions[1].Evaluate(context));
            Assert.Equal(8d, expressions[2].Evaluate(context));
            Assert.Equal(2, expressions[3].Evaluate(context));
            var invariant = new AccessExpressionContext(turkish, Clock, scope: AccessAggregateScope.ForExpressions(expressions, rows));
            Assert.Equal("IZMIR", expressions[0].Evaluate(invariant));
            Assert.Equal("i", expressions[1].Evaluate(invariant));
        }

        [Fact]
        public void CalculatedAggregatesFailOnMissingOrUnsafeInputs() {
            foreach (var invalid in new[] { "=Sum(Len(UCase([Title],1)))", "=Sum(Len(HostCall()))", "=Sum(Len(First([Title])))",
                "=Sum(Left([Title],1))", "=Min(Mid([Title],0))", "=Last(Right([Title],-1))",
                "=Count(Left([Title],[Width]))", "=Max(Mid([Title],1,2147483648))", "=Avg(Trim([Title]))",
                "=Sum(DateDiff([Interval],[A],[B]))", "=Max(DatePart(\"invalid\",[A]))", "=Avg(Weekday([A],0))",
                "=Sum(DateDiff(\"d\",[A],Now()))", "=Max(DatePart(\"ww\",[A],2,4))", "=Min(Weekday([A],[Rule]))",
                "=Sum(Year(Now()))", "=Sum(Year(First([RecordedAt])))", "=Sum(Day([RecordedAt]+1))" })
                Assert.Throws<FormatException>(() => AccessExpression.Parse(invalid));
            var expression = AccessExpression.Parse("=Sum([Units]*2)");
            var inputs = new[] { expression };
            var row = new AccessRowValues();
            Assert.Throws<KeyNotFoundException>(() => AccessAggregateScope.ForExpressions(inputs, new[] { row }));
            row["Units"] = int.MaxValue;
            Assert.Throws<OverflowException>(() => AccessAggregateScope.ForExpressions(inputs, new[] { row }));
            row["Units"] = "5";
            Assert.Throws<NotSupportedException>(() => AccessAggregateScope.ForExpressions(inputs, new[] { row }));
            var plain = new AccessAggregateScope(new[] { "Units" }, new[] { row });
            Assert.Throws<KeyNotFoundException>(() => expression.Evaluate(new AccessExpressionContext(CultureInfo.InvariantCulture, Clock, scope: plain)));
            Assert.Throws<OperationCanceledException>(() => AccessAggregateScope.ForExpressions(inputs, new[] { row }, cancellationToken: new System.Threading.CancellationToken(true)));
            foreach (string source in new[] { "=Sum([Units]+Avg([Price]))", "=Max(Now())", "=Count([Units]>0)", "=Min(HostCall())" })
                Assert.Throws<FormatException>(() => AccessExpression.Parse(source));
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
