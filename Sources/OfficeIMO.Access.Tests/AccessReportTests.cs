using System.Globalization;
using System.Threading;
using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessReportTests {
        private static readonly CultureInfo Culture = CultureInfo.InvariantCulture;
        private static readonly DateTime Clock = new(2025, 1, 23);

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void StoredReportLayoutIgnoresCancelAndRequiresMatchingBindings(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Stock").Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var listing = app.Reports.Add("Listing", new AccessDesign("Items", 2400, 480)
                .TextBox("Quantity", app.Tables["Stock"].Columns["Units"], 0, 0, 1800, 360));
            listing.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\nCancel = True\r\nEnd Sub\r\n");
            listing.BindProcedure(AccessEventKind.Open);
            var cover = app.Reports.Add("Cover", new AccessDesign("Title", 2400, 480)
                .Label("TitleText", "Inventory", 0, 0, 1800, 360));
            cover.BindMacro(AccessEventKind.Open, app.Macros.Add("Notice", AccessMacroAction.MessageBox("Private argument")));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var bound = copy.Reports["Listing"];
            var unbound = copy.Reports["Cover"];
            var paper = new AccessReportPageSettings(12000, 15000, 200, 100, 200, 100);
            Assert.Throws<NotSupportedException>(() => bound.PrepareReport());
            Assert.Throws<NotSupportedException>(() => unbound.CreateUnboundReportPage(paper));
            Assert.Throws<ArgumentOutOfRangeException>(() => bound.PrepareReport((AccessPreviewMode)99));
            Assert.Throws<OperationCanceledException>(() => bound.PrepareReport(AccessPreviewMode.StoredLayout, new CancellationToken(true)));
            var plan = bound.PrepareReport(AccessPreviewMode.StoredLayout);
            var rows = new[] { new AccessRowValues { ["Units"] = 7 }, new AccessRowValues { ["Units"] = 12 } };
            var page = Assert.Single(plan.Paginate("Stock", rows, Culture, Clock, paper));
            Assert.Equal(new object[] { 7, 12 }, page.Sections.Select(s => s.Content.Values["Quantity"]));
            var title = unbound.CreateUnboundReportPage(paper, AccessPreviewMode.StoredLayout);
            Assert.Equal("Inventory", Assert.Single(title.Sections).Content.Values["TitleText"]);
            Assert.False(copy.IsModified);
            using (copy.BeginUpdate()) {
                unbound.SetEventBinding(AccessEventKind.Open, "Missing");
                Assert.Throws<NotSupportedException>(() => unbound.CreateUnboundReportPage(paper, AccessPreviewMode.StoredLayout));
            }
            Assert.False(copy.IsModified);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void PageExpressionsFollowPhysicalSheetsWithoutReadingTheInputTwice(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Stock").Columns.Add("Units", AccessDataType.Int32);
            model.Tables.Add("Conflict").Columns.Add("Page", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var field = app.Tables["Stock"].Columns["Units"];
            var number = AccessExpression.Parse("=[Page]");
            var design = new AccessDesign("Items", 2400, 480).PageSections(360, 360)
                .TextBox("Quantity", field, 0, 0, 1800, 360)
                .CalculatedTextBox("Heading", number, 0, 0, 1800, 360, AccessSection.PageHeader)
                .CalculatedTextBox("Counter", number, 0, 0, 1800, 360, AccessSection.PageFooter);
            foreach (string invalid in new[] { "=[Units]", "=Sum([Units])", "=Len([Page])", "=Year([Pages])" })
                Assert.Throws<NotSupportedException>(() => design.CalculatedTextBox("Invalid", AccessExpression.Parse(invalid),
                    0, 0, 1800, 360, AccessSection.PageFooter));
            Assert.Throws<ArgumentException>(() => app.Reports.Add("Ambiguous", new AccessDesign("Title").Bind(app.Tables["Conflict"])
                .PageSections(360, 360).CalculatedTextBox("Counter", number, 0, 0, 1800, 360, AccessSection.PageHeader)));
            var report = app.Reports.Add("Listing", design);
            Assert.Throws<ArgumentException>(() => report.EditLayout(layout => layout.Label("Page", "Number", 0, 0, 100, 100)));
            Assert.Throws<NotSupportedException>(() => report.BindTextBox("Heading", field));
            report.SetTextBoxExpression("Counter", AccessExpression.Parse("=\"Sheet \" & [page] & \" of \" & [PAGES]"));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            Assert.DoesNotContain(copy.Dependencies, d => d.Kind == "expression-field");
            var plan = copy.Reports["Listing"].PrepareReport();
            Assert.True(plan.RequiresPageCount);
            Assert.Equal("Units", Assert.Single(plan.RequiredFields.Keys));
            foreach (var columns in new AccessReportColumns?[] { null,
                new(2, AccessReportColumnOrder.AcrossThenDown), new(2, AccessReportColumnOrder.DownThenAcross) }) {
                int reads = 0;
                IEnumerable<AccessRowValues> Rows() {
                    Assert.Equal(1, ++reads);
                    for (int i = 0; i < 9; i++) yield return new AccessRowValues { ["Units"] = i };
                }
                var paper = new AccessReportPageSettings(5000, 1680, 0, 0, 0, 0, columns);
                var pages = plan.Paginate("Stock", Rows(), Culture, Clock, paper).ToArray();
                Assert.Equal(columns == null ? 5 : 3, pages.Length);
                for (int i = 0; i < pages.Length; i++) {
                    var sections = pages[i].Sections;
                    Assert.Equal(i + 1, sections.First().Content.Values["Heading"]);
                    Assert.Equal($"Sheet {i + 1} of {pages.Length}", sections.Last().Content.Values["Counter"]);
                    var svg = OfficeIMO.Drawing.OfficeDrawingSvgExporter.ToSvg(pages[i].CreateDrawing());
                    Assert.Contains($">Sheet {i + 1} of {pages.Length}</text>", svg);
                }
            }
        }

        [Fact]
        public void PageCountBuffersOnlyWhenReferencedAndStopsBeforeReturningPartialTotals() {
            using var model = AccessDocument.Create();
            model.Tables.Add("Stock").Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Items", 2400, 480).PageSections(360, 360)
                .TextBox("Quantity", app.Tables["Stock"].Columns["Units"], 0, 0, 1800, 360)
                .CalculatedTextBox("Heading", AccessExpression.Parse("=[Page]"), 0, 0, 1800, 360, AccessSection.PageHeader);
            var report = app.Reports.Add("Listing", design);
            var streaming = report.PrepareReport();
            report.SetTextBoxExpression("Heading", AccessExpression.Parse("=[Pages]"));
            var counted = report.PrepareReport();
            Assert.False(streaming.RequiresPageCount);
            Assert.True(counted.RequiresPageCount);
            var paper = new AccessReportPageSettings(5000, 1200, 0, 0, 0, 0);
            var row = new AccessRowValues { ["Units"] = 2 };
            int reads = 0;
            IEnumerable<AccessRowValues> Rows() {
                while (++reads <= 10003) yield return row;
            }
            Assert.Equal(1, streaming.Paginate("Stock", Rows(), Culture, Clock, paper).First().Sections[0].Content.Values["Heading"]);
            Assert.InRange(reads, 1, 2);
            reads = 0;
            var failure = Assert.Throws<InvalidOperationException>(() => counted.Paginate("Stock", Rows(), Culture, Clock, paper).First());
            Assert.Contains("[Pages]", failure.Message);
            Assert.InRange(reads, 10001, 10002);
            using var cancel = new CancellationTokenSource();
            IEnumerable<AccessRowValues> Cancelled() {
                yield return row;
                yield return row;
                cancel.Cancel();
                yield return row;
            }
            Assert.Throws<OperationCanceledException>(() => counted.Paginate("Stock", Cancelled(), Culture, Clock, paper, cancel.Token).First());
            Assert.Empty(counted.Paginate("Stock", Array.Empty<AccessRowValues>(), Culture, Clock, paper));
        }

        [Theory]
        [InlineData(1, 50000)] // One section and one control per row.
        [InlineData(250, 16000)] // Four million characters across the page bodies.
        public void PageCountLimitsTotalContentEvenWhenEachIndividualPageFits(int length, int limit) {
            using var model = AccessDocument.Create();
            model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 255);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Items", 2400, 100).PageSections(200, 200)
                .TextBox("Item", app.Tables["Items"].Columns["Title"], 0, 0, 1800, 100)
                .CalculatedTextBox("CountBox", AccessExpression.Parse("=[Pages]"), 0, 0, 1800, 200, AccessSection.PageFooter);
            var plan = app.Reports.Add("Listing", design).PrepareReport();
            var row = new AccessRowValues { ["Title"] = new string('x', length) };
            var paper = new AccessReportPageSettings(5000, 10400, 0, 0, 0, 0);
            AccessReportPage First(int count) =>
                plan.Paginate("Items", Enumerable.Repeat(row, count), Culture, Clock, paper).First();
            Assert.Equal(limit / 100, First(limit).Sections.Last().Content.Values["CountBox"]);
            Assert.Throws<InvalidOperationException>(() => First(limit + 1));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DoubleCalculationsKeepFractionalDetailsAndSkipNullsInReportTotals(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("Distance", AccessDataType.Double);
            stock.Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Items", 7200, 420).Bind(app.Tables["Stock"])
                .CalculatedTextBox("Travel", AccessExpression.Parse("=[Distance]*[Units]"), 0, 0, 2000, 360)
                .CalculatedTextBox("PerUnit", AccessExpression.Parse("=[Distance]/[Units]"), 2200, 0, 2000, 360)
                .CalculatedTextBox("Pairs", AccessExpression.Parse(@"=[Units]\2"), 4400, 0, 2000, 360)
                .ReportSections(420, 840)
                .CalculatedTextBox("Spread", AccessExpression.Parse("=StDevP([Distance]*[Units])"), 0, 420, 2100, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Distance]*[Units])"), 0, 0, 2100, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Mean", AccessExpression.Parse("=Avg([Distance])"), 2200, 0, 2100, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Loose", AccessExpression.Parse("=Sum([Units] Mod 2)"), 4400, 0, 2100, 360, AccessSection.ReportFooter);
            app.Reports.Add("Trips", design);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var loaded = AccessDocument.Load(buffer);
            var plan = loaded.Reports["Trips"].PrepareReport();
            AccessRowValues Row(object? value) => new() { ["Distance"] = value, ["Units"] = 3 };
            var sections = plan.Evaluate("Stock", new[] { Row(1.125d), Row(null), Row(-0.25d) }, Culture, Clock).ToArray();
            Assert.Equal(new object?[] { 3.375d, null, -0.75d },
                sections.Where(s => s.Section == AccessSection.Detail).Select(s => s.Values["Travel"]));
            var totals = sections.Single(s => s.Section == AccessSection.ReportFooter).Values;
            Assert.Equal(2.625d, totals["Total"]);
            Assert.Equal(0.4375d, totals["Mean"]);
            Assert.Equal(3d, totals["Loose"]);
            Assert.Equal(2.0625d, totals["Spread"]);
            var details = sections.Where(s => s.Section == AccessSection.Detail).ToArray();
            Assert.Equal(new object?[] { 0.375d, null, -0.25d / 3 }, details.Select(s => s.Values["PerUnit"]));
            Assert.All(details, d => Assert.Equal(1, d.Values["Pairs"]));
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Stock", new[] { Row(1.125m) }, Culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void YesNoFieldsRemainConditionsAndUseSignedValuesForTotals(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("InStock", AccessDataType.Boolean);
            stock.Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Items", 7200, 420).Bind(app.Tables["Stock"])
                .CalculatedTextBox("StatusText", AccessExpression.Parse(@"=IIf([InStock],""Ready"",""Missing"")"), 0, 0, 2100, 360)
                .ReportSections(420, 840)
                .CalculatedTextBox("Available", AccessExpression.Parse("=-Sum([InStock])"), 0, 0, 1800, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Quantity", AccessExpression.Parse("=Sum(-[InStock]*[Units])"), 2000, 0, 1800, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Fraction", AccessExpression.Parse("=-Avg([InStock])"), 4000, 0, 1800, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("AnyReady", AccessExpression.Parse("=Min([InStock])"), 0, 420, 1800, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("AllReady", AccessExpression.Parse("=Max([InStock])"), 2000, 420, 1800, 360, AccessSection.ReportFooter);
            app.Reports.Add("Availability", design);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var loaded = AccessDocument.Load(buffer);
            var plan = loaded.Reports["Availability"].PrepareReport();
            var rows = new[] {
                new AccessRowValues { ["InStock"] = true, ["Units"] = 7 },
                new AccessRowValues { ["InStock"] = false, ["Units"] = 12 }
            };
            var sections = plan.Evaluate("Stock", rows, Culture, Clock).ToArray();
            Assert.Equal("Ready", sections[1].Values["StatusText"]);
            Assert.Equal("Missing", sections[2].Values["StatusText"]);
            var footer = sections.Last().Values;
            Assert.Equal(1d, footer["Available"]);
            Assert.Equal(7d, footer["Quantity"]);
            Assert.Equal(0.5d, footer["Fraction"]);
            Assert.Equal(-1, footer["AnyReady"]);
            Assert.Equal(0, footer["AllReady"]);
            rows[0]["InStock"] = -1;
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Stock", rows, Culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void HistoricalReportsOrderByNativeSerialAndCompareClockTimesSeparately(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Samples").Columns.Add("RecordedAt", AccessDataType.DateTime);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Readings", 4800, 420)
                .OrderBy(app.Tables["Samples"].Columns["RecordedAt"])
                .CalculatedTextBox("Day", AccessExpression.Parse("=DateValue([RecordedAt])"), 0, 0, 2000, 360)
                .CalculatedTextBox("Early", AccessExpression.Parse("=IIf(TimeValue([RecordedAt])<TimeSerial(7,0,0),1,0)"), 2300, 0, 2000, 360)
                .ReportSections(420, 420)
                .CalculatedTextBox("Low", AccessExpression.Parse("=Min([RecordedAt])"), 0, 0, 2000, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("High", AccessExpression.Parse("=Max([RecordedAt])"), 2300, 0, 2000, 360, AccessSection.ReportFooter);
            app.Reports.Add("History", design);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var plan = copy.Reports["History"].PrepareReport();
            var date = new DateTime(1899, 12, 29);
            var rows = new[] { 8, 6, 0 }.Select(h => new AccessRowValues { ["RecordedAt"] = date.AddHours(h) }).ToArray();
            var sections = plan.Evaluate("Samples", rows, Culture, Clock).ToArray();
            var details = sections.Where(s => s.Section == AccessSection.Detail).ToArray();
            Assert.Equal(new object?[] { 0, 1, 1 }, details.Select(s => s.Values["Early"]));
            Assert.All(details, d => Assert.Equal(date, d.Values["Day"]));
            var totals = sections.Single(s => s.Section == AccessSection.ReportFooter).Values;
            Assert.Equal(date.AddHours(8), totals["Low"]);
            Assert.Equal(date, totals["High"]);
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Samples", Enumerable.Reverse(rows), Culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void NativeReportRetainsQuotedZeroAndNullLabels(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Payments").Columns.Add("Amount", AccessDataType.Currency);
            using var app = model.BuildApplication();
            var expression = AccessExpression.Parse("=Format([Amount],\"0.00;(0.00);\"\"paid\"\";\"\"n;a\"\"\")");
            app.Reports.Add("Ledger", new AccessDesign("Ledger", 3600, 420).Bind(app.Tables["Payments"])
                .CalculatedTextBox("Balance", expression, 0, 0, 3200, 360));
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var rows = new decimal?[] { 1.125m, -1.125m, -0.0001m, 0m, null }
                .Select(amount => new AccessRowValues { ["Amount"] = amount });
            var values = copy.Reports["Ledger"].PrepareReport().Evaluate("Payments", rows, CultureInfo.InvariantCulture, new DateTime(2024, 1, 1))
                .Where(section => section.Section == AccessSection.Detail).Select(section => section.Values["Balance"]).ToArray();
            Assert.Equal(new object?[] { "1.13", "(1.13)", "paid", "paid", "n;a" }, values);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DatedReportRetainsTimeOfDayAndCountsNonNullValues(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("RecordedAt", AccessDataType.DateTime);
            stock.Columns.Add("ItemName", AccessDataType.ShortText, 40);
            stock.Columns.Add("InStock", AccessDataType.Boolean);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Items", 7200, 420).Bind(app.Tables["Stock"])
                .CalculatedTextBox("DayText", AccessExpression.Parse("=Format([RecordedAt],\"yyyy-mm-dd\")"), 0, 0, 2100, 360)
                .ReportSections(420, 420)
                .CalculatedTextBox("IsPaper", AccessExpression.Parse("=([ItemName])=\"PAPER \""), 2200, 0, 1500, 360)
                .Label("Heading", "History", 0, 0, 1800, 360, AccessSection.ReportHeader)
                .CalculatedTextBox("FirstTime", AccessExpression.Parse("=Min([RecordedAt])"), 0, 0, 2300, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("LastTime", AccessExpression.Parse("=Format(Max([RecordedAt]),\"hh:nn:ss\")"), 2400, 0, 1800, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Named", AccessExpression.Parse("=Count([ItemName])"), 4300, 0, 1200, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Known", AccessExpression.Parse("=Count([InStock])"), 5600, 0, 1200, 360, AccessSection.ReportFooter);
            app.Reports.Add("History", design);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var loaded = AccessDocument.Load(buffer);
            var report = loaded.Reports["History"];
            foreach (var invalid in new[] { "=Sum([RecordedAt])", "=Avg([RecordedAt])", "=Count([RecordedAt]+1)",
                "=Sum([ItemName])", "=Count([ItemName])+Sum([itemname])" })
                Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("FirstTime", AccessExpression.Parse(invalid)));

            foreach (var invalid in new[] { "=[ItemName]=[InStock]", "=[RecordedAt]<[ItemName]", "=[ItemName]=1", "=\"I\"=[InStock]" })
                Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("IsPaper", AccessExpression.Parse(invalid)));

            var plan = report.PrepareReport();
            var first = new DateTime(2024, 2, 29, 8, 30, 45);
            var rows = new[] {
                new AccessRowValues { ["RecordedAt"] = first.AddHours(8), ["ItemName"] = "Paper", ["InStock"] = true },
                new AccessRowValues { ["RecordedAt"] = null, ["ItemName"] = null, ["InStock"] = false },
                new AccessRowValues { ["RecordedAt"] = first, ["ItemName"] = "Ink", ["InStock"] = false }
            };
            var sections = plan.Evaluate("Stock", rows, Culture, Clock).ToArray();
            Assert.Equal(new object?[] { true, null, false },
                sections.Where(section => section.Section == AccessSection.Detail).Select(section => section.Values["IsPaper"]));
            var totals = sections.Last().Values;
            Assert.Equal(first, totals["FirstTime"]);
            Assert.Equal("16:30:45", totals["LastTime"]);
            Assert.Equal(2, totals["Named"]);
            Assert.Equal(3, totals["Known"]);
            var empty = plan.Evaluate("Stock", new[] { rows[1] }, Culture, Clock).Last().Values;
            Assert.Null(empty["FirstTime"]);
            Assert.Equal("", empty["LastTime"]);
            Assert.Equal(0, empty["Named"]);
            Assert.Equal(1, empty["Known"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReportKeysKeepDateAndCurrencyPrecisionAndResetDetailOrdering(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("RecordedAt", AccessDataType.DateTime);
            stock.Columns.Add("Price", AccessDataType.Currency);
            stock.Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var fields = app.Tables["Stock"].Columns;
            AccessDesign Layout(string group, string order) => new AccessDesign("Items", 3600, 420)
                .GroupBy(fields[group], 420, 420)
                .OrderBy(fields[order])
                .Label("Heading", "Batch", 0, 0, 1800, 360, AccessSection.GroupHeader)
                .TextBox("Quantity", fields["Units"], 0, 0, 1200, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"), 0, 0, 1800, 360, AccessSection.GroupFooter);
            app.Reports.Add("ByTime", Layout("RecordedAt", "Price"));
            app.Reports.Add("ByPrice", Layout("Price", "RecordedAt"));
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var loaded = AccessDocument.Load(buffer);
            var byTime = loaded.Reports["ByTime"].PrepareReport();
            var byPrice = loaded.Reports["ByPrice"].PrepareReport();
            var time = new DateTime(2024, 2, 29, 13, 30, 45);
            var later = time.AddSeconds(1);
            AccessRowValues Row(DateTime? date, decimal? amount, int units) =>
                new() { ["RecordedAt"] = date, ["Price"] = amount, ["Units"] = units };
            var a = Row(null, null, 1);
            var b = Row(time, 1.0001m, 2);
            var c = Row(time, 1.0002m, 3);
            var d = Row(later, 1.0001m, 4);
            var e = Row(later, null, 5);
            AccessReportSection[] Footers(AccessReportPlan plan, params AccessRowValues[] rows) =>
                plan.Evaluate("Stock", rows, Culture, Clock).Where(s => s.Section == AccessSection.GroupFooter).ToArray();
            var unsorted = new[] { d, c, a, e, b };
            Assert.Equal(new object?[] { 1, 2, 3, 5, 4 }, byTime.SortRows(unsorted, 5).Select(r => r["Units"]));
            Assert.Equal(new object?[] { 1, 5, 2, 4, 3 }, byPrice.SortRows(unsorted, 5).Select(r => r["Units"]));
            var times = Footers(byTime, a, b, c, e, d);
            Assert.Equal(new object?[] { null, time, later }, times.Select(s => s.GroupKey));
            Assert.Equal(new object?[] { 1d, 5d, 9d }, times.Select(s => s.Values["Total"]));
            var prices = Footers(byPrice, a, e, b, d, c);
            Assert.Equal(new object?[] { null, 1.0001m, 1.0002m }, prices.Select(s => s.GroupKey));
            Assert.Equal(new object?[] { 6d, 6d, 3d }, prices.Select(s => s.Values["Total"]));
            Assert.Throws<ArgumentException>(() => Footers(byTime, c, b));
            Assert.Throws<ArgumentException>(() => Footers(byTime, d, e));
            Assert.Throws<ArgumentException>(() => Footers(byTime, d, b));
            Assert.Throws<ArgumentException>(() => Footers(byPrice, d, b));
            Assert.Throws<ArgumentException>(() => Footers(byPrice, b, a));
        }

        [Fact]
        public void CurrencyReportKeepsFourPlacesAcrossDetailsAndGrandTotal() {
            using var model = AccessDocument.Create();
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("Units", AccessDataType.Int32);
            stock.Columns.Add("Price", AccessDataType.Currency);
            using var app = model.BuildApplication();
            var fields = app.Tables["Stock"].Columns;
            var design = new AccessDesign("Items", 4400, 420)
                .TextBox("Quantity", fields["Units"], 0, 0, 1200, 360)
                .CalculatedTextBox("Amount", AccessExpression.Parse("=[Units]*[Price]"), 1500, 0, 1800, 360)
                .ReportSections(420, 420)
                .Label("Heading", "Invoice", 0, 0, 1800, 360, AccessSection.ReportHeader)
                .CalculatedTextBox("Grand", AccessExpression.Parse("=Sum([Units]*[Price])"), 0, 0, 2100, 360, AccessSection.ReportFooter);
            var plan = app.Reports.Add("Invoice", design).PrepareReport();
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Price"]);
            var rows = new[] {
                new AccessRowValues { ["Units"] = 3, ["Price"] = 1.1234m },
                new AccessRowValues { ["Units"] = 2, ["Price"] = -0.0002m },
                new AccessRowValues { ["Units"] = 4, ["Price"] = null }
            };
            var result = plan.Evaluate("Stock", rows, Culture, Clock).ToArray();
            Assert.Equal(3.3702m, result[1].Values["Amount"]);
            Assert.Equal(-0.0004m, result[2].Values["Amount"]);
            Assert.Null(result[3].Values["Amount"]);
            Assert.Equal(3.3698m, result[4].Values["Grand"]);
            rows[0]["Price"] = 1;
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Stock", rows, Culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReportTotalsSpanGroupsAndRemainIndependentOfPageSections(AccessFileFormat format) {
            using var app = Create(format);
            var report = app.Reports["Summary"];
            report.EditLayout(d => d.ReportSections(480, 540)
                .Label("Cover", "Stock", 0, 0, 1200, 360, AccessSection.ReportHeader)
                .CalculatedTextBox("Overall", AccessExpression.Parse("=Count(*)"), 0, 0, 1200, 360, AccessSection.ReportFooter));
            report.SetTextBoxExpression("Overall", AccessExpression.Parse("=Sum([Units]*2)"));
            report.SetSectionHeight(AccessSection.ReportFooter, 600);
            Assert.Throws<NotSupportedException>(() => report.BindTextBox("Overall", app.Tables["Items"].Columns["Units"]));
            Assert.Throws<ArgumentException>(() => report.SetSectionHeight(AccessSection.FormFooter, 620));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Overall", AccessExpression.Parse("=[Units]")));
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var loaded = AccessDocument.Load(buffer);
            var saved = loaded.Reports["Summary"];
            var plan = saved.PrepareReport();
            var rows = new[] {
                new AccessRowValues { ["Batch"] = 1, ["Units"] = 3, ["Item"] = "One" },
                new AccessRowValues { ["Batch"] = 2, ["Units"] = 5, ["Item"] = "Two" }
            };
            var result = plan.Evaluate("Items", rows, Culture, Clock).ToArray();
            Assert.Equal(8, result.Length);
            Assert.Equal(AccessSection.ReportHeader, result[0].Section);
            Assert.Equal("Stock", result[0].Values["Cover"]);
            Assert.Equal(3d, result[3].Values["Total"]);
            Assert.Equal(5d, result[6].Values["Total"]);
            Assert.Equal(AccessSection.ReportFooter, result[7].Section);
            Assert.Equal(600, result[7].Layout.Height);
            Assert.Equal(16d, result[7].Values["Overall"]);
            var empty = plan.Evaluate("Items", Array.Empty<AccessRowValues>(), Culture, Clock).ToArray();
            Assert.Equal(2, empty.Length);
            Assert.Null(empty[1].Values["Overall"]);
            saved.EditLayout(d => d.RemoveReportSections());
            var trimmed = saved.PrepareReport();
            Assert.NotNull(trimmed.PageHeader);
            Assert.Equal(6, trimmed.Evaluate("Items", rows, Culture, Clock).Count());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void FooterEndpointsFollowSuppliedOrderAndResetAtGroupBoundaries(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = schema.Tables.Add("Items");
            items.Columns.Add("Batch", AccessDataType.Int32);
            items.Columns.Add("Units", AccessDataType.Int32);
            items.Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var columns = app.Tables["Items"].Columns;
            app.Reports.Add("Inventory", new AccessDesign("Items")
                .ReportSections(420, 420)
                .Label("Title", "Inventory", 0, 0, 1200, 360, AccessSection.ReportHeader)
                .GroupBy(columns["Batch"], 420, 420)
                .TextBox("Number", columns["Batch"], 0, 0, 900, 360, AccessSection.GroupHeader)
                .TextBox("Product", columns["Item"], 0, 0, 900, 360)
                .CalculatedTextBox("Opening", AccessExpression.Parse("=First([Item])"), 0, 0, 1200, 360, AccessSection.GroupFooter)
                .CalculatedTextBox("Closing", AccessExpression.Parse("=Last([Item])"), 1500, 0, 1200, 360, AccessSection.GroupFooter)
                .CalculatedTextBox("Initial", AccessExpression.Parse("=First([Units]*2)"), 0, 0, 1200, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Final", AccessExpression.Parse("=Last([Units])"), 1500, 0, 1200, 360, AccessSection.ReportFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var plan = loaded.Reports["Inventory"].PrepareReport();
            AccessRowValues Row(int batch, int units, string? name) =>
                new() { ["Batch"] = batch, ["Units"] = units, ["Item"] = name };
            var rows = new[] { Row(1, 5, "Zinc"), Row(1, 1, null), Row(2, 8, null), Row(2, 3, "Copper") };
            var sections = plan.Evaluate("Items", rows, Culture, Clock).ToArray();
            var groups = sections.Where(s => s.Section == AccessSection.GroupFooter).ToArray();
            Assert.Equal(2, groups.Length);
            Assert.Equal("Zinc", groups[0].Values["Opening"]);
            Assert.Null(groups[0].Values["Closing"]);
            Assert.Null(groups[1].Values["Opening"]);
            Assert.Equal("Copper", groups[1].Values["Closing"]);
            var footer = Assert.Single(sections, s => s.Section == AccessSection.ReportFooter);
            Assert.Equal(10, footer.Values["Initial"]);
            Assert.Equal(3, footer.Values["Final"]);
        }

        private static AccessDocument Create(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = schema.Tables.Add("Items");
            items.Columns.Add("Batch", AccessDataType.Int32);
            items.Columns.Add("Units", AccessDataType.Int32);
            items.Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var columns = app.Tables["Items"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Items")
                .PageSections(480, 360).Label("Title", "Summary", 0, 0, 1200, 360, AccessSection.PageHeader)
                .GroupBy(columns["Batch"], 480, 480)
                .TextBox("Number", columns["Batch"], 0, 0, 900, 360, AccessSection.GroupHeader)
                .TextBox("Product", columns["Item"], 0, 0, 900, 360)
                .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), 1000, 0, 900, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"), 0, 0, 900, 360, AccessSection.GroupFooter)
                .CalculatedTextBox("Records", AccessExpression.Parse("=Count(*)"), 1000, 0, 900, 360, AccessSection.GroupFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            return AccessDocument.Load(stream);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, false)]
        [InlineData(AccessFileFormat.Mdb, true)]
        [InlineData(AccessFileFormat.Accdb, false)]
        [InlineData(AccessFileFormat.Accdb, true)]
        public void UnionDesignsUseFirstProjectionNamesAndSuppliedRows(AccessFileFormat format, bool all) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var current = schema.Tables.Add("Stock");
            var item = current.Columns.Add("Item", AccessDataType.ShortText, 80);
            var units = current.Columns.Add("Units", AccessDataType.Int32);
            current.Columns.Add("Hidden", AccessDataType.Int32);
            var archive = schema.Tables.Add("Archive");
            var description = archive.Columns.Add("Description", AccessDataType.ShortText, 80);
            var amount = archive.Columns.Add("Amount", AccessDataType.Int32);
            var inventory = new AccessUnion(new AccessSelect(item, units),
                all ? AccessSelect.All(archive) : new AccessSelect(description, amount), all);
            schema.Queries.Add("Inventory", all
                ? inventory.Union(new AccessSelect(item, units)).OrderBy(item, descending: true)
                : inventory);
            using var app = schema.BuildApplication();
            var fields = app.Tables["Stock"].Columns;
            AccessDesign Layout() => new AccessDesign("Items").Bind(app.Queries["Inventory"])
                .TextBox("Product", fields["Item"], 0, 0, 1200, 360);
            Assert.Throws<ArgumentException>(() => app.Forms.Add("Invalid", Layout()
                .TextBox("Other", app.Tables["Archive"].Columns["Description"], 0, 420, 1200, 360)));
            Assert.Throws<ArgumentException>(() => app.Reports.Add("Invalid", Layout().OrderBy(fields["Hidden"])));
            var report = app.Reports.Add("Listing", Layout().OrderBy(fields["Units"]));
            report.EditLayout(d => d.CalculatedTextBox("Pairs", AccessExpression.Parse("=[Units]*2"), 0, 480, 900, 360));
            var form = app.Forms.Add("Entry", Layout());
            form.BindTextBox("Product", fields["Units"]);
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var listing = loaded.Reports["Listing"];
            var query = loaded.Queries["Inventory"];
            Assert.Contains(loaded.Dependencies, d => d.SourceObjectId == listing.Id && d.Kind == "record-source" && d.TargetObjectId == query.Id);
            Assert.Equal(new Guid?[] { loaded.Tables["Stock"].Id, loaded.Tables["Archive"].Id },
                loaded.Dependencies.Where(d => d.SourceObjectId == query.Id && d.Kind == "query-table").Select(d => d.TargetObjectId));
            Assert.Contains(loaded.Dependencies, d => d.SourceObjectId == listing.Id && d.Kind == "expression-field"
                && d.TargetObjectId == loaded.Tables["Stock"].Columns["Units"].Id);
            var plan = listing.PrepareReport();
            Assert.True(plan.IsQuery);
            Assert.Equal("Inventory", plan.RecordSource);
            var row = new AccessRowValues { ["Item"] = "Pear", ["Units"] = 4 };
            var result = plan.Evaluate("Inventory", new[] { row, row }, Culture, Clock).ToArray();
            Assert.Equal(2, result.Length);
            Assert.Equal("Pear", result[0].Values["Product"]);
            Assert.Equal(8, result[1].Values["Pairs"]);
            var wrong = new AccessRowValues { ["Description"] = "Pear", ["Amount"] = 4 };
            Assert.Throws<KeyNotFoundException>(() => plan.Evaluate("Inventory", new[] { wrong }, Culture, Clock).ToArray());
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Stock", new[] { row }, Culture, Clock).ToArray());
            Assert.NotEmpty(loaded.Forms["Entry"].CreateFormPreview("Inventory", row, Culture, Clock).Elements);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void SpacedBindingsSurviveRebindingToAnAliasedUnicodeColumn(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Warehouse Stock").Columns;
            stock.Add("Units sold", AccessDataType.Int32);
            stock.Add("Lot number", AccessDataType.Int32);
            var incoming = model.Tables.Add("Incoming Stock").Columns;
            var count = incoming.Add("Ilość", AccessDataType.Int32);
            var lot = incoming.Add("Lot number", AccessDataType.Int32);
            model.Queries.Add("Stock Summary", new AccessSelect(count, lot).As(count, "Units received"));
            using var app = model.BuildApplication();
            var fields = app.Tables["Warehouse Stock"].Columns;
            var report = app.Reports.Add("Summary", new AccessDesign("Items")
                .GroupBy(fields["Lot number"], 420, 420).OrderBy(fields["Units sold"])
                .TextBox("Quantity", fields["Units sold"], 0, 0, 1200, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units sold])"), 0, 0, 1200, 360, AccessSection.GroupFooter));
            var original = report.PrepareReport();
            Assert.Equal("Warehouse Stock", original.RecordSource);
            var row = new AccessRowValues { ["Lot number"] = 2, ["Units sold"] = 7 };
            Assert.Equal(7d, original.Evaluate("Warehouse Stock", new[] { row }, Culture, Clock).Last().Values["Total"]);
            var target = app.Tables["Incoming Stock"].Columns;
            report.EditLayout(d => d.Bind(app.Queries["Stock Summary"], new Dictionary<AccessColumn, AccessColumn> {
                [fields["Units sold"]] = target["Ilość"], [fields["Lot number"]] = target["Lot number"]
            }));
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var saved = copy.Reports["Summary"];
            var plan = saved.PrepareReport();
            Assert.Equal("Stock Summary", plan.RecordSource);
            Assert.Equal("Units received", plan.OrderField);
            Assert.Equal("Lot number", plan.GroupField);
            Assert.Contains(copy.Dependencies, d => d.SourceObjectId == saved.Id && d.Kind == "expression-field" &&
                d.TargetObjectId == copy.Tables["Incoming Stock"].Columns["Ilość"].Id);
            var data = new AccessRowValues { ["Lot number"] = 3, ["Units received"] = 12 };
            Assert.Equal(24d, plan.Evaluate("Stock Summary", new[] { data, data }, Culture, Clock).Last().Values["Total"]);
            Assert.Throws<KeyNotFoundException>(() => plan.Evaluate("Stock Summary", new[] { row }, Culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void PromotedQueryResultsBindByOutputTypeAndKeepSourceIdentity(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Samples").Columns;
            var price = fields.Add("Price", AccessDataType.Currency);
            var rate = fields.Add("Rate", AccessDataType.Single);
            var units = fields.Add("Units", AccessDataType.Int32);
            var distance = fields.Add("Distance", AccessDataType.Double);
            var half = new AccessSelect(price).As(price, "Ratio", AccessExpression.Parse("=[Price]/2"));
            var scaled = new AccessSelect(rate).As(rate, "Scaled", AccessExpression.Parse("=[Rate]*2"));
            var divided = new AccessSelect(units).As(units, "Fraction", AccessExpression.Parse("=[Units]/10"));
            Assert.Throws<ArgumentException>(() => new AccessUnion(half, new AccessSelect(price)));
            var combined = new AccessUnion(half, scaled, all: true).Union(divided).OrderBy(price);
            model.Queries.Add("Listing", combined);
            model.Queries.Add("Original", new AccessSelect(price).As(price, "Ratio"));
            model.Queries.Add("Measured", new AccessSelect(distance));
            using var app = model.BuildApplication();
            var columns = app.Tables["Samples"].Columns;
            var source = columns["Price"];
            var listing = app.Queries["Listing"];
            AccessDesign Layout() => new AccessDesign("Readings", 4800, 420).Bind(listing)
                .TextBox("Reading", source, 0, 0, 1800, 360)
                .CalculatedTextBox("Twice", AccessExpression.Parse("=[Ratio]*2"), 2000, 0, 1800, 360);
            app.Forms.Add("Entry", Layout());
            app.Reports.Add("Summary", Layout().OrderBy(source));
            var mapped = app.Reports.Add("Mapped", Layout());
            Assert.Throws<ArgumentException>(() => mapped.EditLayout(d => d.Bind(app.Queries["Original"],
                new Dictionary<AccessColumn, AccessColumn> { [source] = source })));
            mapped.EditLayout(d => d.Bind(app.Queries["Measured"],
                new Dictionary<AccessColumn, AccessColumn> { [source] = columns["Distance"] }));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var plan = copy.Reports["Summary"].PrepareReport();
            Assert.Equal(AccessDataType.Double, plan.RequiredFields["Ratio"]);
            Assert.Equal(AccessDataType.Currency, copy.Tables["Samples"].Columns["Price"].DataType);
            var row = new AccessRowValues { ["Ratio"] = 1.125d };
            var detail = Assert.Single(plan.Evaluate("Listing", new[] { row }, Culture, Clock));
            Assert.Equal(1.125d, detail.Values["Reading"]);
            Assert.Equal(2.25d, detail.Values["Twice"]);
            Assert.NotEmpty(copy.Forms["Entry"].CreateFormPreview("Listing", row, Culture, Clock).Elements);
            row["Ratio"] = 1.125m;
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Listing", new[] { row }, Culture, Clock).ToArray());
            Assert.Throws<ArgumentException>(() => copy.Forms["Entry"].CreateFormPreview("Listing", row, Culture, Clock));
            var rebound = copy.Reports["Mapped"].PrepareReport();
            Assert.Equal(AccessDataType.Double, rebound.RequiredFields["Distance"]);
            Assert.Equal(6d, Assert.Single(rebound.Evaluate("Measured",
                new[] { new AccessRowValues { ["Distance"] = 3d } }, Culture, Clock)).Values["Twice"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void TextAndCalendarUnionAliasesBindSuppliedResultsAfterReopen(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Samples").Columns;
            var title = fields.Add("Title", AccessDataType.ShortText, 40);
            var code = fields.Add("Code", AccessDataType.ShortText, 20);
            var date = fields.Add("Posted", AccessDataType.DateTime);
            var source = new AccessSelect(title, code, date);
            var projected = source.As(title, "Display", AccessExpression.Parse("=UCase(Mid(Trim([Title]), 2, 6))"))
                .As(code, "SizeId", AccessExpression.Parse("=Len(Right(Mid(RTrim([Code]),2),6))"))
                .As(date, "PeriodId", AccessExpression.Parse("=month([Posted])"));
            Assert.Throws<NotSupportedException>(() => source.As(title, "Invalid", AccessExpression.Parse("=Year([Title])")));
            Assert.Throws<NotSupportedException>(() => source.As(date, "Invalid", AccessExpression.Parse("=Len([Posted])")));
            Assert.Throws<NotSupportedException>(() => source.As(code, "Invalid", AccessExpression.Parse("=Trim(Len([Code]))")));
            Assert.Throws<NotSupportedException>(() => source.As(date, "Invalid", AccessExpression.Parse("=Left([Posted],1)")));
            foreach (string invalid in new[] { "=Mid([Title],0)", "=Right([Title],-1)", "=Left([Title],Len([Code]))",
                "=Mid([Title],1,[Code])", "=Left([Title],2+1)" }) {
                var expression = AccessExpression.Parse(invalid);
                Assert.Throws<NotSupportedException>(() => source.As(title, "Invalid", expression));
            }
            Assert.Throws<ArgumentException>(() => new AccessUnion(projected, source));
            var prior = new AccessSelect(title, fields.Add("WidthId", AccessDataType.Int32), fields.Add("MonthId", AccessDataType.Int16));
            model.Queries.Add("Listing", new AccessUnion(projected, prior, all: true).OrderBy(date).ThenBy(title));
            date.Rename("Recorded");
            using var app = model.BuildApplication();
            var columns = app.Tables["Samples"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Readings", 7200, 420).Bind(app.Queries["Listing"])
                .TextBox("Heading", columns["Title"], 0, 0, 2000, 360)
                .TextBox("LengthValue", columns["Code"], 2200, 0, 1500, 360)
                .TextBox("MonthValue", columns["Recorded"], 3900, 0, 1500, 360));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Contains("Month([Samples].[Recorded]) AS [PeriodId]", copy.Queries["Listing"].Sql);
            Assert.Contains("UCase(Mid(Trim([Samples].[Title]),2,6)) AS [Display]", copy.Queries["Listing"].Sql);
            Assert.Contains("Len(Right(Mid(RTrim([Samples].[Code]),2),6)) AS [SizeId]", copy.Queries["Listing"].Sql);
            var plan = copy.Reports["Summary"].PrepareReport();
            Assert.Equal(AccessDataType.ShortText, plan.RequiredFields["Display"]);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["SizeId"]);
            Assert.Equal(AccessDataType.Int16, plan.RequiredFields["PeriodId"]);
            var row = new AccessRowValues { ["Display"] = "CUSTOM", ["SizeId"] = 6, ["PeriodId"] = (short)9 };
            var detail = plan.Evaluate("Listing", new[] { row }, Culture, Clock).Single(s => s.Section == AccessSection.Detail);
            Assert.Equal("CUSTOM", detail.Values["Heading"]);
            Assert.Equal(6, detail.Values["LengthValue"]);
            Assert.Equal(9, detail.Values["MonthValue"]);
            row["PeriodId"] = new DateTime(2025, 9, 1);
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Listing", new[] { row }, Culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void NumericFunctionAliasesKeepQueryTypesAndOrderingAfterReopen(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Samples").Columns;
            var price = fields.Add("Price", AccessDataType.Currency);
            var active = fields.Add("Active", AccessDataType.Boolean);
            var rate = fields.Add("Rate", AccessDataType.Single);
            var level = fields.Add("LevelId", AccessDataType.Byte);
            var offset = fields.Add("OffsetId", AccessDataType.Int32);
            var source = new AccessSelect(price, active, rate, level);
            var computed = source.As(price, "Amount", AccessExpression.Parse("=Fix([Price])"))
                .As(active, "Direction", AccessExpression.Parse("=Int(Sgn([Active]))"))
                .As(rate, "Gap", AccessExpression.Parse("=abs([Rate]-[OffsetId])"))
                .As(level, "Bucket", AccessExpression.Parse("=Int([LevelId])"));
            Assert.Throws<ArgumentException>(() => new AccessUnion(computed, source));
            Assert.Throws<ArgumentException>(() => source.As(rate, "Bad", AccessExpression.Parse("=Abs([LevelId])")));
            Assert.Throws<ArgumentException>(() => source.As(rate, "Bad", AccessExpression.Parse("=Abs([Rate])+1")));
            var other = new AccessSelect(price, fields.Add("SignId", AccessDataType.Int16),
                fields.Add("Distance", AccessDataType.Double), offset);
            model.Queries.Add("Listing", new AccessUnion(computed, other, all: true).OrderBy(rate, true).ThenBy(active));
            model.Queries.Add("Prices", computed);
            offset.Rename("Baseline");
            Assert.Contains("Abs([Samples].[Rate]-[Samples].[Baseline]) AS [Gap]", model.Queries["Prices"].Sql);
            Assert.EndsWith("ORDER BY [Gap] DESC, [Direction];", model.Queries["Listing"].Sql);
            using var app = model.BuildApplication();
            var columns = app.Tables["Samples"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Readings", 7200, 420).Bind(app.Queries["Listing"])
                .TextBox("Charge", columns["Price"], 0, 0, 1200, 360)
                .TextBox("SignValue", columns["Active"], 1400, 0, 1200, 360)
                .TextBox("Difference", columns["Rate"], 2800, 0, 1200, 360)
                .TextBox("Bin", columns["LevelId"], 4200, 0, 1200, 360));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var required = copy.Reports["Summary"].PrepareReport().RequiredFields;
            Assert.Equal(AccessDataType.Currency, required["Amount"]);
            Assert.Equal(AccessDataType.Int16, required["Direction"]);
            Assert.Equal(AccessDataType.Double, required["Gap"]);
            Assert.Equal(AccessDataType.Int32, required["Bucket"]);
            Assert.Equal(model.Queries["Prices"].Sql, copy.Queries["Prices"].Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void UnionAliasesRetainTermTypesWhenIntegerDivisionAndRemainderMixWithMeasures(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Samples").Columns;
            var weight = fields.Add("Weight", AccessDataType.Int16);
            var active = fields.Add("Active", AccessDataType.Boolean);
            var level = fields.Add("LevelId", AccessDataType.Byte);
            var price = fields.Add("Price", AccessDataType.Currency);
            var number = fields.Add("NumberId", AccessDataType.Int32);
            var distance = fields.Add("Distance", AccessDataType.Double);
            fields.Add("Rate", AccessDataType.Single);
            var computed = new AccessSelect(weight, active, level, price)
                .As(weight, "Bucket", AccessExpression.Parse("=[Weight]*[Price] Mod 10"))
                .As(active, "Adjusted", AccessExpression.Parse("=[Active]*[LevelId]+[Distance]/2"))
                .As(level, "Units", AccessExpression.Parse(@"=[LevelId]+[Rate]\3"))
                .As(price, "Amount", AccessExpression.Parse("=[Price]+[Distance] Mod 2"));
            var archive = model.Tables.Add("Archive").Columns;
            var previous = archive.Add("Prior", AccessDataType.Int32);
            var projection = new AccessSelect(number, distance, level, price);
            Assert.Throws<ArgumentException>(() => new AccessUnion(computed, projection));
            var other = new AccessSelect(previous, archive.Add("Length", AccessDataType.Double),
                archive.Add("Total", AccessDataType.Int32), archive.Add("Cost", AccessDataType.Currency));
            model.Queries.Add("Listing", new AccessUnion(computed, other, all: true).OrderBy(weight).ThenBy(active));
            using var app = model.BuildApplication();
            var columns = app.Tables["Samples"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Readings", 7200, 420).Bind(app.Queries["Listing"])
                .TextBox("Bin", columns["Weight"], 0, 0, 1200, 360)
                .TextBox("Value", columns["Active"], 1400, 0, 1200, 360)
                .TextBox("Counted", columns["LevelId"], 2800, 0, 1200, 360)
                .TextBox("Charge", columns["Price"], 4200, 0, 1200, 360));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var plan = copy.Reports["Summary"].PrepareReport();
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Bucket"]);
            Assert.Equal(AccessDataType.Double, plan.RequiredFields["Adjusted"]);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Units"]);
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Amount"]);
            var row = new AccessRowValues { ["Bucket"] = 3, ["Adjusted"] = 1.5d, ["Units"] = 400, ["Amount"] = 9.5m };
            Assert.Equal(1.5d, Assert.Single(plan.Evaluate("Listing", new[] { row }, Culture, Clock)).Values["Value"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ComputedUnionPreservesCurrencyAndDoubleTypesThroughReportBinding(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Lines").Columns;
            var price = fields.Add("Price", AccessDataType.Currency);
            var distance = fields.Add("Distance", AccessDataType.Double);
            var factor = fields.Add("Factor", AccessDataType.Single);
            fields.Add("Units", AccessDataType.Int32);
            var projection = new AccessSelect(price, distance);
            foreach (var invalid in new[] { "=[Price]/0", "=[Price]/[Units]", "=[Price] Mod 0" })
                Assert.Throws<NotSupportedException>(() => projection.As(price, "Amount", AccessExpression.Parse(invalid)));
            foreach (var invalid in new[] { "=[Distance]+[Price] Mod 2*0", "=[Distance]/0", "=[Distance]/[Units]", @"=[Distance]\0" })
                Assert.Throws<NotSupportedException>(() => projection.As(distance, "Length", AccessExpression.Parse(invalid)));
            Assert.Throws<NotSupportedException>(() => new AccessSelect(factor).As(factor, "Scaled", AccessExpression.Parse("=[Factor]*[Price] Mod [Units]")));
            var computed = projection.As(price, "Amount", AccessExpression.Parse("=[Price]+[Units]/2"))
                .As(distance, "Length", AccessExpression.Parse("=[Distance]+[Price]*[Factor]"));
            model.Queries.Add("Listing", new AccessUnion(computed, projection, all: true).OrderBy(price).ThenBy(distance));
            using var app = model.BuildApplication();
            var columns = app.Tables["Lines"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Totals", 6000, 420).Bind(app.Queries["Listing"])
                .TextBox("Charge", columns["Price"], 0, 0, 2400, 360)
                .TextBox("Travel", columns["Distance"], 2600, 0, 2400, 360)
                .ReportSections(420, 420)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Amount])"), 0, 0, 2400, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Longest", AccessExpression.Parse("=Max([Length])"), 2600, 0, 2400, 360, AccessSection.ReportFooter));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.EndsWith("ORDER BY [Amount], [Length];", copy.Queries["Listing"].Sql);
            var plan = copy.Reports["Summary"].PrepareReport();
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Amount"]);
            Assert.Equal(AccessDataType.Double, plan.RequiredFields["Length"]);
            var rows = new[] {
                new AccessRowValues { ["Amount"] = 1.2345m, ["Length"] = 4.25d },
                new AccessRowValues { ["Amount"] = 2m, ["Length"] = null }
            };
            var sections = plan.Evaluate("Listing", rows, Culture, Clock).ToArray();
            Assert.Equal(1.2345m, sections[1].Values["Charge"]);
            Assert.Null(sections[2].Values["Travel"]);
            Assert.Equal(3.2345m, sections.Last().Values["Total"]);
            Assert.Equal(4.25d, sections.Last().Values["Longest"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AliasedQueriesBindControlsAndCalculationsByOutputNameAndKeepSourceIdentity(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock").Columns;
            var units = stock.Add("Units", AccessDataType.Int32);
            var batch = stock.Add("Batch", AccessDataType.Int32);
            var first = new AccessSelect(units, batch).As(units, "Units sold", AccessExpression.Parse("=[Units]+1"))
                .As(batch, "Lot");
            model.Queries.Add("Listing", first);
            model.Queries.Add("Combined", new AccessUnion(first, new AccessSelect(units, batch), true).OrderBy(batch));
            model.Queries.Add("Unsafe", new AccessSelect(batch).As(batch, "Łódź"));
            using var app = model.BuildApplication();
            var fields = app.Tables["Stock"].Columns;
            var listing = app.Queries["Listing"];
            Assert.Throws<ArgumentException>(() => app.Forms.Add("Bad", new AccessDesign("Items").Bind(listing)
                .TextBox("Lot", fields["Units"], 0, 0, 1200, 360)));
            Assert.Throws<ArgumentException>(() => app.Forms.Add("Bad", new AccessDesign("Items").Bind(app.Queries["Unsafe"])
                .TextBox("Number", fields["Batch"], 0, 0, 1200, 360)));
            var form = app.Forms.Add("Entry", new AccessDesign("Items").Bind(listing)
                .TextBox("Quantity", fields["Batch"], 0, 0, 1200, 360));
            form.BindTextBox("Quantity", fields["Units"]);
            Assert.Throws<ArgumentException>(() => form.SetTextBoxExpression("Quantity", AccessExpression.Parse("=[Units]*2")));
            var report = app.Reports.Add("Summary", new AccessDesign("Items").Bind(app.Queries["Combined"])
                .GroupBy(fields["Batch"], 420, 420).OrderBy(fields["Units"])
                .TextBox("Quantity", fields["Units"], 0, 0, 1200, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units sold])"), 0, 0, 1200, 360, AccessSection.GroupFooter));
            report.EditLayout(d => d.CalculatedTextBox("Pairs", AccessExpression.Parse("=[Units sold]*2"), 1600, 0, 1200, 360));
            using var stream = new MemoryStream();
            app.Save(stream);
            using var copy = AccessDocument.Load(stream);
            var saved = copy.Reports["Summary"];
            var columns = copy.Tables["Stock"].Columns;
            var plan = saved.PrepareReport();
            Assert.Equal("Lot", plan.GroupField);
            Assert.Equal("Units sold", plan.OrderField);
            Assert.Equal(2, plan.RequiredFields.Count);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Units sold"]);
            foreach (var kind in new[] { "expression-field", "control-source", "order-source" })
                Assert.Contains(copy.Dependencies, d => d.SourceObjectId == saved.Id && d.Kind == kind &&
                    d.Reference == "Units sold" && d.TargetObjectId == columns["Units"].Id);
            var row = new AccessRowValues { ["Lot"] = 2, ["Units sold"] = 7 };
            var result = plan.Evaluate("Combined", new[] { row, row }, Culture, Clock).ToArray();
            Assert.Equal(7, result[1].Values["Quantity"]);
            Assert.Equal(14, result[2].Values["Pairs"]);
            Assert.Equal(14d, result.Last().Values["Total"]);
            var entry = copy.Forms["Entry"];
            Assert.NotEmpty(entry.CreateFormPreview("Listing", row, Culture, Clock).Elements);
            Assert.Throws<KeyNotFoundException>(() => entry.CreateFormPreview("Listing",
                new AccessRowValues { ["Units"] = 7 }, Culture, Clock));
            var map = columns.ToDictionary(c => c, c => c);
            saved.EditLayout(d => d.Bind(copy.Tables["Stock"], map));
            Assert.Equal("Units", saved.PrepareReport().OrderField);
            saved.EditLayout(d => d.Bind(copy.Queries["Listing"], map));
            Assert.Equal(7d, saved.PrepareReport().Evaluate("Listing", new[] { row }, Culture, Clock).Last().Values["Total"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void RebindingMapsControlAndExpressionIdentitiesWithoutChangingQuotedText(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock").Columns;
            stock.Add("Units", AccessDataType.Int32);
            stock.Add("Batch", AccessDataType.Int32);
            var archive = model.Tables.Add("Archive").Columns;
            archive.Add("Counted", AccessDataType.Int32);
            archive.Add("Lot", AccessDataType.Int32);
            archive.Add("Cost", AccessDataType.Currency);
            model.Queries.Add("OnlyLot", new AccessSelect(archive["Lot"]));
            using var app = model.BuildApplication();
            var source = app.Tables["Stock"].Columns;
            var target = app.Tables["Archive"].Columns;
            var design = new AccessDesign("Items", 7200, 420)
                .GroupBy(source["Batch"], 420, 420).OrderBy(source["Units"])
                .TextBox("Quantity", source["Units"], 0, 0, 1500, 360)
                .PageSections(360, 360)
                .CalculatedTextBox("Sheet", AccessExpression.Parse("=[Page]"), 0, 0, 1200, 360, AccessSection.PageHeader)
                .CalculatedTextBox("Summary", AccessExpression.Parse(@"=""[Units] "" & [units]"), 1800, 0, 3000, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units]*[Batch]+[Units])"),
                    0, 0, 1500, 360, AccessSection.GroupFooter);
            var report = app.Reports.Add("Listing", design);
            var map = new Dictionary<AccessColumn, AccessColumn> { [source["Batch"]] = target["Lot"] };
            Assert.Throws<InvalidOperationException>(() => report.EditLayout(d => d.Unbind()));
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Tables["Archive"], map)));
            map[source["Units"]] = target["Lot"];
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Tables["Archive"], map)));
            map[source["Units"]] = target["Cost"];
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Tables["Archive"], map)));
            map[source["Units"]] = target["Counted"];
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Queries["OnlyLot"], map)));
            Assert.Equal("Stock", report.PrepareReport().RecordSource);
            report.EditLayout(d => d.Bind(app.Tables["Archive"], map));
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var listing = copy.Reports["Listing"];
            var plan = listing.PrepareReport();
            Assert.Equal("Lot", plan.GroupField);
            Assert.Equal("Counted", plan.OrderField);
            var rows = new[] { new AccessRowValues { ["Lot"] = 3, ["Counted"] = 5 } };
            var sections = plan.Evaluate("Archive", rows, Culture, Clock).ToArray();
            Assert.Equal(5, sections[1].Values["Quantity"]);
            Assert.Equal("[Units] 5", sections[1].Values["Summary"]);
            Assert.Equal(20d, sections[2].Values["Total"]);
            Assert.DoesNotContain(copy.Dependencies, d => d.SourceObjectId == listing.Id &&
                d.TargetObjectId == copy.Tables["Stock"].Columns["Units"].Id);
            listing.EditLayout(d => d.RemovePageSections().RemoveGrouping().RemoveOrdering().RemoveControl("Summary").RemoveControl("Quantity").Unbind());
            Assert.Null(listing.Definition!.RecordSource);
            Assert.Throws<NotSupportedException>(() => listing.PrepareReport());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void WildcardSourcesExposeLateFieldsToFormsAndReportsWithoutExecutingFilters(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            var id = stock.Columns.Add("Id", AccessDataType.Int32);
            model.Queries.Add("AllStock", AccessSelect.All(stock).WhereEqual(id, "WhichId").OrderBy(id));
            stock.Columns.Add("Price", AccessDataType.Currency);
            using var app = model.BuildApplication();
            var design = new AccessDesign("Items").Bind(app.Queries["AllStock"])
                .TextBox("Amount", app.Tables["Stock"].Columns["Price"], 0, 0, 1800, 360);
            app.Forms.Add("Entry", design);
            app.Reports.Add("Listing", design);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var plan = copy.Reports["Listing"].PrepareReport();
            Assert.Equal("AllStock", plan.RecordSource);
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Price"]);
            var row = new AccessRowValues { ["Price"] = 1.2345m };
            var detail = Assert.Single(plan.Evaluate("AllStock", new[] { row }, Culture, Clock));
            Assert.Equal(1.2345m, detail.Values["Amount"]);
            Assert.NotNull(copy.Forms["Entry"].CreateFormPreview("AllStock", row, Culture, Clock));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void SavedSelectBindsOnlyProjectedFieldsAndConsumesSuppliedResults(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = schema.Tables.Add("Stock");
            var item = table.Columns.Add("Item", AccessDataType.ShortText);
            var units = table.Columns.Add("Units", AccessDataType.Int32);
            var region = table.Columns.Add("Region", AccessDataType.Int32);
            schema.Queries.Add("SelectedStock", new AccessSelect(units, item).WhereEqual(region, "WhichRegion"));
            using var app = schema.BuildApplication();
            var fields = app.Tables["Stock"].Columns;
            var query = app.Queries["SelectedStock"];
            AccessDesign Layout() => new AccessDesign("Items").Bind(query)
                .TextBox("Product", fields["Item"], 0, 0, 1200, 360);
            Assert.Throws<ArgumentException>(() => app.Reports.Add("Invalid", Layout().OrderBy(fields["Region"])));
            Assert.Throws<ArgumentException>(() => app.Reports.Add("Invalid", Layout()
                .CalculatedTextBox("Missing", AccessExpression.Parse("=[Region]+1"), 0, 480, 900, 360)));
            var report = app.Reports.Add("Listing", Layout().OrderBy(fields["Units"]));
            Assert.Throws<ArgumentException>(() => report.BindTextBox("Product", fields["Region"]));
            Assert.Throws<ArgumentException>(() => report.SetTextBoxExpression("Product", AccessExpression.Parse("=[Region]")));
            report.EditLayout(d => d.CalculatedTextBox("Pair", AccessExpression.Parse("=[Units]*2"), 0, 480, 900, 360));
            var form = app.Forms.Add("Entry", Layout());
            form.BindTextBox("Product", fields["Units"]);
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var listing = reopened.Reports["Listing"];
            var plan = listing.PrepareReport();
            Assert.True(plan.IsQuery);
            Assert.Equal("SelectedStock", plan.RecordSource);
            Assert.Equal(2, plan.RequiredFields.Count);
            Assert.Contains(reopened.Dependencies, d => d.SourceObjectId == listing.Id && d.Kind == "record-source"
                && d.TargetObjectId == reopened.Queries["SelectedStock"].Id);
            Assert.Contains(reopened.Dependencies, d => d.SourceObjectId == listing.Id && d.Kind == "expression-field"
                && d.TargetObjectId == reopened.Tables["Stock"].Columns["Units"].Id);
            var rows = new[] { new AccessRowValues { ["Item"] = "Pear", ["Units"] = 6 } };
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Stock", rows, Culture, Clock).ToArray());
            var detail = Assert.Single(plan.Evaluate("selectedstock", rows, Culture, Clock));
            Assert.Equal("Pear", detail.Values["Product"]);
            Assert.Equal(12, detail.Values["Pair"]);
            var entry = reopened.Forms["Entry"];
            Assert.Throws<ArgumentException>(() => entry.CreateFormPreview("Stock", rows[0], Culture, Clock));
            Assert.NotNull(entry.CreateFormPreview("SelectedStock", rows[0], Culture, Clock));
        }

        [Fact]
        public void SwitchingAliasesRequiresMappingCalculatedReferencesEvenOnTheSameTable() {
            using var model = AccessDocument.Create();
            var id = model.Tables.Add("Stock").Columns.Add("Id", AccessDataType.Int32);
            model.Queries.Add("Listing", new AccessSelect(id).As(id, "Item number"));
            model.Queries.Add("Revision", new AccessSelect(id).As(id, "New number"));
            using var app = model.BuildApplication();
            var field = app.Tables["Stock"].Columns["Id"];
            var design = new AccessDesign("Items").Bind(app.Queries["Listing"])
                .CalculatedTextBox("Next", AccessExpression.Parse("=[Item number]+1"), 0, 0, 1200, 360);
            var report = app.Reports.Add("Summary", design);
            var revision = app.Queries["Revision"];
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(revision)));
            Assert.Equal("Item number", Assert.Single(report.PrepareReport().RequiredFields).Key);
            report.EditLayout(d => d.Bind(revision, new Dictionary<AccessColumn, AccessColumn> { [field] = field }));
            var plan = report.PrepareReport();
            Assert.Equal("New number", Assert.Single(plan.RequiredFields).Key);
            var row = new AccessRowValues { ["New number"] = 8 };
            Assert.Equal(9, Assert.Single(plan.Evaluate("Revision", new[] { row }, Culture, Clock)).Values["Next"]);
        }

        [Fact]
        public void ActionQueriesCannotSupplyDesignerRecords() {
            using var schema = AccessDocument.Create();
            var id = schema.Tables.Add("Stock").Columns.Add("ItemId", AccessDataType.Int32);
            schema.Queries.Add("RemoveItem", AccessAction.DeleteWhereEqual(id, "WhichItem"));
            using var app = schema.BuildApplication();
            var layout = new AccessDesign("Items");
            Assert.Throws<NotSupportedException>(() => layout.Bind(app.Queries["RemoveItem"]));
            var report = app.Reports.Add("Listing", layout.Bind(app.Tables["Stock"]));
            Assert.False(report.PrepareReport().IsQuery);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void QueryOrderingAndReportKeysShareDateAndCurrencyFields(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = schema.Tables.Add("Stock").Columns;
            var date = fields.Add("Recorded", AccessDataType.DateTime);
            var price = fields.Add("Price", AccessDataType.Currency);
            var projection = new AccessSelect(price, date);
            schema.Queries.Add("CurrentStock", projection.OrderBy(date).ThenBy(price));
            schema.Queries.Add("CombinedStock", new AccessUnion(projection, projection, all: true)
                .OrderByOrdinal(2).ThenBy(price));
            using var app = schema.BuildApplication();
            var source = app.Tables["Stock"].Columns;
            foreach (var name in new[] { "CurrentStock", "CombinedStock" }) {
                var layout = new AccessDesign("Items").Bind(app.Queries[name])
                    .GroupBy(source["Recorded"], 420, 420).OrderBy(source["Price"])
                    .TextBox("UnitPrice", source["Price"], 0, 0, 1200, 360);
                app.Reports.Add(name + "Report", layout);
            }
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            Assert.EndsWith("ORDER BY [Stock].[Recorded], [Stock].[Price];", copy.Queries["CurrentStock"].Sql);
            Assert.EndsWith("ORDER BY 2, [Price];", copy.Queries["CombinedStock"].Sql);
            var rows = new[] {
                new AccessRowValues { ["Recorded"] = Clock, ["Price"] = 1.0001m },
                new AccessRowValues { ["Recorded"] = Clock, ["Price"] = 1.0002m },
                new AccessRowValues { ["Recorded"] = Clock.AddSeconds(1), ["Price"] = 0m }
            };
            foreach (var name in new[] { "CurrentStock", "CombinedStock" }) {
                var plan = copy.Reports[name + "Report"].PrepareReport();
                var sections = plan.Evaluate(name, rows, Culture, Clock).ToArray();
                Assert.Equal(new object?[] { Clock, Clock.AddSeconds(1) },
                    sections.Where(s => s.Section == AccessSection.GroupHeader).Select(s => s.GroupKey));
                Assert.Equal(new object?[] { 1.0001m, 1.0002m, 0m },
                    sections.Where(s => s.Section == AccessSection.Detail).Select(s => s.Values["UnitPrice"]));
            }
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DateCalculationsUseTypedProjectedValuesAndRejectImplicitConversions(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = schema.Tables.Add("Stock");
            var date = stock.Columns.Add("ReceivedOn", AccessDataType.DateTime);
            var batch = stock.Columns.Add("BatchId", AccessDataType.Int32);
            schema.Queries.Add("ItemList", new AccessSelect(date, batch));
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Items").Bind(app.Queries["ItemList"])
                .CalculatedTextBox("DueDate", AccessExpression.Parse(@"=Format(DateAdd(""m"",1,[ReceivedOn]),""yyyy-mm-dd"")"),
                    0, 0, 2400, 360);
            app.Reports.Add("Listing", design);
            design.GroupBy(app.Tables["Stock"].Columns["BatchId"], 480, 480)
                .CalculatedTextBox("BadTotal", AccessExpression.Parse("=Sum([ReceivedOn])"), 0, 0, 900, 360, AccessSection.GroupFooter);
            Assert.Throws<NotSupportedException>(() => app.Reports.Add("Bad", design));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var plan = reopened.Reports["Listing"].PrepareReport();
            Assert.Equal(AccessDataType.DateTime, plan.RequiredFields["ReceivedOn"]);
            object? Due(object? value) => Assert.Single(plan.Evaluate("ItemList",
                new[] { new AccessRowValues { ["ReceivedOn"] = value } }, Culture, Clock)).Values["DueDate"];
            Assert.Equal("2024-02-29", Due(new DateTime(2024, 1, 31)));
            Assert.Equal("", Due(null));
            Assert.Throws<ArgumentException>(() => Due(45292));
            Assert.Throws<NotSupportedException>(() => Due(DateTime.SpecifyKind(Clock, DateTimeKind.Utc)));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ResizingAnOrderedReportKeepsItsSortAndOptionalGrouping(bool grouped) {
            using var app = Create(AccessFileFormat.Accdb);
            var report = app.Reports["Summary"];
            report.EditLayout(d => {
                if (!grouped) d.RemoveGrouping();
                d.OrderBy(app.Tables["Items"].Columns["Units"]);
            });
            report.SetWidth(9000);
            report.SetSectionHeight(AccessSection.Detail, 1800);
            var plan = report.PrepareReport();
            Assert.Equal(9000, plan.Definition.Width);
            Assert.Equal(1800, plan.Definition.Children.Single(c => c.Name == "Detail").Height);
            Assert.Equal(grouped ? "Batch" : null, plan.GroupField);
            Assert.Equal("Units", plan.OrderField);
        }

        private static AccessRowValues Row(int? batch, int? units) =>
            new() { ["batch"] = batch, ["Units"] = units, ["Item"] = "Długopis" };

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReopenedReportStreamsNullAndIntegerGroupsAndSnapshotsItsLayout(AccessFileFormat format) {
            AccessReportPlan plan;
            using (var app = Create(format)) {
                var report = app.Reports["Summary"];
                plan = report.PrepareReport();
                report.SetCaption("Changed", "Title");
                app.Macros.Add("StopReview", AccessMacroAction.StopMacro);
                report.SetEventBinding(AccessEventKind.Open, "StopReview");
                Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            }
            Assert.Equal("Summary", Assert.Single(plan.PageHeader!.Children).Caption);
            Assert.Equal(360, plan.PageFooter!.Height);
            Assert.Equal(3, plan.RequiredFields.Count);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["batch"]);
            Assert.Equal(AccessDataType.ShortText, plan.RequiredFields["Item"]);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Units"]);
            var rows = new[] { Row(null, null), Row(1, 3), Row(1, -2), Row(5, 8) };
            var sections = plan.Evaluate("items", rows, Culture, Clock).ToArray();
            Assert.Equal(new[] { AccessSection.GroupHeader, AccessSection.Detail, AccessSection.GroupFooter,
                AccessSection.GroupHeader, AccessSection.Detail, AccessSection.Detail, AccessSection.GroupFooter,
                AccessSection.GroupHeader, AccessSection.Detail, AccessSection.GroupFooter }, sections.Select(x => x.Section));
            Assert.Null(sections[2].Values["Total"]);
            Assert.Equal(1, sections[2].Values["Records"]);
            Assert.Equal(1, sections[3].Values["Number"]);
            Assert.Equal("Długopis", sections[4].Values["Product"]);
            Assert.Equal(6, sections[4].Values["Doubled"]);
            Assert.Equal(1d, sections[6].Values["Total"]);
            Assert.Equal(2, sections[6].Values["Records"]);
            Assert.Equal(5, sections[9].GroupKey);
            Assert.Equal(8d, sections[9].Values["Total"]);
            Assert.Empty(plan.Evaluate("Items", Array.Empty<AccessRowValues>(), Culture, Clock));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void EditingTextBoxesUpdatesOnlyTheSelectedCalculationsAndRollsBack(AccessFileFormat format) {
            using var app = Create(format);
            var report = app.Reports["Summary"];
            var doubled = AccessExpression.Parse("=[Batch]*2");
            var total = AccessExpression.Parse("=Max([Units])");
            Assert.Throws<ArgumentException>(() => report.SetTextBoxExpression("Product", AccessExpression.Parse("=[Missing]")));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Product", AccessExpression.Parse("=[Item]+1")));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Product", AccessExpression.Parse("=Len(([Batch]))")));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Total", AccessExpression.Parse("=Avg([Item])")));
            using (app.BeginUpdate()) {
                report.SetTextBoxExpression("Total", AccessExpression.Parse("=Min([Item])"));
                var row = Row(3, 5);
                row["Item"] = "Example";
                var draft = report.PrepareReport().Evaluate("Items", new[] { row }, Culture, Clock).ToArray();
                Assert.Equal("Example", draft[2].Values["Total"]);
            }
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Total", doubled));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Doubled", total));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Number", doubled));
            Assert.Throws<ArgumentException>(() => report.SetTextBoxExpression("Title", doubled));
            Assert.Throws<OperationCanceledException>(() => report.SetTextBoxExpression("Doubled", doubled, new CancellationToken(true)));
            report.SetTextBoxExpression("Doubled", AccessExpression.Parse("=[Units]*2"));
            Assert.False(app.IsModified);
            var original = report.Definition;
            using (app.BeginUpdate()) {
                report.SetTextBoxExpression("Product", doubled);
                report.SetTextBoxExpression("Total", total);
                Assert.Contains(app.Dependencies, d => d.Kind == "expression-field" && d.TargetObjectId == app.Tables["Items"].Columns["Batch"].Id);
                var draft = report.PrepareReport().Evaluate("Items", new[] { Row(3, 5), Row(3, 4) }, Culture, Clock).ToArray();
                Assert.Equal(6, draft[1].Values["Product"]);
                Assert.Equal(5, draft[3].Values["Total"]);
            }
            Assert.Same(original, report.Definition);
            Assert.DoesNotContain(app.Dependencies, d => d.Kind == "expression-field" && d.TargetObjectId == app.Tables["Items"].Columns["Batch"].Id);
            report.SetTextBoxExpression("doubled", doubled);
            report.SetTextBoxExpression("Total", total);
            report.BindTextBox("Records", app.Tables["Items"].Columns["Units"]);
            using var file = new MemoryStream();
            app.Save(file);
            file.Position = 0;
            using var loaded = AccessDocument.Load(file);
            var result = loaded.Reports["Summary"].PrepareReport().Evaluate("Items", new[] { Row(3, 5), Row(3, 4) }, Culture, Clock).ToArray();
            Assert.Equal(6, result[1].Values["Doubled"]);
            Assert.Equal(5, result[3].Values["Total"]);
            Assert.Equal(4, result[3].Values["Records"]);
            Assert.Contains(loaded.Dependencies, d => d.Kind == "expression-field" && d.TargetObjectId == loaded.Tables["Items"].Columns["Batch"].Id);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void StructuralEditsPreserveIdentitiesAndRefreshDependenciesAcrossRollbackAndReopen(AccessFileFormat format) {
            using var app = Create(format);
            var report = app.Reports["Summary"];
            var original = report.Definition!;
            byte[] ProductId(AccessDesigner source) => source.Definition!.Children.Single(n => n.Name == "Detail")
                .Children.Single(c => c.Name == "Product").Properties.Single(p => p.NativeCode == 376).Payload.GetBytes();
            byte[] identity = ProductId(report);
            report.EditLayout(_ => { });
            Assert.False(app.IsModified);
            using (app.BeginUpdate()) {
                report.EditLayout(d => d.RemoveGrouping().RemovePageSections().RemoveControl("doubled"));
                Assert.Single(report.Definition!.Children);
                Assert.DoesNotContain(app.Dependencies, d => d.Kind == "group-source" || d.Kind == "expression-field");
                Assert.Equal(identity, ProductId(report));
            }
            Assert.Same(original, report.Definition);
            Assert.Contains(app.Dependencies, d => d.Kind == "group-source");
            report.EditLayout(d => d.RemoveControl("Doubled").CalculatedTextBox("Triple",
                AccessExpression.Parse("=[Units]*3"), 1000, 0, 900, 360));
            report.EditLayout(d => d.RemoveGrouping().RemovePageSections());
            Assert.Equal(identity, ProductId(report));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var restored = loaded.Reports["Summary"];
            Assert.Equal(identity, ProductId(restored));
            var plan = restored.PrepareReport();
            Assert.Null(plan.PageHeader);
            Assert.Null(plan.PageFooter);
            Assert.False(plan.RequiredFields.ContainsKey("Batch"));
            var detail = Assert.Single(plan.Evaluate("Items", new[] { Row(3, 5) }, Culture, Clock));
            Assert.Equal(15, detail.Values["Triple"]);
            Assert.False(detail.Values.ContainsKey("Doubled"));
            Assert.DoesNotContain(loaded.Dependencies, d => d.Kind == "group-source");
            restored.EditLayout(d => d.GroupBy(loaded.Tables["Items"].Columns["Batch"], 400)
                .Label("BatchLabel", "Batch", 0, 0, 1200, 300, AccessSection.GroupHeader));
            Assert.Equal("Batch", restored.PrepareReport().GroupField);
        }

        [Fact]
        public void LayoutEditsBlockReentrancyCancellationAndEventReferences() {
            using var app = Create(AccessFileFormat.Accdb);
            var report = app.Reports["Summary"];
            var original = report.Definition;
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.RemoveControl("Product").RemoveControl("Missing")));
            Assert.Throws<InvalidOperationException>(() => report.EditLayout(d => report.SetCaption("Reentrant")));
            using var stop = new CancellationTokenSource();
            Assert.Throws<OperationCanceledException>(() => report.EditLayout(d => {
                d.RemoveGrouping();
                stop.Cancel();
            }, stop.Token));
            Assert.Same(original, report.Definition);
            Assert.False(app.IsModified);
            var form = app.Forms.Add("Menu", new AccessDesign("Items").Button("Go", "Go", 0, 0, 900, 360));
            form.EditLayout(d => d.RemoveControl("Go").Button("CloseMenu", "Close", 0, 0, 900, 360));
            Assert.Equal("CloseMenu", Assert.Single(Assert.Single(form.Definition!.Children).Children).Name);
            app.Macros.Add("Halt", AccessMacroAction.StopMacro);
            form.SetEventBinding(AccessEventKind.Click, "Halt", "CloseMenu");
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveControl("CloseMenu")));
            Assert.Equal("Halt", form.Definition!.Children.Single().Children.Single().EventBindings.Single().Expression);
            form.SetEventBinding(AccessEventKind.Click, "Unresolved", "CloseMenu");
            bool called = false;
            Assert.Throws<NotSupportedException>(() => report.EditLayout(d => { called = true; d.RemoveControl("Product"); }));
            Assert.False(called);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void LayoutEditsRetainNamedMacrosAndProtectBoundControls(AccessFileFormat format) {
            using var app = Create(format);
            var report = app.Reports["Summary"];
            var columns = app.Tables["Items"].Columns;
            var form = app.Forms.Add("Menu", new AccessDesign("Items")
                .Button("Done", "Done", 0, 0, 900, 360)
                .TextBox("ItemText", columns["Item"], 1000, 0, 900, 360));
            app.Macros.Add("Halt", AccessMacroAction.StopMacro);
            app.Macros.Add("Notify", AccessMacroAction.MessageBox("Ready"));
            form.SetEventBinding(AccessEventKind.Click, "Halt", "Done");
            form.SetEventBinding(AccessEventKind.Click, "Notify", "ItemText");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "Halt", "ItemText");
            report.SetEventBinding(AccessEventKind.Open, "Notify");
            report.SetEventBinding(AccessEventKind.Click, "Halt", "Title");
            Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            long revision = app.Revision;
            Assert.Throws<NotSupportedException>(() => report.EditLayout(d => d.RemovePageSections()));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d =>
                d.RemoveControl("DONE").Button("Done", "Replacement", 0, 0, 900, 360)));
            Assert.Equal(revision, app.Revision);
            using (app.BeginUpdate()) {
                form.SetEventBinding(AccessEventKind.Click, null, "Done");
                form.EditLayout(d => d.RemoveControl("Done"));
                Assert.Single(form.Definition!.Children.Single().Children);
            }
            form.EditLayout(d => d.Label("NewLabel", "Added", 2000, 0, 900, 360));
            report.EditLayout(d => d.RemoveGrouping());
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var controls = reopened.Forms["Menu"].Definition!.Children.Single().Children;
            Assert.Equal("Added", controls.Single(c => c.Name == "NewLabel").Caption);
            Assert.Equal("Halt", Assert.Single(controls.Single(c => c.Name == "Done").EventBindings).Expression);
            var bindings = controls.Single(c => c.Name == "ItemText").EventBindings;
            Assert.Equal("Notify", bindings.Single(b => b.Name == "Click").Expression);
            Assert.Equal("Halt", bindings.Single(b => b.Name == "AfterUpdate").Expression);
            var summary = reopened.Reports["Summary"].Definition!;
            Assert.Equal("Notify", Assert.Single(summary.EventBindings).Expression);
            Assert.DoesNotContain(summary.Children, c => c.GroupSource != null);
            Assert.Equal("Halt", Assert.Single(summary.Children.Single(c => c.Name == "PageHeaderSection")
                .Children.Single().EventBindings).Expression);
        }

        [Fact]
        public void UnknownControlExpressionBlocksReplacementAndRebinding() {
            using var app = Create(AccessFileFormat.Accdb);
            using var file = new MemoryStream();
            app.Save(file);
            byte[] data = file.ToArray();
            // Same-length unsupported expression in the synthetic designer, without changing record offsets.
            byte[] current = System.Text.Encoding.Unicode.GetBytes("=[Units]*2");
            byte[] unknown = System.Text.Encoding.Unicode.GetBytes("=Unknown()");
            Assert.Equal(current.Length, unknown.Length);
            int offset = data.AsSpan().IndexOf(current);
            Assert.True(offset >= 0);
            unknown.CopyTo(data, offset);
            using var input = new MemoryStream(data);
            using var loaded = AccessDocument.Load(input);
            var report = loaded.Reports["Summary"];
            var text = report.Definition!.Children.Single(n => n.Name == "Detail").Children.Single(n => n.Name == "Doubled");
            Assert.Equal("=Unknown()", text.ControlSource);
            Assert.Throws<NotSupportedException>(() => report.BindTextBox("Doubled", loaded.Tables["Items"].Columns["Units"]));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Doubled", AccessExpression.Parse("=[Units]*3")));
            Assert.False(loaded.IsModified);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void CalculatedArgumentsUseTheCurrentGroupAndTrackBothInputColumns(AccessFileFormat format) {
            using var app = Create(format);
            var report = app.Reports["Summary"];
            report.SetTextBoxExpression("Total", AccessExpression.Parse("=Sum([Units]*[Batch])"));
            Assert.Contains(app.Dependencies, d => d.Kind == "expression-field" && d.TargetObjectId == app.Tables["Items"].Columns["Batch"].Id);
            Assert.Throws<ArgumentException>(() => report.SetTextBoxExpression("Total", AccessExpression.Parse("=Sum([Units]*[Missing])")));
            Assert.Throws<NotSupportedException>(() => report.SetTextBoxExpression("Doubled", AccessExpression.Parse("=Sum([Units]*2)")));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var plan = loaded.Reports["Summary"].PrepareReport();
            var rows = new[] { Row(null, 3), Row(2, 4), Row(2, -1), Row(3, 5), Row(3, null) };
            var totals = plan.Evaluate("Items", rows, Culture, Clock).Where(s => s.Section == AccessSection.GroupFooter)
                .Select(s => s.Values["Total"]);
            Assert.Equal(new object?[] { null, 6d, 15d }, totals);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReportTextKeysUseNativeWeightsAndKeepTheFirstSpelling(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Items").Columns;
            fields.Add("Region", AccessDataType.ShortText, 32);
            fields.Add("Product", AccessDataType.ShortText, 32);
            using var app = model.BuildApplication();
            var columns = app.Tables["Items"].Columns;
            app.Reports.Add("Listing", new AccessDesign("Items", 3600, 420)
                .GroupBy(columns["Region"], 420, 420)
                .OrderBy(columns["Product"])
                .TextBox("Heading", columns["Region"], 0, 0, 1800, 360, AccessSection.GroupHeader)
                .TextBox("LabelText", columns["Product"], 0, 0, 1800, 360)
                .CalculatedTextBox("Lowest", AccessExpression.Parse("=Min([Product])"), 1800, 0, 900, 360, AccessSection.GroupFooter)
                .CalculatedTextBox("Highest", AccessExpression.Parse("=Max([Product])"), 2700, 0, 900, 360, AccessSection.GroupFooter)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Count(*)"), 0, 0, 1800, 360, AccessSection.GroupFooter));
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var plan = copy.Reports["Listing"].PrepareReport();
            AccessRowValues Row(string? region, string? product) => new() { ["Region"] = region, ["Product"] = product };
            AccessReportSection[] Evaluate(params AccessRowValues[] rows) =>
                plan.Evaluate("Items", rows, new CultureInfo("tr-TR"), Clock).ToArray();
            var sections = Evaluate(Row(null, "Z"), Row("_", "B"), Row("1", "A"), Row("i ", null),
                Row("I", "A A"), Row("i", "A_"), Row("I", "a1"), Row("i", "AA"), Row("J", "0"));
            var headers = sections.Where(s => s.Section == AccessSection.GroupHeader).ToArray();
            Assert.Equal(new object?[] { null, "_", "1", "i ", "J" }, headers.Select(h => h.GroupKey));
            Assert.Equal("i ", headers[3].Values["Heading"]);
            var footer = sections.Where(s => s.Section == AccessSection.GroupFooter).ElementAt(3);
            Assert.Equal("A A", footer.Values["Lowest"]);
            Assert.Equal("AA", footer.Values["Highest"]);
            Assert.Equal(new object?[] { 1, 1, 1, 5, 1 },
                sections.Where(s => s.Section == AccessSection.GroupFooter).Select(s => s.Values["Total"]));
            var first = Row("I ", "AA");
            var mixed = new[] { first, Row("1", "A"), Row("i", "aa "), Row("_", "B"), Row("I", "a1"), Row("i", null) };
            var ordered = plan.SortRows(mixed, maxRows: 6);
            first["Product"] = "Changed";
            Assert.Equal(new object?[] { "B", "A", null, "a1", "AA", "aa " },
                plan.Evaluate("Items", ordered, Culture, Clock).Where(s => s.Section == AccessSection.Detail)
                    .Select(s => s.Values["LabelText"]));
            Assert.Throws<InvalidOperationException>(() => plan.SortRows(mixed, maxRows: 5));
            Assert.Throws<ArgumentOutOfRangeException>(() => plan.SortRows(mixed, maxRows: 0));
            Assert.Throws<NotSupportedException>(() => plan.SortRows(new[] { Row("Łódź", null) }, 1));
            using var cancel = new CancellationTokenSource();
            IEnumerable<AccessRowValues> CancelAfterLastRow() {
                yield return first;
                cancel.Cancel();
            }
            Assert.Throws<OperationCanceledException>(() => plan.SortRows(CancelAfterLastRow(), 1, cancel.Token));
            Assert.Throws<ArgumentException>(() => Evaluate(Row("1", "A"), Row("_", "B")));
            Assert.Throws<ArgumentException>(() => Evaluate(Row("i", "2"), Row("I ", "1")));
            Assert.Throws<NotSupportedException>(() => Evaluate(Row("Łódź", null)));
            Assert.Throws<NotSupportedException>(() => Evaluate(Row("A", "B"), Row("B", "\u0003Directory")));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DetailOrderingSurvivesReopenAndRestartsAtEachGroup(AccessFileFormat format) {
            using var app = Create(format);
            var report = app.Reports["Summary"];
            var columns = app.Tables["Items"].Columns;
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.OrderBy(columns["Batch"])));
            using (app.BeginUpdate()) {
                report.EditLayout(d => d.OrderBy(columns["Item"]));
                Assert.Equal("Item", report.PrepareReport().OrderField);
            }
            Assert.Null(report.PrepareReport().OrderField);
            Assert.Throws<ArgumentException>(() => app.Forms.Add("Invalid", new AccessDesign("Items").OrderBy(columns["Units"])));
            report.EditLayout(d => d.OrderBy(columns["Units"]));
            Assert.Contains(app.Dependencies, d => d.Kind == "order-source" && d.TargetObjectId == columns["Units"].Id);
            report.SetTextBoxExpression("Total", AccessExpression.Parse("=Sum([Units]*2)"));
            using var file = new MemoryStream();
            app.Save(file);
            file.Position = 0;
            using var loaded = AccessDocument.Load(file);
            var ordered = loaded.Reports["Summary"];
            var plan = ordered.PrepareReport();
            Assert.Equal("Units", plan.OrderField);
            Assert.Equal("Batch", plan.GroupField);
            var rows = new[] { Row(null, null), Row(null, 2), Row(1, -3), Row(1, 0), Row(2, null), Row(2, 1) };
            var totals = plan.Evaluate("Items", rows, Culture, Clock).Where(s => s.Section == AccessSection.GroupFooter);
            Assert.Equal(new object?[] { 4d, -6d, 2d }, totals.Select(s => s.Values["Total"]));
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Items", new[] { Row(1, 2), Row(1, 1) }, Culture, Clock).ToArray());
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Items", new[] { Row(null, 1), Row(null, null) }, Culture, Clock).ToArray());
            ordered.EditLayout(d => d.RemoveGrouping());
            var flat = ordered.PrepareReport();
            Assert.Null(flat.GroupField);
            Assert.Equal("Units", flat.OrderField);
            Assert.Throws<ArgumentException>(() => flat.Evaluate("Items", rows, Culture, Clock).ToArray());
            ordered.EditLayout(d => d.RemoveOrdering());
            Assert.DoesNotContain(loaded.Dependencies, d => d.Kind == "order-source");
            Assert.Equal(rows.Length, ordered.PrepareReport().Evaluate("Items", rows, Culture, Clock).Count());
        }

        [Fact]
        public void UngroupedReportsBindCallerValuesAndRejectUnresolvedOrInteractiveLayouts() {
            using var app = Create(AccessFileFormat.Accdb);
            var unbound = app.Reports.Add("NoData", new AccessDesign("Empty"));
            Assert.Throws<NotSupportedException>(() => unbound.PrepareReport());
            var layout = new AccessDesign("Products").Label("Title", "Product", 0, 0, 900, 360)
                .TextBox("Product", app.Tables["Items"].Columns["Item"], 1000, 0, 900, 360);
            var plan = app.Reports.Add("Products", layout).PrepareReport();
            var detail = Assert.Single(plan.Evaluate("Items", new[] { new AccessRowValues { ["Item"] = "Pear" } }, Culture, Clock));
            Assert.Equal(AccessSection.Detail, detail.Section);
            Assert.Equal("Product", detail.Values["Title"]);
            Assert.Equal("Pear", detail.Values["Product"]);
            layout.Button("Run", "Run", 2000, 0, 900, 360);
            var interactive = app.Reports.Add("Interactive", layout);
            Assert.Throws<NotSupportedException>(() => interactive.PrepareReport());
        }

        [Fact]
        public void RejectsWrongSourcesUnsortedOrMissingValuesAndCancelsBeforeReadingAhead() {
            using var app = Create(AccessFileFormat.Accdb);
            var plan = app.Reports["Summary"].PrepareReport();
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Other", Array.Empty<AccessRowValues>(), Culture, Clock).ToArray());
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Items", new[] { Row(2, 1), Row(null, 2) }, Culture, Clock).ToArray());
            var invalid = Row(1, 1);
            invalid["Units"] = "1";
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Items", new[] { invalid }, Culture, Clock).ToArray());
            invalid.Remove("Units");
            Assert.Throws<KeyNotFoundException>(() => plan.Evaluate("Items", new[] { invalid }, Culture, Clock).ToArray());
            IEnumerable<AccessRowValues> Rows() {
                yield return Row(2, 3);
                throw new InvalidOperationException("Read past cancellation.");
            }
            using var stop = new CancellationTokenSource();
            using var reader = plan.Evaluate("Items", Rows(), Culture, Clock, stop.Token).GetEnumerator();
            Assert.True(reader.MoveNext());
            Assert.True(reader.MoveNext());
            stop.Cancel();
            Assert.Throws<OperationCanceledException>(() => reader.MoveNext());
        }
    }
}
