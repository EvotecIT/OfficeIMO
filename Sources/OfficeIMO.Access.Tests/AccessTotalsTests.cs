using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessTotalsTests {
        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void TotalsSurviveReplacementRollbackAndReportBinding(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Orders").Columns;
            var key = fields.Add("MonthNo", AccessDataType.Int32);
            var amount = fields.Add("Amount", AccessDataType.Currency);
            var id = fields.AddAutoNumber("OrderId");
            var grouped = AccessTotals.GroupBy(key).Sum(amount, "Revenue")
                .Min(amount, "Lowest").Max(amount, "Highest");
            var query = model.Queries.Add("Monthly", grouped.Count(id, "Entries"));
            Assert.Throws<ArgumentException>(() => fields.Add("revenue", AccessDataType.Int32));
            Assert.Throws<NotSupportedException>(() => fields.Remove("Amount"));
            key.Rename("Period");
            string expected = "SELECT [Orders].[Period], Sum([Orders].[Amount]) AS [Revenue], Min([Orders].[Amount]) AS [Lowest], Max([Orders].[Amount]) AS [Highest], Count([Orders].[OrderId]) AS [Entries]\nFROM [Orders]\nGROUP BY [Orders].[Period];";
            Assert.Equal(expected, query.Sql);
            using var initial = new MemoryStream();
            model.Save(initial);
            initial.Position = 0;
            using var db = AccessDocument.Load(initial);
            var loaded = db.Queries["Monthly"];
            Assert.Equal(expected, loaded.Sql);
            var source = db.Tables["Orders"].Columns;
            var changed = AccessTotals.GroupBy(source["Period"]).Count(source["Amount"], "Priced");
            using (db.BeginUpdate()) {
                loaded.Replace(changed);
                Assert.Contains("Count([Orders].[Amount]) AS [Priced]", loaded.Sql);
            }
            Assert.Equal(expected, loaded.Sql);
            loaded.Replace(changed.Sum(source["Amount"], "Gross"));
            var repeated = new AccessDesign("Summary").Bind(loaded);
            Assert.Throws<ArgumentException>(() => repeated.TextBox("Ambiguous", source["Amount"], 0, 0, 1000, 360));
            Assert.Throws<ArgumentException>(() => repeated.TextBox("Unknown", "Amount", 0, 0, 1000, 360));
            Assert.Throws<ArgumentException>(() => repeated.OrderBy(source["Amount"]));
            Assert.Throws<ArgumentException>(() => repeated.GroupBy(source["Amount"], 360));
            loaded.Replace(AccessTotals.GroupBy(source["Period"]).Sum(source["Amount"], "Revenue")
                .Min(source["Amount"], "Lowest").Max(source["Amount"], "Highest").Count(source["OrderId"], "Entries"));
            using var saved = new MemoryStream();
            db.Save(saved);
            saved.Position = 0;
            using var reloaded = AccessDocument.Load(saved);
            Assert.Equal(expected, reloaded.Queries["Monthly"].Sql);

            using var app = model.BuildApplication();
            source = app.Tables["Orders"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Summary", 7200, 500).Bind(app.Queries["Monthly"])
                .TextBox("Total", "Revenue", 0, 0, 1500, 360)
                .TextBox("Low", "Lowest", 3200, 0, 1500, 360)
                .TextBox("High", "Highest", 4800, 0, 1500, 360)
                .TextBox("Number", source["OrderId"], 1600, 0, 1500, 360));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Equal(expected, copy.Queries["Monthly"].Sql);
            var plan = copy.Reports["Summary"].PrepareReport();
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Revenue"]);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Entries"]);
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Lowest"]);
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Highest"]);
            var rows = new[] { new AccessRowValues {
                ["Revenue"] = 17.50m, ["Entries"] = 2, ["Lowest"] = -2.5001m, ["Highest"] = 20.0001m
            } };
            var detail = Assert.Single(plan.Evaluate("Monthly", rows, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)));
            Assert.Equal(17.50m, detail.Values["Total"]);
            Assert.Equal(-2.5001m, detail.Values["Low"]);
            Assert.Equal(20.0001m, detail.Values["High"]);
            Assert.Equal(2, detail.Values["Number"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void NamedBindingsRequireTheSameOutputAndSupportExplicitRetargeting(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var orders = model.Tables.Add("Orders");
            var period = orders.Columns.Add("Period", AccessDataType.Int32);
            var amount = orders.Columns.Add("Amount", AccessDataType.Currency);
            var group = AccessTotals.GroupBy(period);
            model.Queries.Add("Gross", group.Sum(amount, "Revenue"));
            model.Queries.Add("Counts", group.Count(amount, "Revenue"));
            model.Queries.Add("Both", group.Sum(amount, "Revenue").Count(amount, "Priced"));
            using var app = model.BuildApplication();
            var implicitRevenue = new AccessDesign("Totals").Bind(app.Queries["Gross"])
                .TextBox("ValueBox", app.Tables["Orders"].Columns["Amount"], 0, 0, 1500, 360);
            Assert.Throws<InvalidOperationException>(() => implicitRevenue.Bind(app.Tables["Orders"]));
            Assert.Throws<ArgumentException>(() => implicitRevenue.Bind(app.Queries["Counts"]));
            var totals = app.Reports.Add("Totals", implicitRevenue);
            Assert.Equal(AccessDataType.Currency, totals.PrepareReport().RequiredFields["Revenue"]);
            var design = new AccessDesign("Summary").Bind(app.Queries["Gross"])
                .TextBox("ValueBox", "Revenue", 0, 0, 1500, 360);
            Assert.Throws<ArgumentException>(() => design.Bind(app.Queries["Counts"]));
            Assert.Throws<InvalidOperationException>(() => design.Bind(app.Tables["Orders"]));
            app.Reports.Add("Original", design);
            var report = app.Reports.Add("Summary", design.Bind(app.Queries["Both"]));
            var form = app.Forms.Add("Entry", new AccessDesign("Entry")
                .TextBox("AmountBox", app.Tables["Orders"].Columns["Amount"], 0, 0, 1500, 360));
            Assert.Throws<InvalidOperationException>(() => form.BindTextBox("AmountBox", "Revenue"));
            Assert.Throws<ArgumentException>(() => report.BindTextBox("ValueBox", app.Tables["Orders"].Columns["Amount"]));
            Assert.Throws<ArgumentException>(() => report.BindTextBox("ValueBox", "Missing"));
            Assert.Throws<OperationCanceledException>(() => report.BindTextBox("ValueBox", "Priced", new CancellationToken(true)));
            using (app.BeginUpdate()) {
                report.BindTextBox("ValueBox", "priced");
                Assert.Equal(AccessDataType.Int32, report.PrepareReport().RequiredFields["Priced"]);
            }
            Assert.Equal(AccessDataType.Currency, report.PrepareReport().RequiredFields["Revenue"]);
            report.BindTextBox("ValueBox", "priced");
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var original = reopened.Reports["Original"];
            Assert.Throws<ArgumentException>(() => original.EditLayout(d => d.Bind(reopened.Queries["Counts"])));
            Assert.Equal(AccessDataType.Currency, original.PrepareReport().RequiredFields["Revenue"]);
            var plan = reopened.Reports["Summary"].PrepareReport();
            Assert.Equal("Priced", Assert.Single(plan.RequiredFields).Key);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Priced"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void RepeatedAggregateInputsBindByOutputAcrossSaveAndLayoutEdit(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Orders").Columns;
            var key = fields.Add("Period", AccessDataType.Int32);
            var amount = fields.Add("Amount", AccessDataType.Currency);
            model.Queries.Add("Monthly", AccessTotals.GroupBy(key).Sum(amount, "Revenue").Count(amount, "Priced"));
            using var app = model.BuildApplication();
            var design = new AccessDesign("Summary", 7200, 500).Bind(app.Queries["Monthly"])
                .TextBox("Total", "revenue", 0, 0, 1500, 360)
                .TextBox("Number", "Priced", 1600, 0, 1500, 360)
                .CalculatedTextBox("PlusOne", AccessExpression.Parse("=[Priced]+1"), 3200, 0, 1500, 360);
            Assert.Throws<InvalidOperationException>(() => design.Bind(app.Tables["Orders"]));
            app.Forms.Add("Overview", design);
            app.Reports.Add("Summary", design);
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var report = copy.Reports["Summary"];
            report.EditLayout(d => d.TextBox("MonthNumber", copy.Tables["Orders"].Columns["Period"], 4800, 0, 1500, 360));
            var plan = report.PrepareReport();
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Revenue"]);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Priced"]);
            var rows = new[] { new AccessRowValues { ["Revenue"] = 17.50m, ["Priced"] = 2, ["Period"] = 1 } };
            var detail = Assert.Single(plan.Evaluate("Monthly", rows, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)));
            Assert.Equal(17.50m, detail.Values["Total"]);
            Assert.Equal(2, detail.Values["Number"]);
            Assert.Equal(3, detail.Values["PlusOne"]);
            Assert.Equal(1, detail.Values["MonthNumber"]);
            var preview = copy.Forms["Overview"].CreateFormPreview("Monthly",
                new AccessRowValues { ["Revenue"] = 17.50m, ["Priced"] = 2 }, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1));
            var text = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(preview))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            Assert.Equal(new[] { 17.50m.ToString("C", CultureInfo.InvariantCulture), "2", "3" }, text);
            var controls = copy.Forms["Overview"].Definition!.Children.Single(c => c.Name == "Detail").Children;
            Assert.Equal("Revenue", controls.Single(c => c.Name == "Total").ControlSource);
            Assert.Equal("Priced", controls.Single(c => c.Name == "Number").ControlSource);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AggregateAliasesGroupAndSortIndependentlyAcrossEdits(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Orders").Columns;
            var period = fields.Add("Period", AccessDataType.Int32);
            var amount = fields.Add("Amount", AccessDataType.Currency);
            model.Queries.Add("Monthly", AccessTotals.GroupBy(period).Sum(amount, "Revenue").Count(amount, "Priced"));
            using var app = model.BuildApplication();
            var design = new AccessDesign("Summary", 7200, 500).Bind(app.Queries["Monthly"])
                .GroupBy("priced", 420, 420, AccessGroupKeepTogether.WholeGroup)
                .TextBox("MonthNumber", app.Tables["Orders"].Columns["Period"], 0, 0, 1500, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Revenue])"), 0, 0, 1500, 360, AccessSection.GroupFooter);
            Assert.Throws<ArgumentException>(() => design.OrderBy("PRICED"));
            Assert.Throws<ArgumentException>(() => design.OrderBy("Amount"));
            Assert.Throws<InvalidOperationException>(() => design.Bind(app.Tables["Orders"]));
            app.Reports.Add("Summary", design.OrderBy("revenue"));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var report = copy.Reports["Summary"];
            var plan = report.PrepareReport();
            Assert.Equal("Priced", plan.GroupField);
            Assert.Equal("Revenue", plan.OrderField);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Priced"]);
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Revenue"]);
            Assert.Equal(AccessGroupKeepTogether.WholeGroup, plan.KeepTogether);
            var target = copy.Tables["Orders"].Columns["Amount"].Id;
            Assert.Contains(copy.Dependencies, d => d.SourceObjectId == report.Id && d.Kind == "group-source" &&
                d.Reference == "Priced" && d.TargetObjectId == target);
            Assert.Contains(copy.Dependencies, d => d.SourceObjectId == report.Id && d.Kind == "order-source" &&
                d.Reference == "Revenue" && d.TargetObjectId == target);
            AccessRowValues Row(int month, int count, decimal sum) =>
                new() { ["Period"] = month, ["Priced"] = count, ["Revenue"] = sum };
            decimal[] Totals(params AccessRowValues[] rows) => plan.Evaluate("Monthly", rows, CultureInfo.InvariantCulture,
                new DateTime(2026, 1, 1)).Where(s => s.Section == AccessSection.GroupFooter)
                .Select(s => (decimal)s.Values["Total"]!).ToArray();
            Assert.Equal(new[] { 15m, 2m }, Totals(Row(1, 1, 5m), Row(2, 1, 10m), Row(3, 2, 2m)));
            Assert.Throws<ArgumentException>(() => Totals(Row(1, 1, 10m), Row(2, 1, 5m)));
            Assert.Throws<ArgumentException>(() => Totals(Row(1, 2, 5m), Row(2, 1, 10m)));
            using (copy.BeginUpdate()) {
                report.EditLayout(d => d.RemoveGrouping().RemoveOrdering().OrderBy("Priced").GroupBy("Revenue", 420));
                Assert.Equal("Revenue", report.PrepareReport().GroupField);
                Assert.Equal("Priced", report.PrepareReport().OrderField);
            }
            Assert.Equal("Priced", report.PrepareReport().GroupField);
            Assert.Equal("Revenue", report.PrepareReport().OrderField);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void OutputMapMovesRepeatedColumnsAndPreservesPagination(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Orders").Columns;
            var period = fields.Add("Period", AccessDataType.Int32);
            var amount = fields.Add("Amount", AccessDataType.Currency);
            var archive = model.Tables.Add("Archive").Columns;
            var month = archive.Add("MonthNo", AccessDataType.Int32);
            var price = archive.Add("Price", AccessDataType.Currency);
            model.Queries.Add("Monthly", AccessTotals.GroupBy(period).Sum(amount, "Revenue").Count(amount, "Priced"));
            model.Queries.Add("History", AccessTotals.GroupBy(month).Sum(price, "Gross").Count(price, "Entries"));
            using var app = model.BuildApplication();
            var design = new AccessDesign("Summary", 7200, 500).Bind(app.Queries["Monthly"])
                .GroupBy("Priced", 420, 420).OrderBy("Revenue").PageSections(360, 360)
                .CalculatedTextBox("Sheet", AccessExpression.Parse("=[Page]"), 0, 0, 1200, 360, AccessSection.PageHeader)
                .CalculatedTextBox("Sheets", AccessExpression.Parse("=[Pages]"), 0, 0, 1200, 360, AccessSection.PageFooter)
                .TextBox("ValueBox", "Revenue", 0, 0, 1600, 360)
                .CalculatedTextBox("CaptionText", AccessExpression.Parse(@"=""[Priced] "" & [Priced]"), 1800, 0, 2000, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Revenue])"), 0, 0, 1500, 360, AccessSection.GroupFooter);
            var report = app.Reports.Add("Summary", design);
            var history = app.Queries["History"];
            var map = new Dictionary<string, string> { ["priced"] = "entries" };
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(history, map)));
            map["Revenue"] = "Entries";
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(history, map)));
            map["priced"] = "Gross";
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(history, map)));
            Assert.Equal("Monthly", report.PrepareReport().RecordSource);
            map["priced"] = "entries";
            map["Revenue"] = "GROSS";
            using (app.BeginUpdate()) {
                report.EditLayout(d => d.Bind(history, map));
                Assert.Equal("Entries", report.PrepareReport().GroupField);
            }
            Assert.Equal("Priced", report.PrepareReport().GroupField);
            report.EditLayout(d => d.Bind(history, map));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = copy.Reports["Summary"];
            var plan = saved.PrepareReport();
            Assert.Equal("Entries", plan.GroupField);
            Assert.Equal("Gross", plan.OrderField);
            var rows = new[] { new AccessRowValues { ["Entries"] = 2, ["Gross"] = 17.50m } };
            var page = Assert.Single(plan.Paginate("History", rows, CultureInfo.InvariantCulture,
                new DateTime(2026, 1, 1), new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360)));
            var values = page.Sections.SelectMany(s => s.Content.Values).ToDictionary(p => p.Key, p => p.Value);
            Assert.Equal(1, values["Sheet"]);
            Assert.Equal(1, values["Sheets"]);
            Assert.Equal(17.50m, values["Total"]);
            Assert.Equal(17.50m, values["ValueBox"]);
            Assert.Equal("[Priced] 2", values["CaptionText"]);
            Assert.DoesNotContain(copy.Dependencies, d => d.SourceObjectId == saved.Id &&
                d.TargetObjectId == copy.Tables["Orders"].Columns["Amount"].Id);
            saved.EditLayout(d => d.Bind(copy.Tables["Archive"], new Dictionary<string, string> {
                ["Entries"] = "MonthNo", ["Gross"] = "Price"
            }));
            Assert.Equal("MonthNo", saved.PrepareReport().GroupField);
            Assert.Equal("Price", saved.PrepareReport().OrderField);
        }

        [Fact]
        public void MappingAnAliasedYesNoOutputKeepsTheCheckBoxBinding() {
            using var model = AccessDocument.Create();
            model.Tables.Add("Customers").Columns.Add("Active", AccessDataType.Boolean);
            var current = model.Tables.Add("Archive").Columns.Add("CurrentFlag", AccessDataType.Boolean);
            model.Queries.Add("Listing", new AccessSelect(current).As(current, "Enabled"));
            using var app = model.BuildApplication();
            var form = app.Forms.Add("Editor", new AccessDesign("Customers")
                .CheckBox("ActiveBox", app.Tables["Customers"].Columns["Active"], 0, 0, 360, 360));
            form.EditLayout(d => d.Bind(app.Queries["Listing"], new Dictionary<string, string> { ["Active"] = "Enabled" }));
            var box = form.Definition!.Children.Single(section => section.Name == "Detail").Children.Single();
            Assert.Equal("Enabled", box.ControlSource);
            var row = new AccessRowValues { ["Enabled"] = true };
            Assert.NotEmpty(form.CreateFormPreview("Listing", row, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)).Elements);
        }

        [Fact]
        public void InvalidAggregatesCannotChangeTheSavedDefinition() {
            using var db = AccessDocument.Create();
            var fields = db.Tables.Add("Orders").Columns;
            var key = fields.Add("Period", AccessDataType.Int32);
            var price = fields.Add("Price", AccessDataType.Currency);
            var other = db.Tables.Add("Other").Columns.Add("Amount", AccessDataType.Currency);
            var group = AccessTotals.GroupBy(key);
            var valid = group.Sum(price, "Revenue");
            var query = db.Queries.Add("Monthly", valid);
            string sql = query.Sql;
            Assert.Throws<ArgumentException>(() => query.Replace(group));
            Assert.Throws<ArgumentException>(() => valid.Sum(other, "Total"));
            Assert.Throws<ArgumentException>(() => valid.Sum(key, "Total"));
            Assert.Throws<ArgumentException>(() => valid.Min(key, "Low"));
            Assert.Throws<ArgumentException>(() => valid.Max(other, "High"));
            Assert.Throws<ArgumentException>(() => valid.Count(price, "REVENUE"));
            Assert.Throws<ArgumentException>(() => valid.Count(price, "Period"));
            Assert.Equal(sql, query.Sql);
        }
    }
}
