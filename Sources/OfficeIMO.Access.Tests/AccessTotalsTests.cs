using System.Globalization;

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
            var grouped = AccessTotals.GroupBy(key).Sum(amount, "Revenue");
            var query = model.Queries.Add("Monthly", grouped.Count(id, "Entries"));
            Assert.Throws<ArgumentException>(() => fields.Add("revenue", AccessDataType.Int32));
            Assert.Throws<NotSupportedException>(() => fields.Remove("Amount"));
            key.Rename("Period");
            string expected = "SELECT [Orders].[Period], Sum([Orders].[Amount]) AS [Revenue], Count([Orders].[OrderId]) AS [Entries]\nFROM [Orders]\nGROUP BY [Orders].[Period];";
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
            Assert.Throws<NotSupportedException>(() => new AccessDesign("Summary").Bind(loaded));
            loaded.Replace(AccessTotals.GroupBy(source["Period"]).Sum(source["Amount"], "Revenue").Count(source["OrderId"], "Entries"));
            using var saved = new MemoryStream();
            db.Save(saved);
            saved.Position = 0;
            using var reloaded = AccessDocument.Load(saved);
            Assert.Equal(expected, reloaded.Queries["Monthly"].Sql);

            using var app = model.BuildApplication();
            source = app.Tables["Orders"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Summary", 7200, 500).Bind(app.Queries["Monthly"])
                .TextBox("Total", source["Amount"], 0, 0, 1500, 360)
                .TextBox("Number", source["OrderId"], 1600, 0, 1500, 360));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Equal(expected, copy.Queries["Monthly"].Sql);
            var plan = copy.Reports["Summary"].PrepareReport();
            Assert.Equal(AccessDataType.Currency, plan.RequiredFields["Revenue"]);
            Assert.Equal(AccessDataType.Int32, plan.RequiredFields["Entries"]);
            var rows = new[] { new AccessRowValues { ["Revenue"] = 17.50m, ["Entries"] = 2 } };
            var detail = Assert.Single(plan.Evaluate("Monthly", rows, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)));
            Assert.Equal(17.50m, detail.Values["Total"]);
            Assert.Equal(2, detail.Values["Number"]);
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
            Assert.Throws<ArgumentException>(() => valid.Count(price, "REVENUE"));
            Assert.Throws<ArgumentException>(() => valid.Count(price, "Period"));
            Assert.Equal(sql, query.Sql);
        }
    }
}
