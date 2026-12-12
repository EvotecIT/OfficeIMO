using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    public sealed partial class AccessSelectTests {
        [Theory]
        [InlineData("Joined.mdb.gz")]
        [InlineData("Joined.accdb.gz")]
        public void DaoJoinCanBeReplacedAndRolledBackWithoutRewritingItsSibling(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var db = AccessDocument.Load(input);
            var customers = db.Tables["Customers"].Columns;
            var item = db.Tables["Other"].Columns["ItemId"];
            var query = db.Queries["ByName"];
            var sibling = db.Queries["AddedLookup"];
            var original = query.Sql;
            Assert.Contains("INNER JOIN [Other] ON [Customers].[CustomerId] = [Other].[ItemId]", original);
            Assert.Contains("[Other].[ItemId] AS [Product]", original);
            var id = db.Catalog[query.Name].NativeId;
            var replacement = new AccessInnerJoin(item, customers["CustomerId"], item, customers["Price"]);
            using (db.BeginUpdate()) {
                query.Replace(replacement);
                Assert.Equal(sibling.Sql, query.Sql);
            }
            Assert.Equal(original, query.Sql);
            query.Replace(replacement);
            query.Rename("Revised");
            using var output = new MemoryStream();
            db.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = copy.Queries["Revised"];
            Assert.Equal(id, copy.Catalog[saved.Name].NativeId);
            Assert.Equal(sibling.Sql, saved.Sql);
            Assert.Equal(sibling.NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray(),
                copy.Queries[sibling.Name].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray());
            Assert.Equal(new Guid?[] { copy.Tables["Other"].Id, copy.Tables["Customers"].Id },
                copy.Dependencies.Where(d => d.SourceObjectId == saved.Id && d.Kind == "query-table").Select(d => d.TargetObjectId));
            copy.Queries.Remove(saved.Name);
            Assert.DoesNotContain(copy.Dependencies, d => d.SourceObjectId == saved.Id);
        }

        [Theory]
        [InlineData("Joined.mdb.gz")]
        [InlineData("Joined.accdb.gz")]
        public void UnknownJoinFlagStaysOpaqueAndBlocksBinding(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var original = AccessDocument.Load(input);
            var record = original.Queries["ByName"].NativeRecords.Single(r => r.Attribute == 7).NativeBytes.GetBytes();
            var bytes = input.ToArray();
            int offset = bytes.AsSpan().IndexOf(record);
            Assert.True(offset >= 0);
            Assert.Equal(offset, bytes.AsSpan().LastIndexOf(record));
            // MSysQueries.Flag follows the column count, ObjectId and Attribute.
            bytes[offset + 7] = 127;
            using var copy = AccessDocument.Load(new MemoryStream(bytes));
            var query = copy.Queries["ByName"];
            Assert.Equal((short)127, query.NativeRecords.Single(r => r.Attribute == 7).Flag);
            Assert.False(query.HasSql);
            Assert.Throws<NotSupportedException>(() => new AccessDesign("Example").Bind(query));
            Assert.Throws<NotSupportedException>(() => query.Rename("Invalid"));
            using var output = new MemoryStream();
            copy.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void JoinedFormsAndReportsResolveDuplicateNamesByColumnIdentity(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var groups = schema.Tables.Add("Groups").Columns;
            var id = groups.Add("Id", AccessDataType.AutoNumber);
            var title = groups.Add("Title", AccessDataType.ShortText, 50);
            var items = schema.Tables.Add("Items").Columns;
            var item = items.Add("Id", AccessDataType.Int32);
            var key = items.Add("GroupId", AccessDataType.Int32);
            var label = items.Add("Title", AccessDataType.ShortText, 80);
            var amount = items.Add("Amount", AccessDataType.Currency);
            Assert.Throws<ArgumentException>(() => new AccessInnerJoin(id, item, amount).As(amount, "Title"));
            Assert.Throws<ArgumentException>(() => new AccessInnerJoin(id, amount, title));
            Assert.Throws<ArgumentException>(() => new AccessInnerJoin(key, item, amount));
            var ambiguous = new AccessInnerJoin(id, key, label, title, amount, id, item);
            Assert.Throws<ArgumentException>(() => schema.Queries.Add("Listing", ambiguous));
            schema.Queries.Add("Listing", ambiguous.As(title, "GroupName").As(id, "GroupNumber"));
            using var app = schema.BuildApplication();
            var f = app.Tables["Items"].Columns;
            var g = app.Tables["Groups"].Columns;
            AccessDesign Layout() => new AccessDesign("Example", 5000, 450).Bind(app.Queries["Listing"])
                .TextBox("ItemTitle", f["Title"], 0, 0, 1800, 360)
                .TextBox("GroupTitle", g["Title"], 1900, 0, 1400, 360)
                .CalculatedTextBox("Twice", AccessExpression.Parse("=[Amount]*2"), 3400, 0, 1300, 360);
            Assert.Throws<ArgumentException>(() => Layout().OrderBy(f["GroupId"]));
            app.Forms.Add("Entry", Layout());
            app.Reports.Add("Summary", Layout().OrderBy(f["Id"]).GroupBy(g["Id"], 360));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var db = AccessDocument.Load(output);
            var report = db.Reports["Summary"];
            var plan = report.PrepareReport();
            Assert.True(plan.IsQuery);
            Assert.Contains(db.Dependencies, d => d.SourceObjectId == report.Id && d.Kind == "group-source" &&
                d.TargetObjectId == db.Tables["Groups"].Columns["Id"].Id);
            var row = new AccessRowValues { ["Title"] = "Pear", ["GroupName"] = "Fruit", ["GroupNumber"] = 4,
                ["Id"] = 2, ["Amount"] = 5m };
            var clock = new DateTime(2026, 1, 1);
            var culture = CultureInfo.InvariantCulture;
            var result = plan.Evaluate("Listing", new[] { row }, culture, clock).ToArray();
            Assert.Equal(new[] { AccessSection.GroupHeader, AccessSection.Detail }, result.Select(r => r.Section));
            Assert.Equal("Pear", result[1].Values["ItemTitle"]);
            Assert.Equal("Fruit", result[1].Values["GroupTitle"]);
            Assert.Equal(10m, result[1].Values["Twice"]);
            var drawing = db.Forms["Entry"].CreateFormPreview("Listing", row, culture, clock);
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
            Assert.Equal(new[] { "Pear", "Fruit", "10" }, svg.Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value));
            row.Remove("GroupName");
            Assert.Throws<KeyNotFoundException>(() => plan.Evaluate("Listing", new[] { row }, culture, clock).ToArray());
        }
    }
}
