using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    public sealed partial class AccessSelectTests {
        [Theory]
        [InlineData("OrderedJoins.mdb.gz", "Text")]
        [InlineData("OrderedJoins.accdb.gz", "Text(255)")]
        public void DaoJoinRetainsFilteredFieldsOrderingAndTextWidths(string fixture, string width) {
            using var input = DesktopDatabase(fixture);
            using var db = AccessDocument.Load(input);
            var fields = db.Tables["Customers"].Columns;
            var id = fields["CustomerId"];
            var name = fields["Last Name"];
            var price = fields["Price"];
            var item = db.Tables["Other"].Columns["ItemId"];
            var query = db.Queries["ByName"];
            var original = query.Sql;
            Assert.Contains("WHERE [Other].[ItemId] = [PickId] AND [Customers].[Price] = [PickPrice]", original);
            Assert.Contains("ORDER BY [Customers].[Last Name] DESC, [Other].[ItemId]", original);
            var join = AccessJoin.Left(id, item, name, item).As(name, "ContactName");
            var filtered = join.WhereEqual(item, "InputId").WhereEqual(price, "Amount")
                .OrderBy(item, descending: true).ThenBy(name);
            Assert.Throws<ArgumentException>(() => filtered.ThenBy(item));
            Assert.Throws<InvalidOperationException>(() => join.ThenBy(name));
            Assert.Throws<ArgumentException>(() => join.WhereEqual(item, "Price"));
            Assert.Throws<ArgumentException>(() => join.WhereEqual(price, "ContactName"));
            Assert.Throws<ArgumentException>(() => filtered.As(item, "inputid"));
            Assert.Throws<ArgumentException>(() => filtered.WhereEqual(id, "AMOUNT"));
            using (db.BeginUpdate()) {
                query.Replace(join);
                Assert.Empty(query.Parameters);
                Assert.DoesNotContain("ORDER BY", query.Sql);
            }
            Assert.Equal(original, query.Sql);
            query.Replace(filtered);
            db.Queries["AddedLookup"].Replace(AccessJoin.Right(item, id, item, price)
                .WhereEqual(name, "CustomerName").OrderBy(item));
            using var output = new MemoryStream();
            db.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = copy.Queries["ByName"];
            Assert.Equal(new[] { "[InputId]", "Amount" }, saved.Parameters.Select(p => p.Name));
            Assert.Equal(new[] { AccessDataType.Int32, AccessDataType.Currency }, saved.Parameters.Select(p => p.DataType));
            Assert.Contains("ORDER BY [Other].[ItemId] DESC, [Customers].[Last Name]", saved.Sql);
            Assert.Contains($"PARAMETERS [CustomerName] {width};", copy.Queries["AddedLookup"].Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ParameterJoinReportUsesSuppliedOutputsWithoutRequestingFilterFields(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var parents = schema.Tables.Add("Parents").Columns;
            var id = parents.Add("Id", AccessDataType.AutoNumber);
            var name = parents.Add("Title", AccessDataType.ShortText, 50);
            var children = schema.Tables.Add("Children").Columns;
            var parent = children.Add("ParentId", AccessDataType.Int32);
            var units = children.Add("Units", AccessDataType.Int32);
            var date = children.Add("Recorded", AccessDataType.DateTime);
            var title = children.Add("ParentTitle", AccessDataType.ShortText, 80);
            var active = parents.Add("Active", AccessDataType.Boolean);
            var enabled = children.Add("Enabled", AccessDataType.Boolean);
            Assert.Throws<ArgumentException>(() => AccessJoin.Inner(active, parent, units));
            Assert.Throws<ArgumentException>(() => AccessJoin.Inner(name, title, units).AndOn(active, date));
            var listing = AccessJoin.Inner(name, title, units).AndOn(id, parent).AndOn(active, enabled)
                .WhereEqual(name, "Category")
                .WhereEqual(date, "AsOfDate").OrderBy(name).ThenBy(units, descending: true).As(units, "Quantity");
            schema.Queries.Add("Listing", listing);
            using var app = schema.BuildApplication();
            var query = app.Queries["Listing"];
            Assert.Contains("[Parents].[Title] = [Children].[ParentTitle]", query.Sql);
            Assert.Contains("[Parents].[Active] = [Children].[Enabled]", query.Sql);
            Assert.Equal(new[] { AccessDataType.ShortText, AccessDataType.DateTime }, query.Parameters.Select(p => p.DataType));
            var layout = new AccessDesign("Example").Bind(query)
                .CalculatedTextBox("Pairs", AccessExpression.Parse("=[Quantity]*2"), 0, 0, 1200, 360);
            var plan = app.Reports.Add("Summary", layout).PrepareReport();
            Assert.Equal("Quantity", Assert.Single(plan.RequiredFields).Key);
            var rows = new[] { new AccessRowValues { ["Quantity"] = 4 }, new AccessRowValues { ["Quantity"] = 7 } };
            var details = plan.Evaluate("Listing", rows, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1));
            Assert.Equal(new object?[] { 8, 14 }, details.Select(d => d.Values["Pairs"]));
        }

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
            var replacement = AccessJoin.Inner(item, customers["CustomerId"], item, customers["Price"]);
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
        [InlineData("OuterJoins.mdb.gz")]
        [InlineData("OuterJoins.accdb.gz")]
        public void DaoOuterJoinsKeepDirectionAndProjectedFieldsAcrossReplacement(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var db = AccessDocument.Load(input);
            var customers = db.Tables["Customers"].Columns;
            var id = customers["CustomerId"];
            var item = db.Tables["Other"].Columns["ItemId"];
            var first = db.Queries["ByName"];
            var second = db.Queries["AddedLookup"];
            string left = first.Sql, right = second.Sql;
            Assert.Contains("[Customers] LEFT JOIN [Other]", left);
            Assert.Contains("[Other] RIGHT JOIN [Customers]", right);
            first.Replace(AccessJoin.Right(item, id, item, customers["Price"]));
            second.Replace(AccessJoin.Left(id, item, id, customers["Last Name"], item)
                .As(customers["Last Name"], "ContactName").As(item, "Product"));
            using var output = new MemoryStream();
            db.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Equal(right, copy.Queries["ByName"].Sql);
            Assert.Equal(left, copy.Queries["AddedLookup"].Sql);
            Assert.Equal((short)3, copy.Queries["ByName"].NativeRecords.Single(r => r.Attribute == 7).Flag);
            Assert.Equal((short)2, copy.Queries["AddedLookup"].NativeRecords.Single(r => r.Attribute == 7).Flag);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void CompositeJoinPreservesIndependentKeysAcrossReplacement(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var left = schema.Tables.Add("Parents").Columns;
            var right = schema.Tables.Add("Children").Columns;
            var a = left.Add("Id", AccessDataType.Int32);
            var b = right.Add("ParentId", AccessDataType.Int32);
            var title = left.Add("Title", AccessDataType.ShortText, 50);
            var basic = AccessJoin.Inner(a, b, title);
            var composite = basic.As(title, "DisplayName").WhereEqual(a, "PickId").OrderBy(title);
            for (int i = 1; i <= 10; i++) {
                var x = left.Add("Part" + i, AccessDataType.Int32);
                var y = right.Add("Part" + i, AccessDataType.Int32);
                Assert.Throws<ArgumentException>(() => basic.AndOn(y, x));
                Assert.Throws<ArgumentException>(() => basic.AndOn(title, y));
                Assert.Throws<ArgumentException>(() => basic.AndOn(a, y));
                if (i == 10) Assert.Throws<InvalidOperationException>(() => composite.AndOn(x, y));
                else composite = composite.AndOn(x, y);
            }
            schema.Queries.Add("Simple", basic);
            schema.Queries.Add("Listing", composite);
            using var input = new MemoryStream();
            schema.Save(input);
            input.Position = 0;
            using var app = AccessDocument.Load(input);
            Assert.Single(app.Queries["Simple"].NativeRecords, r => r.Attribute == 7);
            var query = app.Queries["Listing"];
            Assert.Equal(10, query.NativeRecords.Count(r => r.Attribute == 7));
            Assert.Contains(" AND [Parents].[Part9] = [Children].[Part9]", query.Sql);
            Assert.Contains("WHERE [Parents].[Id] = [PickId]", query.Sql);
            var p = app.Tables["Parents"].Columns;
            var c = app.Tables["Children"].Columns;
            query.Replace(AccessJoin.Left(p["Id"], c["ParentId"], p["Title"]).AndOn(p["Part6"], c["Part2"]));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            Assert.Equal(new[] { "[Parents].[Id] = [Children].[ParentId]", "[Parents].[Part6] = [Children].[Part2]" },
                copy.Queries["Listing"].NativeRecords.Where(r => r.Attribute == 7).Select(r => r.Expression));
            Assert.Empty(copy.Queries["Listing"].Parameters);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, true)]
        [InlineData(AccessFileFormat.Mdb, false)]
        [InlineData(AccessFileFormat.Accdb, true)]
        [InlineData(AccessFileFormat.Accdb, false)]
        public void UnmatchedOuterJoinRowsStayVisibleAndCountOnlyPresentValues(AccessFileFormat format, bool keepLeft) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var parents = schema.Tables.Add("Parents").Columns;
            var id = parents.Add("Id", AccessDataType.AutoNumber);
            var name = parents.Add("DisplayName", AccessDataType.ShortText, 50);
            var office = parents.Add("OfficeId", AccessDataType.Int32);
            var children = schema.Tables.Add("Children").Columns;
            var child = children.Add("ParentId", AccessDataType.Int32);
            var branch = children.Add("BranchId", AccessDataType.Int32);
            var join = keepLeft ? AccessJoin.Left(id, child, name, child).AndOn(office, branch)
                : AccessJoin.Right(child, id, name, child).AndOn(branch, office);
            schema.Queries.Add("Listing", join.As(child, "MatchedId"));
            using var app = schema.BuildApplication();
            AccessDesign Layout() => new AccessDesign("Example", 5000, 450).Bind(app.Queries["Listing"])
                .TextBox("Person", app.Tables["Parents"].Columns["DisplayName"], 0, 0, 1800, 360)
                .TextBox("Code", app.Tables["Children"].Columns["ParentId"], 1900, 0, 900, 360)
                .CalculatedTextBox("DoubleId", AccessExpression.Parse("=[MatchedId]*2"), 2900, 0, 1000, 360);
            app.Forms.Add("Entry", Layout());
            app.Reports.Add("Summary", Layout().ReportSections(360, 360)
                .CalculatedTextBox("Matched", AccessExpression.Parse("=Count([MatchedId])"), 0, 0, 1800, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("AllRows", AccessExpression.Parse("=Count(*)"), 1900, 0, 1800, 360, AccessSection.ReportFooter));
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Contains(keepLeft ? "LEFT JOIN" : "RIGHT JOIN", copy.Queries["Listing"].Sql);
            Assert.Contains(keepLeft ? " AND [Parents].[OfficeId] = [Children].[BranchId]"
                : " AND [Children].[BranchId] = [Parents].[OfficeId]", copy.Queries["Listing"].Sql);
            var unmatched = new AccessRowValues { ["DisplayName"] = "Lee", ["MatchedId"] = null };
            var matched = new AccessRowValues { ["DisplayName"] = "Alex", ["MatchedId"] = 4 };
            var clock = new DateTime(2026, 1, 1);
            var culture = CultureInfo.InvariantCulture;
            var report = copy.Reports["Summary"].PrepareReport();
            var sections = report.Evaluate("Listing", new[] { unmatched, matched }, culture, clock).ToArray();
            Assert.Equal(4, sections.Length);
            Assert.Equal("Lee", sections[1].Values["Person"]);
            Assert.Null(sections[1].Values["Code"]);
            Assert.Null(sections[1].Values["DoubleId"]);
            Assert.Equal(8, sections[2].Values["DoubleId"]);
            Assert.Equal(1, sections[3].Values["Matched"]);
            Assert.Equal(2, sections[3].Values["AllRows"]);
            var drawing = copy.Forms["Entry"].CreateFormPreview("Listing", unmatched, culture, clock);
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
            Assert.Equal("Lee", Assert.Single(svg.Descendants(XName.Get("text", "http://www.w3.org/2000/svg"))).Value);
            unmatched.Remove("MatchedId");
            Assert.Throws<KeyNotFoundException>(() => report.Evaluate("Listing", new[] { unmatched }, culture, clock).ToArray());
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
            Assert.Throws<ArgumentException>(() => AccessJoin.Inner(id, item, amount).As(amount, "Title"));
            Assert.Throws<ArgumentException>(() => AccessJoin.Inner(id, amount, title));
            Assert.Throws<ArgumentException>(() => AccessJoin.Inner(key, item, amount));
            var ambiguous = AccessJoin.Inner(id, key, label, title, amount, id, item);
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
