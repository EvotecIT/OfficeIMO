namespace OfficeIMO.Access.Tests {
    public sealed partial class AccessSelectTests {
        [Theory]
        [InlineData("jet4.mdb")]
        [InlineData("ace12.accdb")]
        public void DaoParameterQueryCanBeRenamedReplacedAndRemovedWithoutRewritingItsSibling(string file) {
            using var db = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", file));
            var query = db.Queries["ContactsByGroup"];
            var original = query.NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray();
            var fields = db.Tables["Contacts"].Columns;
            db.Queries.Add("AllContacts", AccessSelect.All(db.Tables["Contacts"]));
            var sibling = db.Queries["AllContacts"].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray();
            query.Rename("Lookup");
            using var renamed = new MemoryStream();
            db.Save(renamed);
            renamed.Position = 0;
            using var copy = AccessDocument.Load(renamed);
            Assert.Equal(original, copy.Queries["Lookup"].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray());
            Assert.Equal("selectedGroup", Assert.Single(copy.Queries["Lookup"].Parameters).Name);

            query.Replace(new AccessSelect(fields["DisplayName"], fields["Id"])
                .WhereEqual(fields["GroupId"], "FilterGroup").OrderBy(fields["Id"], true));
            using var changed = new MemoryStream();
            db.Save(changed);
            changed.Position = 0;
            using var updated = AccessDocument.Load(changed);
            var lookup = updated.Queries["Lookup"];
            Assert.Equal("FilterGroup", Assert.Single(lookup.Parameters).Name);
            Assert.Contains("SELECT [Contacts].[DisplayName], [Contacts].[Id]", lookup.Sql);
            Assert.Contains("ORDER BY [Contacts].[Id] DESC", lookup.Sql);
            updated.Queries.Remove("Lookup");
            using var removed = new MemoryStream();
            updated.Save(removed);
            removed.Position = 0;
            using var final = AccessDocument.Load(removed);
            Assert.Equal("AllContacts", Assert.Single(final.Queries).Name);
            Assert.Equal(sibling, final.Queries["AllContacts"].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void WildcardSelectFollowsAddedFieldsAndRetainsFilterAndOrdering(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = model.Tables.Add("Stock");
            Assert.Throws<ArgumentException>(() => AccessSelect.All(table));
            var id = table.Columns.Add("Id", AccessDataType.Int32);
            var all = AccessSelect.All(table);
            Assert.Throws<ArgumentException>(() => new AccessUnion(all.OrderBy(id), new AccessSelect(id)));
            var query = model.Queries.Add("Listing", all.WhereEqual(id, "WhichId").OrderBy(id, true));
            table.Columns.Add("Weight", AccessDataType.Double);
            Assert.Throws<NotSupportedException>(() => table.Columns.Remove("Weight"));
            Assert.Throws<ArgumentException>(() => table.Columns.Add("WhichId", AccessDataType.Int32));
            table.Rename("Inventory");
            id.Rename("ItemId");
            Assert.Contains("SELECT *\nFROM [Inventory]\nWHERE [Inventory].[ItemId] = [WhichId]", query.Sql);
            Assert.EndsWith("ORDER BY [Inventory].[ItemId] DESC;", query.Sql);
            using var output = new MemoryStream();
            model.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var listing = copy.Queries["Listing"];
            Assert.Equal(query.Sql, listing.Sql);
            var inventory = copy.Tables["Inventory"];
            listing.Replace(new AccessSelect(inventory.Columns["Weight"]));
            Assert.Equal("SELECT [Inventory].[Weight]\nFROM [Inventory];", listing.Sql);
            listing.Replace(AccessSelect.All(inventory));
            Assert.Equal("SELECT *\nFROM [Inventory];", listing.Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void TypedQueryPreservesParameterAndProjectionOrder(AccessFileFormat format) {
            using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = document.Tables.Add("Customers");
            var id = table.Columns.Add("CustomerId", AccessDataType.Int32);
            var name = table.Columns.Add("Last Name", AccessDataType.ShortText);
            var projection = new AccessSelect(name, id);
            var query = document.Queries.Add("MatchCustomer", projection.WhereEqual(id, "FilterId")
                .WhereEqual(name, "FilterName").OrderBy(name, descending: true));
            document.Queries.Add("AllCustomers", projection);
            Assert.Throws<NotSupportedException>(() => table.Columns.Remove("Last Name"));
            Assert.Throws<NotSupportedException>(() => document.Tables.Remove("Customers"));
            Assert.Throws<NotSupportedException>(() => name.Rename("filtername"));
            Assert.Throws<ArgumentException>(() => table.Columns.Add("FilterId", AccessDataType.Int32));
            using (document.BeginUpdate()) {
                name.Rename("Surname");
                table.Rename("Clients");
                Assert.Contains("[Clients].[Surname]", query.Sql);
            }
            Assert.Contains("[Customers].[Last Name]", query.Sql);
            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            Assert.Equal("SELECT [Customers].[Last Name], [Customers].[CustomerId]\nFROM [Customers];",
                reopened.Queries["AllCustomers"].Sql);
            var saved = reopened.Queries["MatchCustomer"];
            Assert.Equal(query.Sql, saved.Sql);
            Assert.EndsWith("ORDER BY [Customers].[Last Name] DESC;", saved.Sql);
            Assert.Equal(new[] { "FilterId", "FilterName" }, saved.Parameters.Select(p => p.Name));
            Assert.Equal(new[] { AccessDataType.Int32, AccessDataType.ShortText }, saved.Parameters.Select(p => p.DataType));
            Assert.Contains(reopened.Dependencies, d => d.TargetObjectId == reopened.Tables["Customers"].Id);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void MultipleSortKeysPreserveDirectionIdentityAndHiddenSelectFields(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Items").Columns;
            var id = fields.Add("ItemId", AccessDataType.Int32);
            var label = fields.Add("Label", AccessDataType.ShortText, 40);
            var rank = fields.Add("Priority", AccessDataType.Int32);
            var select = new AccessSelect(label, id);
            var union = new AccessUnion(select, select, all: true);
            Assert.Throws<InvalidOperationException>(() => select.ThenBy(id));
            Assert.Throws<InvalidOperationException>(() => union.ThenBy(id));
            Assert.Throws<ArgumentException>(() => select.OrderBy(id).ThenBy(id, true));
            Assert.Throws<ArgumentException>(() => union.OrderBy(label).ThenBy(label));
            Assert.Throws<ArgumentException>(() => union.OrderBy(label).ThenBy(rank));
            var ordered = select.OrderBy(label).ThenBy(rank, true).WhereEqual(id, "MatchId").ThenBy(id);
            var combined = union.OrderBy(id, true).ThenBy(label);
            var listing = model.Queries.Add("Listing", ordered);
            var all = model.Queries.Add("Combined", combined);
            var reset = model.Queries.Add("ResetSort", combined.OrderBy(label));
            Assert.Throws<NotSupportedException>(() => fields.Remove("Priority"));
            label.Rename("Item title");
            rank.Rename("Rank number");
            Assert.EndsWith("ORDER BY [Items].[Item title], [Items].[Rank number] DESC, [Items].[ItemId];", listing.Sql);
            Assert.EndsWith("ORDER BY [ItemId] DESC, [Item title];", all.Sql);
            Assert.EndsWith("ORDER BY [Item title];", reset.Sql);
            using var stream = new MemoryStream();
            model.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            Assert.Equal(listing.Sql, copy.Queries["Listing"].Sql);
            Assert.Equal(all.Sql, copy.Queries["Combined"].Sql);
            var saved = copy.Tables["Items"].Columns;
            var replacement = new AccessSelect(saved["ItemId"], saved["Item title"]);
            using (copy.BeginUpdate()) {
                copy.Queries["Listing"].Replace(replacement);
                Assert.DoesNotContain("ORDER BY", copy.Queries["Listing"].Sql);
            }
            Assert.Equal(listing.Sql, copy.Queries["Listing"].Sql);
            copy.Queries["Combined"].Replace(new AccessUnion(replacement, replacement)
                .OrderBy(saved["Item title"]).ThenBy(saved["ItemId"], true));
            using var output = new MemoryStream();
            copy.Save(output);
            output.Position = 0;
            using var result = AccessDocument.Load(output);
            Assert.EndsWith("ORDER BY [Item title], [ItemId] DESC;", result.Queries["Combined"].Sql);
            Assert.Equal(listing.Sql, result.Queries["Listing"].Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void WildcardUnionRechecksSchemaAndBindsFirstProjectionAfterReopen(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var current = model.Tables.Add("Current Stock");
            var archive = model.Tables.Add("Archive");
            var id = current.Columns.Add("Id", AccessDataType.Int32);
            var key = archive.Columns.Add("Ref", AccessDataType.Int32);
            var union = new AccessUnion(AccessSelect.All(current), AccessSelect.All(archive), all: true);
            var query = model.Queries.Add("Combined", union.OrderBy(id));
            current.Columns.Add("Label", AccessDataType.ShortText, 40);
            using var stream = new MemoryStream();
            Assert.Throws<AccessOperationNotSupportedException>(() => model.Save(stream));
            Assert.Equal(0, stream.Length);
            var title = archive.Columns.Add("Title", AccessDataType.ShortText, 40);
            Assert.Throws<ArgumentException>(() => union.Union(new AccessSelect(title, key)));
            Assert.Throws<NotSupportedException>(() => current.Columns.Remove("Label"));
            query.Replace(union.Union(new AccessSelect(key, title)).OrderByOrdinal(2).ThenBy(id));
            id.Rename("ItemKey");
            model.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var combined = loaded.Queries["Combined"];
            Assert.Equal(query.Sql, combined.Sql);
            Assert.EndsWith("ORDER BY 2, [ItemKey];", combined.Sql);
            Assert.Equal(2, loaded.Dependencies.Count(d => d.SourceObjectId == combined.Id && d.Kind == "query-table"));
            combined.Replace(new AccessUnion(AccessSelect.All(loaded.Tables["Archive"]),
                AccessSelect.All(loaded.Tables["Current Stock"])).OrderBy(loaded.Tables["Archive"].Columns["Title"]));
            Assert.EndsWith("ORDER BY [Title];", combined.Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void UnionOrdinalsReferToOutputPositionsAndShareFieldIdentity(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Items").Columns;
            var id = fields.Add("Id", AccessDataType.Int32);
            var label = fields.Add("Label", AccessDataType.ShortText, 30);
            var select = new AccessSelect(label, id);
            var union = new AccessUnion(select, select);
            Assert.Throws<ArgumentOutOfRangeException>(() => union.OrderByOrdinal(0));
            Assert.Throws<ArgumentOutOfRangeException>(() => union.OrderBy(id).ThenByOrdinal(3));
            Assert.Throws<InvalidOperationException>(() => union.ThenByOrdinal(1));
            Assert.Throws<ArgumentException>(() => union.OrderByOrdinal(2).ThenBy(id));
            Assert.Throws<ArgumentException>(() => union.OrderBy(label).ThenByOrdinal(1));
            var sorted = union.OrderByOrdinal(2, descending: true).ThenBy(label);
            var query = model.Queries.Add("Sorted", sorted);
            model.Queries.Add("Reset", sorted.OrderByOrdinal(1));
            label.Rename("Title");
            Assert.EndsWith("ORDER BY 2 DESC, [Title];", query.Sql);
            using var input = new MemoryStream();
            model.Save(input);
            input.Position = 0;
            using var copy = AccessDocument.Load(input);
            Assert.EndsWith("ORDER BY 1;", copy.Queries["Reset"].Sql);
            Assert.Equal(query.Sql, copy.Queries["Sorted"].Sql);
            var saved = copy.Tables["Items"].Columns;
            var projection = new AccessSelect(saved["Title"], saved["Id"]);
            copy.Queries["Sorted"].Replace(new AccessUnion(projection, projection).OrderBy(saved["Id"]).ThenByOrdinal(1));
            Assert.EndsWith("ORDER BY [Id], 1;", copy.Queries["Sorted"].Sql);
        }

        [Theory]
        [InlineData("=[Price]+[Distance]*[Rate]", "Price")]
        [InlineData("=[Price]*[Distance]+[Rate]", "Distance")]
        [InlineData("=[Units]+[Price]*[Distance]", "Distance")]
        [InlineData("=[Units]*[Price]+[Distance]", "Price")]
        [InlineData("=[Units]/2-[Price]+[Distance]/2", "Price")]
        [InlineData("=[Units]*[Units]+[Units]", "Units")]
        [InlineData("=[Rate]*[Price]-[Price]", "Price")]
        public void UnionRequiresTheCalculatedTypeAfterOperatorPrecedence(string expression, string expected) {
            using var model = AccessDocument.Create();
            var fields = model.Tables.Add("Samples").Columns;
            fields.Add("Price", AccessDataType.Currency);
            fields.Add("Distance", AccessDataType.Double);
            fields.Add("Rate", AccessDataType.Single);
            fields.Add("Units", AccessDataType.Int32);
            var first = fields[expression.Substring(2, expression.IndexOf(']') - 2)];
            var calculated = new AccessSelect(first).As(first, "Output", AccessExpression.Parse(expression));
            foreach (var column in fields) {
                var branch = new AccessSelect(column);
                if (column.Name == expected) model.Queries.Add("Listing", new AccessUnion(calculated, branch));
                else Assert.Throws<ArgumentException>(() => new AccessUnion(calculated, branch));
            }
            Assert.Contains("AS [Output]", model.Queries["Listing"].Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ComputedUnionRetainsUnprojectedInputsAcrossSchemaEditsAndNativeReplacement(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = model.Tables.Add("Items");
            var units = items.Columns.Add("Units", AccessDataType.Int32);
            var cost = items.Columns.Add("UnitCost", AccessDataType.Int32);
            var tax = items.Columns.Add("Tax", AccessDataType.Byte);
            var discount = items.Columns.Add("Discount", AccessDataType.Int16);
            var incremented = new AccessSelect(tax).As(tax, "Total", AccessExpression.Parse("=[Tax]+1"));
            Assert.Throws<ArgumentException>(() => new AccessUnion(incremented, new AccessSelect(tax)));
            var amount = new AccessSelect(units).As(units, "Amount", AccessExpression.Parse("=[Units]*[UnitCost]+2+[Tax]-[Discount]"));
            var union = new AccessUnion(amount, new AccessSelect(units), all: true).OrderBy(units);
            var totals = model.Queries.Add("Totals", union);
            Assert.Throws<NotSupportedException>(() => items.Columns.Remove("UnitCost"));
            using (model.BeginUpdate()) {
                cost.Rename("Temporary");
                Assert.Contains("[Items].[Units]*[Items].[Temporary]+2", totals.Sql);
            }
            Assert.Contains("[Items].[Units]*[Items].[UnitCost]+2", totals.Sql);
            Assert.Throws<NotSupportedException>(() => items.Columns.Remove("Tax"));
            discount.Rename("Reduction");
            cost.Rename("Cost in cents");
            items.Rename("Lines");
            Assert.Contains("[Lines].[Units]*[Lines].[Cost in cents]+2+[Lines].[Tax]-[Lines].[Reduction] AS [Amount]", totals.Sql);
            Assert.EndsWith("ORDER BY [Amount];", totals.Sql);

            using var stream = new MemoryStream();
            model.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            Assert.Equal(totals.Sql, loaded.Queries["Totals"].Sql);
            var count = loaded.Tables["Lines"].Columns["Units"];
            var revised = new AccessSelect(count).As(count, "Net",
                AccessExpression.Parse("=[Units]*[Cost in cents]-[Units]"));
            loaded.Queries["Totals"].Replace(new AccessUnion(revised, new AccessSelect(count)).OrderBy(count, true));
            using var result = new MemoryStream();
            loaded.Save(result);
            result.Position = 0;
            using var saved = AccessDocument.Load(result);
            var query = saved.Queries["Totals"];
            Assert.Contains("[Lines].[Units]*[Lines].[Cost in cents]-[Lines].[Units] AS [Net]", query.Sql);
            Assert.EndsWith("ORDER BY [Net] DESC;", query.Sql);
            query.Rename("Revised");
            Assert.Same(query, saved.Queries["Revised"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AliasedOutputsFollowFieldIdentityAcrossRenameAndReplacement(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = model.Tables.Add("Items");
            var code = items.Columns.Add("Code", AccessDataType.Int32);
            var label = items.Columns.Add("Label", AccessDataType.ShortText, 32);
            var other = items.Columns.Add("Other", AccessDataType.Int32);
            var plain = new AccessSelect(label, code);
            var named = plain.As(code, "Item number", AccessExpression.Parse("=[Code]-2")).As(label, "Item, description");
            Assert.Throws<ArgumentException>(() => plain.As(code, "Number", AccessExpression.Parse("=[Other]+1")));
            Assert.Throws<NotSupportedException>(() => plain.As(label, "Number", AccessExpression.Parse("=[Label]+1")));
            Assert.Throws<NotSupportedException>(() => plain.As(code, "Number", AccessExpression.Parse("=[Code]+[Label]")));
            foreach (string invalid in new[] { @"=[Code]\0", "=[Code] Mod 0", @"=[Code]\2*0",
                "=[Code] Mod 2*0", "=[Code]/0", "=[Code]*2+01", "=[Code]*2+[Missing]", @"=[Code]\[Other]", "=[Code] Mod [Other]" })
                Assert.Throws<NotSupportedException>(() => plain.As(code, "Number", AccessExpression.Parse(invalid)));
            Assert.Throws<ArgumentException>(() => named.As(other, "Hidden"));
            Assert.Throws<ArgumentException>(() => named.As(label, "ITEM NUMBER"));
            Assert.Throws<ArgumentException>(() => named.As(label, "Other"));
            Assert.Throws<ArgumentException>(() => AccessSelect.All(items).As(label, "Title"));
            Assert.Throws<NotSupportedException>(() => named.As(code, "Unsafe]"));
            Assert.Throws<ArgumentException>(() => plain.WhereEqual(code, "pId").As(label, "pid"));
            Assert.Throws<ArgumentException>(() => plain.As(label, "pid").WhereEqual(code, "pId"));
            var chained = plain.As(code, "Bucket", AccessExpression.Parse("=[Code]*2 Mod 10+1"));
            var union = new AccessUnion(named, chained, all: true).OrderBy(code, true).ThenByOrdinal(1);
            model.Queries.Add("Combined", union);
            Assert.Throws<NotSupportedException>(() => other.Rename("Item number"));
            model.Queries.Add("Listing", named.WhereEqual(code, "pId").OrderBy(label));
            code.Rename("RefId");
            var sql = model.Queries["Combined"].Sql;
            Assert.Contains("[Items].[RefId]-2 AS [Item number]", sql);
            Assert.Contains("UNION ALL\nSELECT [Items].[Label], [Items].[RefId]*2 Mod 10+1 AS [Bucket]", sql);
            Assert.EndsWith("ORDER BY [Item number] DESC, 1;", sql);
            using var input = new MemoryStream();
            model.Save(input);
            using var copy = AccessDocument.Load(input);
            var combined = copy.Queries["Combined"];
            var listing = copy.Queries["Listing"];
            Assert.Equal(sql, combined.Sql);
            Assert.Equal(model.Queries["Listing"].Sql, listing.Sql);
            var field = copy.Tables["Items"].Columns["RefId"];
            var first = new AccessSelect(field).As(field, "Number", AccessExpression.Parse(@"=[RefId]\3-1"));
            using (copy.BeginUpdate()) {
                combined.Replace(new AccessUnion(first, new AccessSelect(field)).OrderBy(field));
                Assert.EndsWith("ORDER BY [Number];", combined.Sql);
            }
            Assert.Equal(sql, combined.Sql);
            listing.Replace(first);
            combined.Replace(new AccessUnion(first, new AccessSelect(field)).OrderBy(field));
            using var output = new MemoryStream();
            copy.Save(output);
            using var saved = AccessDocument.Load(output);
            Assert.Equal("SELECT [Items].[RefId]\\3-1 AS [Number]\nFROM [Items];", saved.Queries["Listing"].Sql);
            Assert.EndsWith("ORDER BY [Number];", saved.Queries["Combined"].Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void UnionSortFollowsOneProjectedOutputAcrossRenameAndReplacement(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var left = model.Tables.Add("Items").Columns;
            var key = left.Add("Id", AccessDataType.Int32);
            var label = left.Add("Label", AccessDataType.ShortText, 30);
            var hidden = left.Add("Hidden", AccessDataType.Int32);
            var right = model.Tables.Add("Archive").Columns;
            var other = right.Add("Id", AccessDataType.Int32);
            var title = right.Add("Title", AccessDataType.ShortText, 30);
            var union = new AccessUnion(new AccessSelect(key, label), new AccessSelect(other, title), all: true);
            Assert.Throws<ArgumentException>(() => union.OrderBy(other));
            Assert.Throws<ArgumentException>(() => union.OrderBy(hidden));
            var sorted = union.OrderBy(label, descending: true);
            var query = model.Queries.Add("ByName", sorted);
            model.Queries.Add("Unordered", union);
            label.Rename("Item name");
            Assert.EndsWith("ORDER BY [Item name] DESC;", query.Sql);
            using var input = new MemoryStream();
            model.Save(input);
            input.Position = 0;
            using var copy = AccessDocument.Load(input);
            var saved = copy.Queries["ByName"];
            Assert.Equal(query.Sql, saved.Sql);
            Assert.DoesNotContain("ORDER BY", copy.Queries["Unordered"].Sql);
            var fields = copy.Tables["Items"].Columns;
            var archived = copy.Tables["Archive"].Columns;
            var revision = new AccessUnion(new AccessSelect(fields["Id"], fields["Item name"]),
                new AccessSelect(archived["Id"], archived["Title"]));
            using (copy.BeginUpdate()) {
                saved.Replace(revision);
                Assert.DoesNotContain("ORDER BY", saved.Sql);
            }
            Assert.Equal(query.Sql, saved.Sql);
            saved.Replace(revision.OrderBy(fields["Id"]));
            using var output = new MemoryStream();
            copy.Save(output);
            output.Position = 0;
            using var result = AccessDocument.Load(output);
            Assert.EndsWith("ORDER BY [Id];", result.Queries["ByName"].Sql);
            Assert.DoesNotContain("UNION ALL", result.Queries["ByName"].Sql);
            result.Queries.Remove("ByName");
            Assert.Equal("Unordered", Assert.Single(result.Queries).Name);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void MixedUnionPreservesEachOperatorAndTracksTheMiddleProjection(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var first = model.Tables.Add("East").Columns.Add("Key", AccessDataType.Int32);
            var second = model.Tables.Add("West").Columns.Add("Id", AccessDataType.Int32);
            var third = model.Tables.Add("North UNION South").Columns.Add("Key UNION ALL Code", AccessDataType.Int32);
            var last = new AccessSelect(first);
            var pair = new AccessUnion(last, new AccessSelect(second), all: true);
            Assert.Throws<ArgumentException>(() => pair.Union(last.OrderBy(first)));
            Assert.Throws<ArgumentException>(() => pair.Union(last.WhereEqual(first, "MatchId")));
            var query = model.Queries.Add("Regions", pair.Union(new AccessSelect(third)).Union(last, all: true).OrderBy(first));
            Assert.Throws<NotSupportedException>(() => model.Tables.Remove(third.Table.Name));
            third.Rename("Third key");
            Assert.Contains("UNION ALL SELECT [West].[Id]", query.Sql);
            Assert.Contains("UNION SELECT [North UNION South].[Third key]", query.Sql);
            using var stream = new MemoryStream();
            model.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var saved = copy.Queries["Regions"];
            Assert.Equal(query.Sql, saved.Sql);
            Guid?[] Sources() => copy.Dependencies.Where(d => d.SourceObjectId == saved.Id && d.Kind == "query-table")
                .Select(d => d.TargetObjectId).ToArray();
            var expected = new Guid?[] { copy.Tables["East"].Id, copy.Tables["West"].Id, copy.Tables["North UNION South"].Id };
            Assert.Equal(expected, Sources());
            var single = new AccessSelect(copy.Tables["East"].Columns["Key"]);
            using (copy.BeginUpdate()) {
                saved.Replace(new AccessUnion(single, single));
                Assert.Equal(expected[0], Assert.Single(Sources()));
            }
            Assert.Equal(expected, Sources());
            Assert.Equal(query.Sql, saved.Sql);
            copy.Queries.Remove("Regions");
            Assert.Empty(Sources());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void LoadedUnionTracksDistinctSourcesAndRestoresBranchOrderOnRollback(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            foreach (var name in new[] { "East West", "North", "South" }) {
                var table = model.Tables.Add(name);
                table.Columns.Add("Id", AccessDataType.Int32);
                table.Columns.Add("Name, full", AccessDataType.ShortText);
            }
            using var input = new MemoryStream();
            model.Save(input);
            using var document = AccessDocument.Load(input);
            AccessSelect Select(string name) {
                var fields = document.Tables[name].Columns;
                return new AccessSelect(fields["Id"], fields["Name, full"]);
            }
            static Guid?[] Sources(AccessDocument db) =>
                db.Dependencies.Where(d => d.Kind == "query-table").Select(d => d.TargetObjectId).ToArray();
            var query = document.Queries.Add("Both", new AccessUnion(Select("East West"), Select("North")));
            int id = document.Catalog["Both"].NativeId;
            var original = query.Sql;
            using (document.BeginUpdate()) {
                query.Replace(new AccessUnion(Select("North"), Select("North"), all: true));
                Assert.Equal(document.Tables["North"].Id, Assert.Single(Sources(document)));
                query.Rename("Temporary");
            }
            Assert.Equal(original, query.Sql);
            Assert.Equal(new Guid?[] { document.Tables["East West"].Id, document.Tables["North"].Id }, Sources(document));
            query.Replace(new AccessUnion(Select("South"), Select("East West"), all: true));
            query.Rename("AllRegions");
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var reopened = AccessDocument.Load(output);
            var saved = reopened.Queries["AllRegions"];
            Assert.Equal(id, reopened.Catalog[saved.Name].NativeId);
            Assert.Contains("FROM [South]\nUNION ALL\nSELECT [East West].[Id], [East West].[Name, full]", saved.Sql);
            Assert.Equal(new Guid?[] { reopened.Tables["South"].Id, reopened.Tables["East West"].Id }, Sources(reopened));
            reopened.Queries.Remove(saved.Name);
            Assert.Empty(Sources(reopened));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void UnionKeepsBothSourcesAndDuplicatePolicy(bool all) {
            using var document = AccessDocument.Create();
            var left = document.Tables.Add("First").Columns.Add("Key", AccessDataType.Int32);
            var right = document.Tables.Add("Second").Columns.Add("Key", AccessDataType.Int32);
            var text = right.Table.Columns.Add("Label", AccessDataType.ShortText);
            Assert.Throws<ArgumentException>(() => new AccessUnion(new AccessSelect(left), new AccessSelect(text)));
            var query = document.Queries.Add("Both", new AccessUnion(new AccessSelect(left), new AccessSelect(right), all));
            right.Table.Rename("Other");
            Assert.Throws<NotSupportedException>(() => document.Tables.Remove("Other"));
            Assert.Throws<NotSupportedException>(() => right.Table.Columns.Remove("Key"));
            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var sql = reopened.Queries["Both"].Sql;
            Assert.Equal(query.Sql, sql);
            Assert.Contains(all ? "\nUNION ALL\n" : "\nUNION\n", sql);
            Assert.EndsWith("FROM [Other];", sql);
            Assert.Throws<NotSupportedException>(() => reopened.Tables["Other"].Columns.Add("Extra", AccessDataType.Int32));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ScalarParameterTypesFollowTheBoundFieldsAcrossEdits(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Samples").Columns;
            var id = fields.Add("RecordId", AccessDataType.Guid);
            var active = fields.Add("Active", AccessDataType.Boolean);
            var level = fields.Add("LevelCode", AccessDataType.Byte);
            var count = fields.Add("Units", AccessDataType.Int16);
            var reading = fields.Add("Reading", AccessDataType.Single);
            var distance = fields.Add("Distance", AccessDataType.Double);
            var notes = fields.Add("Notes", AccessDataType.LongText);
            var find = new AccessSelect(id).WhereEqual(active, "Enabled").WhereEqual(level, "RankCode")
                .WhereEqual(count, "Quantity").WhereEqual(reading, "Sample").WhereEqual(distance, "LengthValue");
            Assert.Throws<NotSupportedException>(() => find.WhereEqual(notes, "MemoKey"));
            model.Queries.Add("Candidates", find);
            model.Queries.Add("Adjust", AccessAction.UpdateWhereEqual(id, "PickId", reading, "NewValue"));
            using var input = new MemoryStream();
            model.Save(input);
            input.Position = 0;
            using var app = AccessDocument.Load(input);
            var select = app.Queries["Candidates"];
            Assert.Equal(new[] { 1, 2, 3, 6, 7 }, select.Parameters.Select(p => p.NativeType));
            Assert.StartsWith("PARAMETERS [Enabled] Bit, [RankCode] Byte, [Quantity] Short, [Sample] IEEESingle, [LengthValue] IEEEDouble;", select.Sql);
            var update = app.Queries["Adjust"];
            Assert.Equal(new[] { AccessDataType.Guid, AccessDataType.Single }, update.Parameters.Select(p => p.DataType));
            var columns = app.Tables["Samples"].Columns;
            update.Replace(AccessAction.UpdateWhereEqual(columns["Active"], "IsEnabled", columns["RecordId"], "NewId"));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var saved = copy.Queries["Adjust"];
            Assert.Equal(new[] { AccessDataType.Boolean, AccessDataType.Guid }, saved.Parameters.Select(p => p.DataType));
            Assert.Contains("SET [RecordId] = [NewId]", saved.Sql);
            Assert.Contains("[Samples].[Active] = [IsEnabled]", saved.Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void SavingActionAndRemoteDefinitionsDoesNotApplyThem(AccessFileFormat format) {
            using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = document.Tables.Add("Items");
            var id = table.Columns.Add("Id", AccessDataType.Int32);
            var label = table.Columns.Add("Name", AccessDataType.ShortText);
            table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Name"] = "untouched" });
            document.Queries.Add("Change", AccessAction.UpdateWhereEqual(id, "MatchId", label, "NewLabel"));
            document.Queries.Add("Remove", AccessAction.DeleteWhereEqual(id, "MatchId"));
            document.Queries.Add("Totals", new AccessCrosstab(label, id, id));
            const string text = "SELECT  1 AS Example\r\n-- preserve this text";
            document.Queries.Add("Remote", new AccessPassThrough(text));
            label.Rename("Label");
            Assert.Throws<ArgumentException>(() => AccessAction.UpdateWhereEqual(id, "P", label, "p"));
            Assert.Throws<NotSupportedException>(() => table.Columns.Remove("Label"));
            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            foreach (var query in document.Queries)
                Assert.Equal(query.Sql, reopened.Queries[query.Name].Sql);
            Assert.Equal(text, reopened.Queries["Remote"].Sql);
            Assert.Contains("SET [Label] = [NewLabel]", reopened.Queries["Change"].Sql);
            using var rows = reopened.Tables["Items"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal("untouched", rows["Label"]);
            Assert.False(rows.Read());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void QueryEditsPreserveIdentityAndRestoreBindingsOnRollback(AccessFileFormat format) {
            using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = document.Tables.Add("Items");
            var id = items.Columns.Add("Id", AccessDataType.Int32);
            var label = items.Columns.Add("Label", AccessDataType.ShortText);
            var query = document.Queries.Add("Listing", new AccessSelect(label));
            var removed = document.Queries.Add("Temporary", new AccessSelect(id));
            var identity = query.Id;
            var sql = query.Sql;
            Assert.Throws<ArgumentException>(() => query.Rename("ITEMS"));
            Assert.Throws<ArgumentException>(() => query.Rename("temporary"));
            using (document.BeginUpdate()) {
                query.Replace(AccessAction.DeleteWhereEqual(id, "KeyId"));
                query.Rename("RemoveById");
                Assert.Same(query, document.Queries["RemoveById"]);
                Assert.Equal("KeyId", Assert.Single(query.Parameters).Name);
                document.Queries.Remove("RemoveById");
                Assert.Throws<InvalidOperationException>(() => query.Replace(new AccessSelect(label)));
            }
            Assert.Same(query, document.Queries[0]);
            Assert.Equal("Listing", query.Name);
            Assert.Equal(sql, query.Sql);
            Assert.Empty(query.Parameters);
            Assert.Equal(0, query.NativeFlags);
            Assert.Throws<NotSupportedException>(() => items.Columns.Remove("Label"));
            using (var update = document.BeginUpdate()) {
                document.Queries.Remove(removed.Name);
                query.Rename("FindItem");
                query.Replace(new AccessSelect(id).WhereEqual(id, "KeyId"));
                items.Columns.Remove("Label");
                update.Commit();
            }
            Assert.Equal(identity, query.Id);
            Assert.Throws<InvalidOperationException>(() => removed.Rename("Stale"));
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var saved = Assert.Single(reopened.Queries);
            Assert.Equal("FindItem", saved.Name);
            Assert.Equal(query.Sql, saved.Sql);
            Assert.Equal("KeyId", Assert.Single(saved.Parameters).Name);
            var entry = reopened.Catalog["FindItem"];
            var dependencies = reopened.Dependencies;
            using (reopened.BeginUpdate()) {
                saved.Rename("NewName");
                Assert.Same(entry, reopened.Catalog["NewName"]);
                reopened.Queries.Remove(saved.Name);
                Assert.Empty(reopened.Queries);
                Assert.Empty(reopened.Dependencies);
                Assert.Throws<InvalidOperationException>(() => saved.Rename("Detached"));
            }
            Assert.Same(entry, reopened.Catalog["FindItem"]);
            Assert.Same(saved, reopened.Queries["FindItem"]);
            Assert.Same(dependencies, reopened.Dependencies);
            saved.Replace(new AccessSelect(reopened.Tables["Items"].Columns["Id"]));
            Assert.Empty(saved.Parameters);
            Assert.Equal("SELECT [Items].[Id]\nFROM [Items];", saved.Sql);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void NativeReplacementRetainsSiblingBytesAndRollsBackDependencies(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var key = model.Tables.Add("Original").Columns.Add("KeyId", AccessDataType.Int32);
            var fields = model.Tables.Add("Customers").Columns;
            fields.Add("Id", AccessDataType.Int32);
            fields.Add("Last Name", AccessDataType.ShortText);
            model.Queries.Add("Listing", new AccessSelect(key));
            model.Queries.Add("Sibling", new AccessSelect(key).OrderBy(key));
            using var input = new MemoryStream();
            model.Save(input);
            using var database = AccessDocument.Load(input);
            var query = database.Queries["Listing"];
            var original = query.NativeRecords;
            var dependencies = database.Dependencies;
            var customers = database.Tables["Customers"];
            var id = customers.Columns["Id"];
            var name = customers.Columns["Last Name"];
            var replacement = new AccessSelect(name, id).WhereEqual(name, "FilterName").WhereEqual(id, "FilterId").OrderBy(name, true);
            using (database.BeginUpdate()) {
                query.Replace(replacement);
                Assert.Equal(new[] { "FilterName", "FilterId" }, query.Parameters.Select(p => p.Name));
                Assert.Equal(customers.Id, database.Dependencies.Single(d => d.SourceObjectId == query.Id).TargetObjectId);
                query.Replace(new AccessSelect(id));
                Assert.Empty(query.Parameters);
            }
            Assert.Same(original, query.NativeRecords);
            Assert.Same(dependencies, database.Dependencies);
            Assert.Empty(database.ChangeJournal);
            Assert.Throws<ArgumentException>(() => query.Replace(new AccessSelect(key)));
            Assert.Throws<NotSupportedException>(() => query.Replace(AccessAction.DeleteWhereEqual(id, "FilterId")));
            query.Replace(replacement);
            Assert.Throws<ArgumentException>(() => query.Rename("CUSTOMERS"));
            Assert.Throws<ArgumentException>(() => query.Rename("sibling"));
            query.Rename("Revised");
            Assert.Same(query, database.Queries["Revised"]);
            using var output = new MemoryStream();
            database.Save(output);
            using var reopened = AccessDocument.Load(output);
            Assert.Equal(query.Sql, reopened.Queries["Revised"].Sql);
            Assert.Equal(new[] { "FilterName", "FilterId" }, reopened.Queries["Revised"].Parameters.Select(p => p.Name));
            Assert.Equal(database.Queries["Sibling"].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray(),
                reopened.Queries["Sibling"].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray());
            reopened.Queries.Remove("Sibling");
            using var trimmed = new MemoryStream();
            reopened.Save(trimmed);
            using var final = AccessDocument.Load(trimmed);
            Assert.Equal("Revised", Assert.Single(final.Queries).Name);
            Assert.Equal(query.Sql, final.Queries["Revised"].Sql);
            Assert.Equal(final.Queries["Revised"].Id, Assert.Single(final.Dependencies).SourceObjectId);
        }

        private static MemoryStream DesktopDatabase(string fixture) {
            var input = new MemoryStream();
            using (var file = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "DesktopOracle", fixture)))
            using (var compressed = new System.IO.Compression.GZipStream(file, System.IO.Compression.CompressionMode.Decompress))
                compressed.CopyTo(input);
            input.Position = 0;
            return input;
        }

        [Theory]
        [InlineData("CustomGroups.mdb.gz", 184252, 323332, 323377)]
        [InlineData("CustomGroups.accdb.gz", 278460, 417540, 417585)]
        public void QueryRenameKeepsSelectionAndShortcutIcons(string fixture, int selection, int aliasIcon, int otherIcon) {
            // Vary the desktop export's SelectedObjectID and both custom shortcut Icon fields.
            using var input = DesktopDatabase(fixture);
            var bytes = input.ToArray();
            Assert.Equal(7, BitConverter.ToInt32(bytes, selection));
            Assert.Equal(0, BitConverter.ToInt32(bytes, aliasIcon));
            Assert.Equal(0, BitConverter.ToInt32(bytes, otherIcon));
            bytes[aliasIcon] = 7;
            bytes[otherIcon] = 4;
            foreach (int selected in new[] { 9, unchecked((int)0x8000000a) }) {
                BitConverter.GetBytes(selected).CopyTo(bytes, selection);
                using var document = AccessDocument.Load(new MemoryStream(bytes));
                int id = document.Catalog["AddedLookup"].NativeId;
                document.Queries["AddedLookup"].Rename("RenamedLookup");
                document.Queries.Remove("LookupItem");
                using var output = new MemoryStream();
                document.Save(output);
                output.Position = 0;
                using var copy = AccessDocument.Load(output);
                Assert.Equal(id, copy.Catalog["RenamedLookup"].NativeId);
                using (var categories = copy.SystemTables["MSysNavPaneGroupCategories"].OpenDataReader()) {
                    var selections = new List<int>();
                    while (categories.Read())
                        if (categories["SelectedObjectID"] is int value) selections.Add(value);
                    Assert.Equal(new[] { selected }, selections);
                }
                using (var links = copy.SystemTables["MSysNavPaneGroupToObjects"].OpenDataReader()) {
                    var icons = new Dictionary<int, int>();
                    while (links.Read()) {
                        if ((int)links["ObjectID"] == id) icons.Add((int)links["Id"], (int)links["Icon"]);
                        Assert.NotEqual(10, (int)links["Id"]);
                    }
                    Assert.Equal(0, icons[9]);
                    Assert.Equal(7, icons[11]);
                }
                if (selected == 9) {
                    copy.Queries.Remove("RenamedLookup");
                    using var deleted = new MemoryStream();
                    copy.Save(deleted);
                    deleted.Position = 0;
                    using var reopened = AccessDocument.Load(deleted);
                    Assert.Empty(reopened.Queries);
                    using var categories = reopened.SystemTables["MSysNavPaneGroupCategories"].OpenDataReader();
                    while (categories.Read()) Assert.True(categories.IsDBNull(3));
                    continue;
                }
                Assert.Throws<NotSupportedException>(() => copy.Queries.Remove("RenamedLookup"));
                using var unchanged = new MemoryStream();
                copy.Save(unchanged);
                Assert.Equal(output.ToArray(), unchanged.ToArray());
            }
        }

        [Theory]
        [InlineData("CustomGroups.mdb.gz", 184193, 7)]
        [InlineData("CustomGroups.accdb.gz", 278401, 7)]
        [InlineData("CustomGroups.mdb.gz", 184193, 9)]
        [InlineData("CustomGroups.accdb.gz", 278401, 9)]
        public void RemovingSelectedCustomShortcutClearsOnlyRemovedLinks(string fixture, int start, int defaultSelection) {
            using var input = DesktopDatabase(fixture);
            var bytes = input.ToArray();
            // The final category row uses variable-width fields. Shorten Custom to Cust
            // to make room for a selected shortcut without relocating the record.
            Assert.Equal("Custom", System.Text.Encoding.Unicode.GetString(bytes, start + 6, 12));
            BitConverter.GetBytes(4).CopyTo(bytes, start + 14);
            BitConverter.GetBytes(11).CopyTo(bytes, start + 18);
            bytes[start + 38] = 18;
            bytes[start + 40] = 14;
            bytes[start + 48] |= 8;
            BitConverter.GetBytes(defaultSelection).CopyTo(bytes, start + 59);
            using var db = AccessDocument.Load(new MemoryStream(bytes));
            using (db.BeginUpdate()) db.Queries.Remove("AddedLookup");
            using var rolledBack = new MemoryStream();
            db.Save(rolledBack);
            Assert.Equal(bytes, rolledBack.ToArray());

            db.Queries.Remove("AddedLookup");
            using var output = new MemoryStream();
            db.Save(output);
            output.Position = 0;
            using var reopened = AccessDocument.Load(output);
            Assert.Equal("LookupItem", Assert.Single(reopened.Queries).Name);
            using var categories = reopened.SystemTables["MSysNavPaneGroupCategories"].OpenDataReader();
            var selections = new Dictionary<int, int?>();
            while (categories.Read()) {
                int id = (int)categories["Id"];
                selections.Add(id, categories["SelectedObjectID"] as int?);
                if (id == 6) Assert.Equal("Cust", categories["Name"]);
            }
            Assert.Equal(defaultSelection == 7 ? (int?)7 : null, selections[5]);
            Assert.Null(selections[6]);

            // The same shortcut selected by a category that does not own it is ambiguous.
            BitConverter.GetBytes(11).CopyTo(bytes, start + 59);
            using var invalid = AccessDocument.Load(new MemoryStream(bytes));
            Assert.Throws<NotSupportedException>(() => invalid.Queries.Remove("AddedLookup"));
            using var unchanged = new MemoryStream();
            invalid.Save(unchanged);
            Assert.Equal(bytes, unchanged.ToArray());
        }

        [Theory]
        [InlineData("CustomGroups.mdb.gz")]
        [InlineData("CustomGroups.accdb.gz")]
        public void NavigationEditsRetainAliasesAndRemoveOnlyMatchingShortcuts(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var document = AccessDocument.Load(input);
            var retained = document.Queries["AddedLookup"];
            int retainedId = document.Catalog[retained.Name].NativeId;
            int removedId = document.Catalog["LookupItem"].NativeId;

            static (int Id, int Group, string? Alias, int Position)[] Links(AccessDocument db, int objectId) {
                using var rows = db.SystemTables["MSysNavPaneGroupToObjects"].OpenDataReader();
                var result = new List<(int, int, string?, int)>();
                while (rows.Read()) {
                    if ((int)rows["ObjectID"] != objectId) continue;
                    result.Add(((int)rows["Id"], (int)rows["GroupID"], rows["Name"] as string, (int)rows["Position"]));
                }
                return result.OrderBy(link => link.Item1).ToArray();
            }

            var before = Links(document, retainedId);
            Assert.Equal(2, before.Length);
            Assert.Single(before, link => link.Alias == "Customer shortcut");
            int defaultGroup = before.Single(link => link.Alias == null).Group;
            Assert.Equal(2, Links(document, removedId).Length);
            using (document.BeginUpdate()) {
                retained.Rename("Temporary");
                document.Queries.Remove("Temporary");
            }
            using var rolledBack = new MemoryStream();
            document.Save(rolledBack);
            Assert.Equal(input.ToArray(), rolledBack.ToArray());

            retained.Rename("RenamedLookup");
            document.Queries.Remove("LookupItem");
            document.Queries.Add("CustomerIds", new AccessSelect(document.Tables["Customers"].Columns["CustomerId"]));
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Equal(retainedId, copy.Catalog["RenamedLookup"].NativeId);
            Assert.Equal(before, Links(copy, retainedId));
            Assert.Empty(Links(copy, removedId));
            var added = Assert.Single(Links(copy, copy.Catalog["CustomerIds"].NativeId));
            Assert.Equal(defaultGroup, added.Group);
            Assert.Null(added.Alias);
        }

        [Theory]
        [InlineData("DelimitedActions.mdb.gz", true)]
        [InlineData("DelimitedActions.accdb.gz", false)]
        public void DaoActionParametersKeepEachDeclarationStyleAcrossEdits(string fixture, bool bracketedValue) {
            using var input = DesktopDatabase(fixture);
            using var database = AccessDocument.Load(input);
            var update = database.Queries["ChangeById"];
            var delete = database.Queries["RemoveById"];
            var fields = database.Tables["Customers"].Columns;
            Assert.Equal(new[] { "[MatchId]", bracketedValue ? "[NewName]" : "NewName" }, update.Parameters.Select(p => p.Name));
            Assert.Contains("SET [Last Name] = [NewName]", update.Sql);
            var assignment = update.NativeRecords.Single(r => r.Attribute == 6).NativeBytes.GetBytes();
            using (database.BeginUpdate()) {
                update.Replace(AccessAction.UpdateWhereEqual(fields["CustomerId"], "LookupId", fields["Last Name"], "NewName"));
                Assert.Equal("[LookupId]", update.Parameters[0].Name);
                Assert.Equal(assignment, update.NativeRecords.Single(r => r.Attribute == 6).NativeBytes.GetBytes());
            }
            Assert.Equal("[MatchId]", update.Parameters[0].Name);
            update.Replace(AccessAction.UpdateWhereEqual(fields["Last Name"], "InputName", fields["Price"], "InputPrice"));
            delete.Replace(AccessAction.DeleteWhereEqual(fields["CustomerId"], "InputId"));
            using var output = new MemoryStream();
            database.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = copy.Queries["ChangeById"];
            Assert.Equal(new[] { "[InputName]", bracketedValue ? "[InputPrice]" : "InputPrice" }, saved.Parameters.Select(p => p.Name));
            Assert.Equal("PARAMETERS [InputName] Text(255), [InputPrice] Currency;\n" +
                "UPDATE [Customers] SET [Price] = [InputPrice]\nWHERE [Customers].[Last Name] = [InputName];", saved.Sql);
            var removed = copy.Queries["RemoveById"];
            Assert.Equal("[InputId]", Assert.Single(removed.Parameters).Name);
            Assert.Equal("PARAMETERS [InputId] Long;\nDELETE FROM [Customers]\nWHERE [Customers].[CustomerId] = [InputId];", removed.Sql);
        }

        [Theory]
        [InlineData("DelimitedSelect.mdb.gz", "[PickPrice]")]
        [InlineData("DelimitedSelect.accdb.gz", "PickPrice")]
        public void DaoSelectBindsAliasesToSuppliedFormAndReportRows(string fixture, string priceParameter) {
            using var input = DesktopDatabase(fixture);
            using var database = AccessDocument.Load(input);
            var query = database.Queries["ByName"];
            var original = query.NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray();
            var fields = database.Tables["Customers"].Columns;
            AccessDesign Layout() => new AccessDesign("Example", 5000, 450).Bind(query)
                .TextBox("Person", fields["Last Name"], 0, 0, 1800, 360)
                .CalculatedTextBox("Twice", AccessExpression.Parse("=[Price]*2"), 2000, 0, 1200, 360);
            database.Forms.Add("Entry", Layout());
            database.Reports.Add("Listing", Layout());
            using var output = new MemoryStream();
            database.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = copy.Queries["ByName"];
            Assert.Equal(new[] { "[PickId]", priceParameter }, saved.Parameters.Select(p => p.Name));
            Assert.Equal(original, saved.NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray());
            var clock = new DateTime(2026, 1, 1);
            var culture = System.Globalization.CultureInfo.InvariantCulture;
            var rows = new[] { new AccessRowValues { ["ContactName"] = "Pear", ["Price"] = 4m, ["CustomerId"] = 100 } };
            var plan = copy.Reports["Listing"].PrepareReport();
            var detail = Assert.Single(plan.Evaluate("ByName", rows, culture, clock));
            Assert.Equal("Pear", detail.Values["Person"]);
            Assert.Equal(8m, detail.Values["Twice"]);
            var drawing = copy.Forms["Entry"].CreateFormPreview("ByName", rows[0], culture, clock);
            var svg = System.Xml.Linq.XDocument.Parse(OfficeIMO.Drawing.OfficeDrawingSvgExporter.ToSvg(drawing));
            Assert.Equal(new[] { "Pear", "8" }, svg.Descendants(System.Xml.Linq.XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value));
            rows[0] = new AccessRowValues { ["Last Name"] = "Pear", ["Price"] = 4m, ["CustomerId"] = 100 };
            Assert.Throws<KeyNotFoundException>(() => plan.Evaluate("ByName", rows, culture, clock).ToArray());
        }

        [Theory]
        [InlineData("DelimitedSelect.mdb.gz")]
        [InlineData("DelimitedSelect.accdb.gz")]
        public void ReplacingSelectRetainsDelimitersByPositionAndAcceptsChangedParameterCounts(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var database = AccessDocument.Load(input);
            var fields = database.Tables["Customers"].Columns;
            database.Queries["AddedLookup"].Replace(new AccessSelect(fields["CustomerId"], fields["Price"])
                .WhereEqual(fields["Price"], "FloorPrice").WhereEqual(fields["CustomerId"], "FilterId"));
            database.Queries["ByName"].Replace(new AccessSelect(fields["Last Name"], fields["Price"])
                .As(fields["Last Name"], "Label").WhereEqual(fields["CustomerId"], "LookupId"));
            using var output = new MemoryStream();
            database.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var expanded = copy.Queries["AddedLookup"];
            Assert.Equal(new[] { "[FloorPrice]", "FilterId" }, expanded.Parameters.Select(p => p.Name));
            Assert.Contains("WHERE [Customers].[Price] = [FloorPrice] AND [Customers].[CustomerId] = [FilterId]", expanded.Sql);
            var shortened = copy.Queries["ByName"];
            Assert.Equal("[LookupId]", Assert.Single(shortened.Parameters).Name);
            Assert.Contains("WHERE [Customers].[CustomerId] = [LookupId]", shortened.Sql);
        }

        public static IEnumerable<object[]> DesktopUpdateTypes() {
            var types = new[] { AccessDataType.Int32, AccessDataType.ShortText, AccessDataType.Currency, AccessDataType.DateTime };
            foreach (var fixture in new[] { "LocalQueries.mdb.gz", "LocalQueries.accdb.gz" })
                foreach (var filter in types)
                    foreach (var assignment in types)
                        yield return new object[] { fixture, filter, assignment };
        }

        [Theory]
        [MemberData(nameof(DesktopUpdateTypes))]
        public void RebuildAccessSavedUpdateOnAnotherTable(string fixture, AccessDataType filter, AccessDataType type) {
            using var input = DesktopDatabase(fixture);
            using var document = AccessDocument.Load(input);
            document.Queries.Remove("LookupItem");
            var other = document.Tables["Other"];
            var fields = other.Columns;
            var target = fields.Add("Last Name", type);
            var match = filter == AccessDataType.Int32 ? fields["ItemId"] : fields.Add("LookupKey", filter);
            var update = document.Queries["ChangeById"];
            var id = document.Catalog[update.Name].NativeId;
            var original = update.Sql;
            var predicate = update.NativeRecords.Single(r => r.Attribute == 8);
            Guid? Source() => document.Dependencies.Single(d => d.SourceObjectId == update.Id && d.Kind == "query-table").TargetObjectId;
            var replacement = AccessAction.UpdateWhereEqual(match, "MatchId", target, "NewName");
            using (document.BeginUpdate()) {
                update.Replace(replacement);
                Assert.Equal(other.Id, Source());
            }
            Assert.Equal(document.Tables["Customers"].Id, Source());
            Assert.Equal(original, update.Sql);
            Assert.Equal(predicate.NativeBytes.GetBytes(), update.NativeRecords.Single(r => r.Attribute == 8).NativeBytes.GetBytes());
            update.Replace(replacement);
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var changed = copy.Queries[update.Name];
            Assert.Equal(id, copy.Catalog[changed.Name].NativeId);
            Assert.Contains($"[Other].[{match.Name}] = [MatchId]", changed.Sql);
            Assert.Equal(new[] { filter, type }, changed.Parameters.Select(p => p.DataType));
            if (filter == AccessDataType.ShortText || type == AccessDataType.ShortText) {
                int? Width(string name) => changed.NativeRecords.Single(r => r.Attribute == 2 && r.Name1 == name).Extra;
                Assert.Equal(filter == AccessDataType.ShortText ? 255 : (int?)null, Width("MatchId"));
                Assert.Equal(type == AccessDataType.ShortText ? 255 : 0, Width("NewName"));
                Assert.Equal(predicate.Extra, changed.NativeRecords.Single(r => r.Attribute == 8).Extra);
                var customers = copy.Tables["Customers"].Columns;
                changed.Replace(AccessAction.UpdateWhereEqual(customers["CustomerId"], "MatchId", customers["Last Name"], "NewName"));
                Assert.Equal(original, changed.Sql);
                Assert.Null(Width("MatchId"));
                Assert.Equal(255, Width("NewName"));
            } else {
                Assert.All(changed.NativeRecords, r => Assert.Null(r.Extra));
            }
        }

        [Theory]
        [InlineData("LocalQueries.mdb.gz", false)]
        [InlineData("LocalQueries.mdb.gz", true)]
        [InlineData("LocalQueries.accdb.gz", false)]
        [InlineData("LocalQueries.accdb.gz", true)]
        public void RetargetUpdateAfterRemovingItsLastTextParameter(string fixture, bool matchText) {
            using var input = DesktopDatabase(fixture);
            using var source = AccessDocument.Load(input);
            source.Queries.Remove("LookupItem");
            var customers = source.Tables["Customers"].Columns;
            var other = source.Tables["Other"].Columns;
            other.Add("LookupKey", AccessDataType.ShortText, 50);
            other.Add("Revised", AccessDataType.DateTime);
            var original = source.Queries["ChangeById"];
            var extra = original.NativeRecords.Single(r => r.Attribute == 8).Extra;
            Assert.True(extra > 0);
            original.Replace(AccessAction.UpdateWhereEqual(customers["CustomerId"], "MatchId", customers["Price"], "NewPrice"));
            using var first = new MemoryStream();
            source.Save(first);
            first.Position = 0;
            using var document = AccessDocument.Load(first);
            var query = document.Queries["ChangeById"];
            Assert.Equal(new[] { AccessDataType.Int32, AccessDataType.Currency }, query.Parameters.Select(p => p.DataType));
            Assert.Equal(extra, query.NativeRecords.Single(r => r.Attribute == 8).Extra);
            var fields = document.Tables["Other"].Columns;
            var match = fields[matchText ? "LookupKey" : "ItemId"];
            query.Replace(AccessAction.UpdateWhereEqual(match, "Pick", fields["Revised"], "Stamp"));
            using var second = new MemoryStream();
            document.Save(second);
            second.Position = 0;
            using var copy = AccessDocument.Load(second);
            var saved = copy.Queries["ChangeById"];
            Assert.Contains($"WHERE [Other].[{match.Name}] = [Pick]", saved.Sql);
            Assert.Equal(new[] { match.DataType, AccessDataType.DateTime }, saved.Parameters.Select(p => p.DataType));
            Assert.Equal(copy.Tables["Other"].Id, copy.Dependencies.Single(d => d.SourceObjectId == saved.Id && d.Kind == "query-table").TargetObjectId);
            if (matchText) {
                Assert.Equal(extra, saved.NativeRecords.Single(r => r.Attribute == 8).Extra);
                Assert.Equal(255, saved.NativeRecords.Single(r => r.Attribute == 2 && r.Name1 == "Pick").Extra);
                Assert.Equal(0, saved.NativeRecords.Single(r => r.Attribute == 2 && r.Name1 == "Stamp").Extra);
            } else {
                Assert.All(saved.NativeRecords, r => Assert.Null(r.Extra));
            }
        }

        [Theory]
        [InlineData("LocalQueries.mdb.gz")]
        [InlineData("LocalQueries.accdb.gz")]
        public void ReplaceAccessSavedUpdateFilterAcrossParameterTypes(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var document = AccessDocument.Load(input);
            var fields = document.Tables["Customers"].Columns;
            var update = document.Queries["ChangeById"];
            var extra = update.NativeRecords.Single(r => r.Attribute == 8).Extra;
            var assignment = update.NativeRecords.Single(r => r.Attribute == 6).NativeBytes.GetBytes();
            update.Replace(AccessAction.UpdateWhereEqual(fields["CustomerId"], "AnotherKey", fields["Last Name"], "NewName"));
            Assert.Equal(assignment, update.NativeRecords.Single(r => r.Attribute == 6).NativeBytes.GetBytes());
            Assert.Contains("[Customers].[CustomerId] = [AnotherKey]", update.Sql);
            update.Replace(AccessAction.UpdateWhereEqual(fields["Last Name"], "MatchName", fields["Price"], "NewPrice"));
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var changed = copy.Queries["ChangeById"];
            Assert.Contains("[Customers].[Last Name] = [MatchName]", changed.Sql);
            Assert.Equal(new[] { "MatchName", "NewPrice" }, changed.Parameters.Select(p => p.Name));
            Assert.Equal(AccessDataType.ShortText, changed.Parameters[0].DataType);
            Assert.Equal(AccessDataType.Currency, changed.Parameters[1].DataType);
            Assert.Equal(extra, changed.NativeRecords.Single(r => r.Attribute == 8).Extra);
            changed.Replace(AccessAction.UpdateWhereEqual(copy.Tables["Customers"].Columns["CustomerId"],
                "IdAgain", copy.Tables["Customers"].Columns["Last Name"], "NewName"));
            Assert.Contains("[Customers].[CustomerId] = [IdAgain]", changed.Sql);
            Assert.Equal(AccessDataType.Int32, changed.Parameters[0].DataType);
            Assert.Null(changed.NativeRecords.Single(r => r.Attribute == 2 && r.Name1 == "IdAgain").Extra);
        }

        [Theory]
        [InlineData("LocalQueries.mdb.gz")]
        [InlineData("LocalQueries.accdb.gz")]
        public void AccessSavedActionEditsPreservePredicateOptionsAndSiblingQueries(string fixture) {
            using var input = DesktopDatabase(fixture);
            using var document = AccessDocument.Load(input);
            var fields = document.Tables["Customers"].Columns;
            var id = fields["CustomerId"];
            var update = document.Queries["ChangeById"];
            var delete = document.Queries["RemoveById"];
            var predicate = update.NativeRecords.Single(r => r.Attribute == 8);
            var options = delete.NativeRecords.Single(r => r.Attribute == 3);
            Assert.True(predicate.Extra > 0);
            Assert.Equal((short)1, options.Flag);
            Assert.True(document.Capabilities.Single(c => c.Operation == "native.query.edit").IsSupported);
            using (document.BeginUpdate()) {
                update.Replace(AccessAction.UpdateWhereEqual(fields["Last Name"], "MatchName", fields["Price"], "NewPrice"));
                Assert.Contains("[MatchName] Text(255)", update.Sql);
                Assert.Contains("[Customers].[Last Name] = [MatchName]", update.Sql);
                Assert.Equal(predicate.Extra, update.NativeRecords.Single(r => r.Attribute == 8).Extra);
            }
            Assert.Equal(predicate.NativeBytes.GetBytes(), update.NativeRecords.Single(r => r.Attribute == 8).NativeBytes.GetBytes());
            Assert.Empty(document.ChangeJournal);
            using (document.BeginUpdate()) {
                update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", fields["Last Name"], "UpdatedName"));
                Assert.Contains("[UpdatedName] Text(255)", update.Sql);
                delete.Rename("RemoveCustomer");
            }
            Assert.Same(delete, document.Queries["RemoveById"]);
            Assert.Contains("[NewName] Text(255)", update.Sql);
            update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", fields["Price"], "NewPrice"));
            delete.Replace(AccessAction.DeleteWhereEqual(id, "RemoveId"));
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var changed = copy.Queries["ChangeById"];
            Assert.Contains("SET [Price] = [NewPrice]", changed.Sql);
            Assert.Equal(AccessDataType.Currency, changed.Parameters[1].DataType);
            Assert.Equal(predicate.NativeBytes.GetBytes(), changed.NativeRecords.Single(r => r.Attribute == 8).NativeBytes.GetBytes());
            var removed = copy.Queries["RemoveById"];
            Assert.Equal("RemoveId", Assert.Single(removed.Parameters).Name);
            Assert.Equal(options.NativeBytes.GetBytes(), removed.NativeRecords.Single(r => r.Attribute == 3).NativeBytes.GetBytes());
            foreach (string sibling in new[] { "LookupItem", "AddedLookup", "ByName" })
                Assert.Equal(document.Queries[sibling].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray(),
                    copy.Queries[sibling].NativeRecords.Select(r => r.NativeBytes.GetBytes()).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ChangeLocalQueryDefinitionsWithoutRunningThem(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = model.Tables.Add("Items");
            items.Columns.Add("KeyId", AccessDataType.Int32);
            items.Columns.Add("Title", AccessDataType.ShortText);
            items.AppendRow(new AccessRowValues { ["KeyId"] = 1, ["Title"] = "Original" });
            model.Tables.Add("Other").Columns.Add("KeyId", AccessDataType.Int32);
            using var input = new MemoryStream();
            model.Save(input);
            using var document = AccessDocument.Load(input);
            var id = document.Tables["Items"].Columns["KeyId"];
            var label = document.Tables["Items"].Columns["Title"];
            var other = document.Tables["Other"].Columns["KeyId"];
            var change = document.Queries.Add("Change", AccessAction.UpdateWhereEqual(id, "OldKey", label, "OldTitle"));
            var remove = document.Queries.Add("DeleteRow", AccessAction.DeleteWhereEqual(other, "OldKey"));
            var pivot = document.Queries.Add("Totals", new AccessCrosstab(label, id, label));
            int nativeId = document.Catalog["Change"].NativeId;
            using (document.BeginUpdate()) {
                remove.Replace(AccessAction.DeleteWhereEqual(id, "InputKey"));
                document.Queries.Remove("Totals");
                change.Rename("Temporary");
            }
            Assert.Same(pivot, document.Queries["Totals"]);
            Assert.Equal("OldKey", Assert.Single(remove.Parameters).Name);
            Assert.Equal("Change", change.Name);
            Assert.Throws<NotSupportedException>(() => change.Replace(AccessAction.DeleteWhereEqual(id, "InputKey")));
            change.Replace(AccessAction.UpdateWhereEqual(id, "InputKey", label, "InputTitle"));
            change.Rename("EditTitle");
            remove.Replace(AccessAction.DeleteWhereEqual(id, "InputKey"));
            pivot.Replace(new AccessCrosstab(label, id, id));
            Assert.All(document.Dependencies.Where(d => d.Kind == "query-table"),
                d => Assert.Equal(document.Tables["Items"].Id, d.TargetObjectId));
            using var output = new MemoryStream();
            document.Save(output);
            using var copy = AccessDocument.Load(output);
            Assert.Equal(nativeId, copy.Catalog["EditTitle"].NativeId);
            Assert.Equal(new[] { "InputKey", "InputTitle" }, copy.Queries["EditTitle"].Parameters.Select(p => p.Name));
            Assert.Equal(remove.Sql, copy.Queries["DeleteRow"].Sql);
            Assert.Contains("Count([KeyId])", copy.Queries["Totals"].Sql);
            copy.Queries.Remove("DeleteRow");
            Assert.Equal(2, copy.Queries.Count);
            using var rows = copy.Tables["Items"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal("Original", rows["Title"]);
            Assert.False(rows.Read());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AddFirstNativeSelectAndRestoreAnUncommittedAddition(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Items").Columns.Add("KeyId", AccessDataType.Int32);
            using var input = new MemoryStream();
            model.Save(input);
            using var document = AccessDocument.Load(input);
            var id = document.Tables["Items"].Columns["KeyId"];
            var select = new AccessSelect(id).WhereEqual(id, "FilterId");
            AccessQueryDefinition discarded;
            using (document.BeginUpdate()) {
                discarded = document.Queries.Add("Discard", select);
                Assert.Equal(discarded.Id, Assert.Single(document.Dependencies).SourceObjectId);
            }
            Assert.Empty(document.Queries);
            Assert.Empty(document.Dependencies);
            Assert.Throws<InvalidOperationException>(() => discarded.Rename("Detached"));
            Assert.Throws<NotSupportedException>(() => document.Queries.Add("Raw", "SELECT 1"));
            using (document.BeginUpdate()) {
                var remote = document.Queries.Add("Remote", new AccessPassThrough("SELECT 1 AS Example"));
                Assert.Empty(document.Dependencies);
                Assert.Throws<NotSupportedException>(() => document.Queries.Add("Another", select));
                remote.Replace(new AccessPassThrough("SELECT 2 AS Example"));
                remote.Rename("RemoteRevised");
                Assert.Equal("SELECT 2 AS Example", document.Queries["RemoteRevised"].Sql);
            }
            Assert.Empty(document.Queries);
            var first = document.Queries.Add("FirstLookup", select);
            var second = document.Queries.Add("SecondLookup", new AccessSelect(id));
            Assert.NotEqual(document.Catalog[first.Name].NativeId, document.Catalog[second.Name].NativeId);
            first.Rename("ActiveLookup");
            document.Queries.Remove(second.Name);
            using var output = new MemoryStream();
            document.Save(output);
            using var reopened = AccessDocument.Load(output);
            var saved = Assert.Single(reopened.Queries);
            Assert.Equal("ActiveLookup", saved.Name);
            Assert.Equal("FilterId", Assert.Single(saved.Parameters).Name);
            Assert.Equal(first.Sql, saved.Sql);
            Assert.Equal(reopened.Tables["Items"].Id, Assert.Single(reopened.Dependencies).TargetObjectId);
        }

        [Fact]
        public void NativeReplacementRefusesUnparsedSiblingSql() {
            using var model = AccessDocument.Create();
            var id = model.Tables.Add("Customers").Columns.Add("Id", AccessDataType.Int32);
            model.Queries.Add("Listing", new AccessSelect(id));
            model.Queries.Add("Remote", new AccessPassThrough("SELECT * FROM Listing"));
            using var input = new MemoryStream();
            model.Save(input);
            using var database = AccessDocument.Load(input);
            var field = database.Tables["Customers"].Columns["Id"];
            Assert.Throws<NotSupportedException>(() => database.Queries["Listing"].Rename("Renamed"));
            Assert.Throws<NotSupportedException>(() => database.Queries.Remove("Listing"));
            Assert.Throws<NotSupportedException>(() => database.Queries["Listing"].Replace(new AccessSelect(field).OrderBy(field)));
            Assert.Empty(database.ChangeJournal);
            using var copy = new MemoryStream();
            database.Save(copy);
            Assert.Equal(input.ToArray(), copy.ToArray());
            var remote = database.Queries["Remote"];
            remote.Replace(new AccessPassThrough("SELECT 2 AS Example"));
            remote.Rename("RemoteRevised");
            using var savedRemote = new MemoryStream();
            database.Save(savedRemote);
            savedRemote.Position = 0;
            using var reopened = AccessDocument.Load(savedRemote);
            Assert.Equal("SELECT 2 AS Example", reopened.Queries["RemoteRevised"].Sql);
            reopened.Queries.Remove("RemoteRevised");
            reopened.Queries["Listing"].Rename("Renamed");
            Assert.Equal("Renamed", Assert.Single(reopened.Queries).Name);
        }

        [Fact]
        public void UnparsedSqlBlocksChangesToPotentialDependencies() {
            using var document = AccessDocument.Create();
            var id = document.Tables.Add("Items").Columns.Add("Id", AccessDataType.Int32);
            var listing = document.Queries.Add("Listing", new AccessSelect(id));
            Assert.Throws<ArgumentException>(() => document.Queries.Add("items", "SELECT * FROM Listing"));
            var reference = document.Queries.Add("Reference", "SELECT * FROM Listing");
            Assert.Throws<NotSupportedException>(() => listing.Rename("Other"));
            Assert.Throws<NotSupportedException>(() => listing.Replace(new AccessSelect(id).OrderBy(id)));
            Assert.Throws<NotSupportedException>(() => document.Queries.Remove("Listing"));
            Assert.Equal("SELECT * FROM Listing", reference.Sql);
            reference.Replace(new AccessSelect(id));
            document.Queries.Remove("Listing");
            Assert.Same(reference, Assert.Single(document.Queries));
        }

        [Fact]
        public void InvalidBindingsLeaveNoQuery() {
            using var document = AccessDocument.Create();
            using var foreign = AccessDocument.Create();
            var id = document.Tables.Add("Items").Columns.Add("Id", AccessDataType.Int32);
            var other = foreign.Tables.Add("Items").Columns.Add("Id", AccessDataType.Int32);
            var select = new AccessSelect(id);
            AccessSelect stale;
            using (document.BeginUpdate()) {
                var temporary = id.Table.Columns.Add("Small", AccessDataType.Int16);
                stale = select.OrderBy(temporary);
            }
            id.Table.Columns.Add("Small", AccessDataType.Int16);
            Assert.Throws<InvalidOperationException>(() => document.Queries.Add("Stale", stale));
            var memo = id.Table.Columns.Add("Memo", AccessDataType.LongText);
            Assert.Throws<NotSupportedException>(() => select.OrderBy(memo));
            var blob = id.Table.Columns.Add("Blob", AccessDataType.Binary);
            Assert.Throws<NotSupportedException>(() => select.OrderBy(blob));
            Assert.Throws<ArgumentException>(() => select.OrderBy(other));
            Assert.Throws<ArgumentException>(() => document.Queries.Add("Q", new AccessSelect(other)));
            Assert.Throws<ArgumentException>(() => document.Queries.Add("items", select));
            Assert.Throws<ArgumentException>(() => select.WhereEqual(id, "ID"));
            Assert.Throws<ArgumentException>(() => select.WhereEqual(id, "p").WhereEqual(id, "P"));
            Assert.Throws<ArgumentException>(() => select.WhereEqual(id, "p] OR True"));
            Assert.Empty(document.Queries);
        }
    }
}
