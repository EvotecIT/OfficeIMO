using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessSchemaEditTests {
        [Fact]
        public void ACompressionMarkerCannotRedirectARequiredRuleToADifferentColumn() {
            using var document = LoadInventory(AccessFileFormat.Mdb);
            var products = document.Tables["Products"];
            var other = products.Columns.Add("A", AccessDataType.Int32);
            Assert.Throws<NotSupportedException>(() => products.Columns["Code"].Rename("\uFEFFA"));
            Assert.False(other.IsRequired);
            using var output = new MemoryStream();
            document.Save(output);
            using var read = AccessDocument.Load(output);
            var columns = read.Tables["Products"].Columns;
            Assert.True(columns["Code"].IsRequired);
            Assert.False(columns["A"].IsRequired);
        }

        [Fact]
        public void RenamingAndDroppingAFieldRetainsExplicitFalseRulesOnAnotherField() {
            using var document = LoadInventory(AccessFileFormat.Accdb);
            var products = document.Tables["Products"];
            var stock = products.Columns["Stock"];
            stock.IsRequired = true;
            stock.IsRequired = false;
            products.Columns["Code"].Rename("LongerLabel");
            using var first = new MemoryStream();
            document.Save(first);
            using var renamed = AccessDocument.Load(first);
            var table = renamed.Tables["Products"];
            Assert.True(table.Columns["LongerLabel"].IsRequired);
            Assert.Equal(false, table.Columns["Stock"].Properties["Required"]);
            table.Columns.Remove("LongerLabel");
            using var last = new MemoryStream();
            renamed.Save(last);
            using var result = AccessDocument.Load(last);
            Assert.Equal(false, result.Tables["Products"].Columns["Stock"].Properties["Required"]);
        }

        [Fact]
        public void PendingEditsCannotBeRetargetedToAnotherPrimaryKey() {
            using var model = AccessDocument.Create();
            var source = model.Tables.Add("Data");
            source.Columns.Add("Id", AccessDataType.Int32);
            source.Columns.Add("Alternate", AccessDataType.Int32);
            source.Indexes.AddPrimaryKey("PK", "Id");
            source.AppendRow(new AccessRowValues { ["Id"] = 1, ["Alternate"] = 2 });
            source.AppendRow(new AccessRowValues { ["Id"] = 2, ["Alternate"] = 1 });
            using var output = new MemoryStream();
            model.Save(output);
            using var document = AccessDocument.Load(output);
            var data = document.Tables["Data"];
            using (var edit = document.BeginUpdate()) {
                data.EditRows(new[] { AccessRowEdit.Delete(1) });
                Assert.Throws<InvalidOperationException>(() => data.Indexes.Remove("PK"));
                edit.Commit();
            }
            using var rows = data.OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal(2, rows["Id"]);
            Assert.False(rows.Read());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void SchemaChangesProtectTheSystemCatalog(AccessFileFormat format) {
            using var document = LoadInventory(format);
            var parent = document.Tables["Groups"];
            var system = document.SystemTables["MSysQueries"];
            Assert.Throws<NotSupportedException>(() =>
                document.Relationships.Add("Unsafe", parent.Columns["Id"], system.Columns["ObjectId"]));
            Assert.Throws<NotSupportedException>(() => parent.Rename("MSysReserved"));
            Assert.Empty(document.ChangeJournal);
        }

        private static AccessDocument LoadInventory(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var parent = model.Tables.Add("Groups");
            parent.Columns.Add("Id", AccessDataType.Int32);
            parent.Indexes.AddPrimaryKey("PK", "Id");
            parent.AppendRow(new AccessRowValues { ["Id"] = 1 });
            var child = model.Tables.Add("Products");
            child.Columns.AddAutoNumber("Id");
            child.Columns.Add("Owner", AccessDataType.Int32);
            child.Columns.Add("Stock", AccessDataType.Int16);
            child.Columns.Add("Code", AccessDataType.ShortText, 18).IsRequired = true;
            child.Indexes.AddPrimaryKey("PK", "Id");
            child.AppendRow(new AccessRowValues { ["Owner"] = 1, ["Stock"] = (short)708, ["Code"] = "Widget" });
            using var output = new MemoryStream();
            model.Save(output);
            return AccessDocument.Load(output);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void RollbackRestoresOriginalCatalogAndColumnIdentities(AccessFileFormat format) {
            using var document = LoadInventory(format);
            var products = document.Tables["Products"];
            var code = products.Columns["Code"];
            var stock = products.Columns["Stock"];
            using var before = new MemoryStream();
            document.Save(before);
            using (document.BeginUpdate()) {
                products.Rename("Inventory");
                code.Rename("Label");
                stock.ChangeType(AccessDataType.Int32);
                products.Columns.Remove("Label");
                document.Tables.Remove("Inventory");
            }
            Assert.Same(products, document.Tables["Products"]);
            Assert.Same(code, products.Columns["Code"]);
            Assert.Same(stock, products.Columns["Stock"]);
            Assert.Equal(AccessDataType.Int16, stock.DataType);
            Assert.Empty(document.ChangeJournal);
            using var after = new MemoryStream();
            document.Save(after);
            Assert.Equal(before.ToArray(), after.ToArray());

            Assert.Throws<ArgumentException>(() => code.ChangeType(AccessDataType.ShortText, 2));
            Assert.Equal(18, code.MaxLength);
            products.Rename("Inventory");
            code.Rename("Label");
            code.ChangeType(AccessDataType.ShortText, 25);
            stock.ChangeType(AccessDataType.Int32);
            products.EditRows(new[] { AccessRowEdit.Update(1, new AccessRowValues { ["Stock"] = 90000 }) });
            using var output = new MemoryStream();
            document.Save(output);
            using var read = AccessDocument.Load(output);
            var table = read.Tables["Inventory"];
            Assert.True(table.Columns["Label"].IsRequired);
            Assert.Equal(25, table.Columns["Label"].MaxLength);
            using var rows = table.OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal("Widget", rows["Label"]);
            Assert.Equal(90000, rows["Stock"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void RelationshipChangesProtectRowsAndReferencesAndRollbackBothLinks(AccessFileFormat format) {
            using var document = LoadInventory(format);
            var parent = document.Tables["Groups"];
            var child = document.Tables["Products"];
            var foreign = child.Columns["Owner"];
            var relation = document.Relationships.Add("GroupProducts", parent.Columns["Id"], foreign);
            Assert.Same(foreign, Assert.Single(child.Indexes["GroupProducts"].Columns));
            Assert.Throws<NotSupportedException>(() => parent.Rename("Moved"));
            Assert.Throws<NotSupportedException>(() => document.Tables.Remove("Groups"));
            Assert.Throws<NotSupportedException>(() => child.Columns.Remove("Owner"));
            Assert.Throws<NotSupportedException>(() => parent.Indexes.Remove("PK"));
            using (document.BeginUpdate()) {
                document.Relationships.Remove("GroupProducts");
                Assert.Single(child.Indexes);
                Assert.Single(parent.Indexes);
            }
            Assert.Same(relation, Assert.Single(document.Relationships));
            Assert.True(child.Indexes["GroupProducts"].IsForeignKey);
            Assert.Contains(document.Dependencies, d => d.SourceObjectId == relation.Id && d.TargetObjectId == foreign.Id);
            var delete = AccessRowEdit.Delete(1);
            Assert.Throws<InvalidDataException>(() => parent.EditRows(new[] { delete }));
            document.Relationships.Remove("GroupProducts");
            parent.EditRows(new[] { delete });
            Assert.Throws<InvalidDataException>(() => document.Relationships.Add("Invalid", parent.Columns["Id"], foreign));
            Assert.Empty(document.Relationships);
            Assert.Single(child.Indexes);
            using var output = new MemoryStream();
            document.Save(output);
            using var read = AccessDocument.Load(output);
            Assert.Empty(read.Relationships);
            Assert.Single(read.Tables["Groups"].Indexes);
            Assert.Equal(1, read.Tables["Products"].RowCount);
        }
    }
}
