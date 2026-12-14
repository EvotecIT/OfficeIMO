using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessCreationTests {
        private static byte[] Save(AccessDocument document, AccessSaveOptions? options = null) { using MemoryStream output = new MemoryStream(); document.Save(output, options); Assert.True(output.CanWrite); return output.ToArray(); }

        [Theory]
        [InlineData("catalog-scaffold.mdb", AccessFileFormat.Accdb, AccessFormatProfile.Ace12)]
        [InlineData("catalog-scaffold.accdb", AccessFileFormat.Mdb, AccessFormatProfile.Jet4)]
        public void ConvertingAnEditedDatabaseWritesTheCurrentRowsAndKeepsTheOriginalProfile(
            string file, AccessFileFormat format, AccessFormatProfile profile) {
            var path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Native", file);
            using var source = AccessDocument.Load(new MemoryStream(File.ReadAllBytes(path)));
            var original = source.Profile;
            source.Tables["Contacts"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["DisplayName"] = "Śląsk" })
            });
            using var output = new MemoryStream();
            var report = source.Save(output, new AccessSaveOptions { Format = format });
            Assert.False(report.HasLoss);
            Assert.Equal(original, source.Profile);
            using var converted = AccessDocument.Load(output);
            Assert.Equal(profile, converted.Profile);
            var child = converted.Tables["Contacts"];
            Assert.Same(child.Columns["GroupId"], Assert.Single(converted.Relationships).Child);
            using var rows = child.OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal("Śląsk", rows["DisplayName"]);
            Assert.True(rows.Read());
            Assert.Equal(2, rows["Id"]);
            Assert.Equal("", rows["DisplayName"]);
            Assert.False(child.Columns["DisplayName"].AllowZeroLength);
        }

        [Fact]
        public void ConversionOfACreatedDatabaseDoesNotDependOnItsAssociatedOutput() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mdb");
            try {
                using var source = AccessDocument.Create(path, new AccessCreateOptions { Format = AccessFileFormat.Mdb });
                source.Tables.Add("Data").Columns.Add("Id", AccessDataType.Int32);
                var convert = new AccessSaveOptions { Format = AccessFileFormat.Accdb };
                byte[] before = Save(source, convert);
                Assert.False(File.Exists(path));
                source.Save();
                byte[] original = File.ReadAllBytes(path);
                using var after = AccessDocument.Load(new MemoryStream(Save(source, convert)));
                Assert.Equal(AccessFormatProfile.Ace12, after.Profile);
                Assert.Equal(original, File.ReadAllBytes(path));
                using var first = AccessDocument.Load(new MemoryStream(before));
                Assert.Equal(after.Profile, first.Profile);
            } finally { File.Delete(path); }
        }

        [Theory]
        [InlineData(AccessDataType.ShortText)]
        [InlineData(AccessDataType.LongText)]
        public void AmbiguousTextPrefixCannotBeSilentlyStripped(AccessDataType type) {
            using var source = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb });
            var table = source.Tables.Add("Data");
            table.Columns.Add("Label", type);
            table.AppendRow(new AccessRowValues { ["Label"] = "\uFEFFA" });
            foreach (var target in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                using var output = new MemoryStream(new byte[] { 42 });
                Assert.Throws<AccessOperationNotSupportedException>(() => source.Save(output, new AccessSaveOptions { Format = target }));
                Assert.Equal(new byte[] { 42 }, output.ToArray());
            }
        }

        [Fact]
        public void ASubMillisecondNativeDateCannotBeRoundedByAnUnrelatedEditOrConversion() {
            using var source = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb });
            var table = source.Tables.Add("Events");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Moment", AccessDataType.DateTime);
            table.Columns.Add("Quantity", AccessDataType.Int32);
            table.Indexes.AddPrimaryKey("PK", "Id");
            table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Moment"] = DateTime.FromOADate(45000), ["Quantity"] = 2 });
            byte[] database = Save(source);
            int position = Enumerable.Range(0, database.Length - 7).Single(offset => BitConverter.ToDouble(database, offset) == 45000d);
            BitConverter.GetBytes(45000.000000001d).CopyTo(database, position);
            using var loaded = AccessDocument.Load(new MemoryStream(database));
            Assert.Throws<NotSupportedException>(() => loaded.Tables["Events"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Quantity"] = 3 })
            }));
            Assert.Throws<AccessOperationNotSupportedException>(() => Save(loaded, new AccessSaveOptions { Format = AccessFileFormat.Accdb }));
            Assert.Equal(database, Save(loaded));
        }

        [Fact]
        public void SelectedTablesCannotBecomeASilentPartialConversion() {
            string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Native", "catalog-scaffold.mdb");
            using var source = AccessDocument.Load(path, new AccessLoadOptions { TableNames = new[] { "Groups" } });
            using var output = new MemoryStream(new byte[] { 42 });
            var options = new AccessSaveOptions { Format = AccessFileFormat.Accdb, LossPolicy = OfficeLossPolicy.Report };
            Assert.Throws<AccessOperationNotSupportedException>(() => source.Save(output, options));
            Assert.Equal(new byte[] { 42 }, output.ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ExplicitCreationTimeProducesReproducibleIndependentDatabases(AccessFileFormat format) {
            DateTime createdAt = new DateTime(2000, 1, 1, 12, 30, 0, DateTimeKind.Unspecified);
            byte[] Create(DateTime timestamp) {
                using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { Format = format, CreatedAt = timestamp });
                AccessTable table = database.Tables.Add("Items");
                table.Columns.Add("Id", AccessDataType.Int32);
                table.Columns.Add("Name", AccessDataType.ShortText, 50);
                table.AppendRow(new AccessRowValues { ["Id"] = 7, ["Name"] = "Reproducible" });
                return Save(database);
            }

            byte[] first = Create(createdAt);
            Assert.Equal(first, Create(createdAt));
            Assert.NotEqual(first, Create(createdAt.AddDays(1)));
            using AccessDocument reopened = AccessDocument.Load(new MemoryStream(first));
            using AccessDataReader rows = reopened.Tables["Items"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal(7, rows["Id"]);
            Assert.Equal("Reproducible", rows["Name"]);
            Assert.False(rows.Read());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, false)]
        [InlineData(AccessFileFormat.Accdb, false)]
        [InlineData(AccessFileFormat.Mdb, true)]
        [InlineData(AccessFileFormat.Accdb, true)]
        public void UserOwnerAndSidFieldsKeepTheirDeclaredStorage(AccessFileFormat format, bool variableMember) {
            using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { Format = format });
            AccessTable table = database.Tables.Add("Items"); table.Columns.Add("Owner", AccessDataType.Int32); table.Columns.Add("SID", AccessDataType.Guid);
            Guid sid = Guid.Parse("01234567-89ab-cdef-0123-456789abcdef"); AccessRowValues row = new AccessRowValues { ["Owner"] = 123, ["SID"] = sid };
            if (variableMember) { table.Columns.Add("Note", AccessDataType.ShortText); row["Note"] = "Separate variable payload"; }
            table.AppendRow(row); database.AssessSave().ThrowIfLoss();
            using AccessDocument source = AccessDocument.Load(new MemoryStream(Save(database))); using AccessDataReader reader = source.Tables["Items"].OpenDataReader();
            Assert.True(reader.Read()); Assert.Equal(123, reader["Owner"]); Assert.Equal(sid, reader["SID"]);
            if (variableMember) Assert.Equal("Separate variable payload", reader["Note"]);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CreatedStreamsFlushRewindAndReplaceWithoutClosing(bool associated) {
            var options = new AccessCreateOptions { CreatedAt = new DateTime(2024, 1, 23) };
            using var baseline = AccessDocument.Create(options);
            var expected = Save(baseline);
            using var destination = new FlushObservingStream();
            destination.Write(new byte[expected.Length], 0, expected.Length);
            destination.WriteByte(0xff);
            destination.Position = 7;
            using AccessDocument document = associated ? AccessDocument.Create(destination, options) : AccessDocument.Create(options);
            if (associated) document.Save(); else document.Save(destination);
            Assert.Equal(0, destination.Position); Assert.Equal(1, destination.FlushCalls); Assert.True(destination.CanWrite); Assert.Equal(expected, destination.ToArray());
            using AccessDocument source = AccessDocument.Load(destination); Assert.Empty(source.Tables);
        }

        [Fact]
        public void AssociatedSaveReplacesItsOwnFile() {
            string path = Path.Combine(Path.GetTempPath(), "officeimo-access-" + Guid.NewGuid().ToString("N") + ".accdb");
            try {
                using (AccessDocument created = AccessDocument.Create(path)) { created.Save(); created.Tables.Add("Later").Columns.Add("Id", AccessDataType.Int32); created.Save(); }
                byte[] saved = File.ReadAllBytes(path);
                using (AccessDocument loaded = AccessDocument.Load(path)) loaded.Save();
                Assert.Equal(saved, File.ReadAllBytes(path));
                using AccessDocument reloaded = AccessDocument.Load(path);
                Assert.Equal("Later", Assert.Single(reloaded.Tables).Name);
                Assert.Throws<IOException>(() => reloaded.Save(path, new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            } finally { if (File.Exists(path)) File.Delete(path); }
        }

        [Fact]
        public void AssociatedSaveKeepsAFileReplacedByAnotherWriter() {
            string path = Path.Combine(Path.GetTempPath(), "officeimo-access-" + Guid.NewGuid().ToString("N") + ".accdb");
            try {
                using AccessDocument created = AccessDocument.Create(path);
                created.Save();
                byte[] external = { 1, 2, 3, 4 };
                File.WriteAllBytes(path, external);
                Assert.ThrowsAny<IOException>(() => created.Save());
                Assert.Equal(external, File.ReadAllBytes(path));
            } finally { if (File.Exists(path)) File.Delete(path); }
        }

        [Fact]
        public void AssociatedSaveFollowsAnExplicitReplaceOfTheSameFile() {
            string path = Path.Combine(Path.GetTempPath(), "officeimo-access-" + Guid.NewGuid().ToString("N") + ".accdb");
            try {
                using (AccessDocument created = AccessDocument.Create(path)) {
                    created.Save();
                    created.Tables.Add("Middle").Columns.Add("Id", AccessDataType.Int32);
                    created.Save(path, new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Replace });
                    created.Tables.Add("Last").Columns.Add("Id", AccessDataType.Int32);
                    created.Save();
                }
                using AccessDocument reloaded = AccessDocument.Load(path);
                Assert.Equal(new[] { "Last", "Middle" }, reloaded.Tables.Select(table => table.Name).OrderBy(name => name, StringComparer.Ordinal));
            } finally { if (File.Exists(path)) File.Delete(path); }
        }

        private sealed class FlushObservingStream : MemoryStream {
            internal int FlushCalls;
            public override void Flush() { FlushCalls++; base.Flush(); }
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void NativeCreationPreservesSchemaValuesAndModelOmission(AccessFileFormat format) {
            using AccessDocument document = AccessDocument.Create(new AccessCreateOptions { Format = format, DatabaseTitle = "Synthetic Ł🙂 database" });
            AccessTable parent = document.Tables.Add("Parent Table"); parent.Columns.Add("Id", AccessDataType.Int32); parent.Indexes.AddPrimaryKey("PK_Parent", "Id"); parent.AppendRow(new AccessRowValues { ["Id"] = 3 });
            AccessTable table = document.Tables.Add("Items_01"); table.Columns.AddAutoNumber("Id", 101); table.Columns.Add("ParentId", AccessDataType.Int32); table.Columns.Add("Unicode", AccessDataType.ShortText); table.Columns.Add("Memo", AccessDataType.LongText); table.Columns.Add("Blob", AccessDataType.Binary); table.Columns.AddDecimal("Number", 28, 9); table.Columns.Add("Flag", AccessDataType.Boolean); table.Columns.Add("Token", AccessDataType.Guid); table.Indexes.AddPrimaryKey("PK_Items", "Id");
            document.Relationships.Add("ItemParents", parent.Columns["Id"], table.Columns["ParentId"]);
            byte[] binary = Enumerable.Range(0, 20000).Select(i => (byte)(i % 251)).ToArray(); string memo = string.Concat(Enumerable.Repeat("Ł🙂 漢字\r\n", 2000)); Guid guid = Guid.NewGuid();
            table.AppendRow(new AccessRowValues { ["ParentId"] = 3, ["Unicode"] = "Zażółć Ł🙂", ["Memo"] = memo, ["Blob"] = binary, ["Number"] = -1234567890123456789.123456789m, ["Token"] = guid });
            byte[] bytes = Save(document);
            AssertNoSecondaryAllocationPastEnd(bytes);
            using (AccessDataReader model = table.OpenDataReader()) { Assert.True(model.Read()); Assert.False(model.IsSpecified(0)); Assert.False(model.IsSpecified(6)); }
            using AccessDocument source = AccessDocument.Load(new MemoryStream(bytes));
            Assert.Equal(format, source.Format); Assert.Equal(2, source.Tables.Count); Assert.Single(source.Relationships);
            Assert.Equal("Synthetic Ł🙂 database", source.Properties["AppTitle"]); Assert.Equal(1252, source.CodePage); Assert.Equal(1033, source.SortOrder);
            AccessTable loaded = source.Tables["Items_01"]; Assert.True(loaded.Columns["Id"].IsAutoNumber); Assert.True(loaded.Indexes["PK_Items"].IsPrimaryKey); Assert.Equal(9, loaded.Columns["Number"].Scale);
            using AccessDataReader rows = loaded.OpenDataReader(); Assert.True(rows.Read()); Assert.Equal(101, rows["Id"]); Assert.Equal("Zażółć Ł🙂", rows["Unicode"]); Assert.Equal(memo, rows["Memo"]); Assert.Equal(binary, (byte[])rows["Blob"]); Assert.Equal(-1234567890123456789.123456789m, rows["Number"]); Assert.Equal(false, rows["Flag"]); Assert.Equal(guid, rows["Token"]); Assert.False(rows.Read());
            Assert.Equal(bytes, Save(document));
        }

        // Access reuses live system pages on a subsequent open if the secondary record
        // advertises pages beyond EOF. Independent repeated growth is checked by Test-PublicCreation.
        private static void AssertNoSecondaryAllocationPastEnd(byte[] bytes) {
            const int pageSize = 4096;
            int first = BitConverter.ToUInt16(bytes, pageSize + 14) & 4095;
            int second = BitConverter.ToUInt16(bytes, pageSize + 16) & 4095;
            Assert.True(second + 5 <= first);
            Assert.Equal(0, bytes[pageSize + second]);
            Assert.All(bytes.Skip(pageSize + second + 5).Take(first - second - 5), value => Assert.Equal(0, value));
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        public void GlobalMapsCoverTheirOwnPagesAtEveryGroupBoundary(int rows) {
            for (int groups = 1; groups <= 16; groups++) {
                int last = groups * 32736 - rows * groups;
                Assert.Equal(groups, AccessNativeWriter.GlobalMapGroups(last, rows));
                if (groups < 16)
                    Assert.Equal(groups + 1, AccessNativeWriter.GlobalMapGroups(last + 1, rows));
                else
                    Assert.Throws<InvalidDataException>(() => AccessNativeWriter.GlobalMapGroups(last + 1, rows));
            }
        }

        [Theory]
        [InlineData("catalog-scaffold.mdb")]
        [InlineData("catalog-scaffold.accdb")]
        public void NativeGrowthDoesNotDuplicateTheFreePageBitmap(string file) {
            var path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Native", file);
            using var source = AccessDocument.Load(new MemoryStream(File.ReadAllBytes(path)));
            source.Tables["Contacts"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["DisplayName"] = "Longer value" })
            });
            AssertNoSecondaryAllocationPastEnd(Save(source));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AllocationDefinitionChainsAndLongValueBoundariesRemainReadable(AccessFileFormat format) {
            using AccessDocument document = AccessDocument.Create(new AccessCreateOptions { Format = format });
            AccessTable wide = document.Tables.Add("Wide"); AccessRowValues wideRow = new AccessRowValues();
            for (int i = 0; i < 255; i++) { string name = "Field" + i.ToString("D3"); wide.Columns.Add(name, AccessDataType.Byte); wideRow[name] = (byte)i; }
            wide.AppendRow(wideRow);
            AccessTable values = document.Tables.Add("Lengths"); values.Columns.Add("Id", AccessDataType.Int32); values.Columns.Add("Payload", AccessDataType.Binary); values.Indexes.AddPrimaryKey("PK_Lengths", "Id");
            foreach (int length in new[] { 0, 1, 64, 65, 4072, 4076, 4077, 8144, 8145 }) values.AppendRow(new AccessRowValues { ["Id"] = length, ["Payload"] = Enumerable.Range(0, length).Select(i => (byte)(i % 251)).ToArray() });
            AccessTable allocated = document.Tables.Add("Allocated"); allocated.Columns.Add("Id", AccessDataType.AutoNumber); allocated.Columns.Add("Padding", AccessDataType.ShortText, 255); allocated.Indexes.AddPrimaryKey("PK_Allocated", "Id");
            for (int i = 0; i < 4200; i++) allocated.AppendRow(new AccessRowValues { ["Padding"] = new string('a', 255) });
            byte[] bytes = Save(document); Assert.True(bytes.Length > 512 * 4096);
            AssertNoSecondaryAllocationPastEnd(bytes);
            using AccessDocument source = AccessDocument.Load(new MemoryStream(bytes)); Assert.Equal(255, source.Tables["Wide"].Columns.Count); Assert.Equal(4200, source.Tables["Allocated"].RowCount);
            using (AccessDataReader row = source.Tables["Wide"].OpenDataReader()) { Assert.True(row.Read()); Assert.Equal((byte)254, row["Field254"]); }
            using (AccessDataReader rows = source.Tables["Lengths"].OpenDataReader()) while (rows.Read()) { int length = (int)rows["Id"]; Assert.Equal(Enumerable.Range(0, length).Select(i => (byte)(i % 251)), (byte[])rows["Payload"]); }
            using AccessDataReader all = source.Tables["Allocated"].OpenDataReader(); int count = 0; while (all.Read()) { count++; Assert.Equal(count, all["Id"]); Assert.Equal(255, ((string)all["Padding"]).Length); } Assert.Equal(4200, count);
        }

        [Theory]
        [InlineData("duplicate")]
        [InlineData("foreign")]
        [InlineData("unicode-key")]
        [InlineData("null-boolean")]
        [InlineData("decimal-scale")]
        [InlineData("date-precision")]
        [InlineData("row-limit")]
        [InlineData("empty-index-type")]
        [InlineData("unicode-name")]
        [InlineData("unicode-value")]
        [InlineData("text-collation-duplicate")]
        public void UnsupportedOrLossyModelsFailBeforeDestinationChanges(string scenario) {
            using AccessDocument document = AccessDocument.Create(); AccessTable table = document.Tables.Add("Items"); table.Columns.Add("Id", AccessDataType.Int32); table.Indexes.AddPrimaryKey("PK_Items", "Id");
            switch (scenario) {
                case "duplicate": table.AppendRow(new AccessRowValues { ["Id"] = 1 }); table.AppendRow(new AccessRowValues { ["Id"] = 1 }); break;
                case "foreign":
                    AccessTable parent = document.Tables.Add("Parents"); parent.Columns.Add("Id", AccessDataType.Int32); parent.Indexes.AddPrimaryKey("PK_Parents", "Id"); document.Relationships.Add("ParentItems", parent.Columns["Id"], table.Columns["Id"]); table.AppendRow(new AccessRowValues { ["Id"] = 1 }); break;
                case "unicode-key": table.Columns.Add("Name", AccessDataType.ShortText); table.Indexes.AddUnique("UniqueName", "Name"); table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Name"] = "Ł🙂" }); break;
                case "null-boolean": table.Columns.Add("Flag", AccessDataType.Boolean); table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Flag"] = null }); break;
                case "decimal-scale": table.Columns.AddDecimal("Number", 6, 2); table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Number"] = 1.234m }); break;
                case "date-precision": table.Columns.Add("Date", AccessDataType.DateTime); table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Date"] = new DateTime(2026, 1, 1).AddTicks(1) }); break;
                case "row-limit":
                    AccessRowValues row = new AccessRowValues { ["Id"] = 1 }; for (int i = 0; i < 8; i++) { string name = "Text" + i; table.Columns.Add(name, AccessDataType.ShortText, 255); row[name] = new string('a', 255); } table.AppendRow(row); break;
                case "empty-index-type": table.Columns.Add("Wide", AccessDataType.Double); table.Indexes.Add("WideIndex", "Wide"); break;
                case "unicode-name": table.Columns.Add("Bad\ud800", AccessDataType.Byte); break;
                case "unicode-value": table.Columns.Add("Text", AccessDataType.ShortText); table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Text"] = "Bad\ud800" }); break;
                case "text-collation-duplicate":
                    table.Columns.Add("Text", AccessDataType.ShortText); table.Indexes.AddUnique("UniqueText", "Text");
                    table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Text"] = "a b " }); table.AppendRow(new AccessRowValues { ["Id"] = 2, ["Text"] = "A B" }); break;
            }
            AccessSaveOptions options = new AccessSaveOptions { LossPolicy = OfficeLossPolicy.Report };
            Assert.Equal(AccessOperationStatus.Unsupported, document.AssessSave(options).Status);
            using MemoryStream destination = new MemoryStream(new byte[] { 1, 2, 3 }, true); destination.Position = 1;
            Assert.Throws<AccessOperationNotSupportedException>(() => document.Save(destination, options)); Assert.Equal(1, destination.Position); Assert.Equal(new byte[] { 1, 2, 3 }, destination.ToArray());
            string root = Path.Combine(Path.GetTempPath(), "AccessCreationRejected-" + Guid.NewGuid().ToString("N"));
            Assert.Throws<AccessOperationNotSupportedException>(() => document.Save(Path.Combine(root, "out.accdb"), options)); Assert.False(Directory.Exists(root));
        }

        [Fact]
        public void AssessmentCacheInvalidationBudgetsAndCancellationProtectOutput() {
            using AccessDocument document = AccessDocument.Create(); AccessTable table = document.Tables.Add("Items"); table.Columns.Add("Id", AccessDataType.AutoNumber); table.Indexes.AddPrimaryKey("PK_Items", "Id");
            table.AppendRow(new AccessRowValues()); document.AssessSave().ThrowIfLoss();
            using (AccessUpdateScope update = document.BeginUpdate()) { table.AppendRow(new AccessRowValues()); }
            table.AppendRow(new AccessRowValues());
            using AccessDocument source = AccessDocument.Load(new MemoryStream(Save(document))); Assert.Equal(2, source.Tables["Items"].RowCount);
            Assert.Equal(AccessOperationStatus.Unsupported, document.AssessSave(new AccessSaveOptions { MaxOutputBytes = 4096 }).Status);
            using CancellationTokenSource assessmentCancellation = new CancellationTokenSource(); document.AssessSave(cancellationToken: assessmentCancellation.Token).ThrowIfLoss(); assessmentCancellation.Cancel();
            Assert.NotEmpty(Save(document)); // An old assessment token cannot cancel a later save.
            using MemoryStream output = new MemoryStream(); output.WriteByte(42); output.Position = 0;
            using CancellationTokenSource cancelled = new CancellationTokenSource(); cancelled.Cancel(); Assert.ThrowsAny<OperationCanceledException>(() => document.Save(output, cancellationToken: cancelled.Token)); Assert.Equal(new byte[] { 42 }, output.ToArray());
        }
    }
}
