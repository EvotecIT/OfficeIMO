using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessRowEditTests {
        [Theory]
        [InlineData(AccessFileFormat.Mdb, ".mdb")]
        [InlineData(AccessFileFormat.Accdb, ".accdb")]
        public void EditedCopyAppliesAllChangesWithoutChangingTheSource(AccessFileFormat format, string extension) {
            using var files = new EditFixture(format, extension);
            byte[] original = File.ReadAllBytes(files.Source);
            using var document = AccessDocument.Load(files.Source);
            long revision = document.Revision;

            document.Tables["Items"].EditRows(new[] {
                AccessRowEdit.Insert(12, new AccessRowValues { ["Name"] = "Śnieg", ["Amount"] = null }),
                AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "Updated" }),
                AccessRowEdit.Delete(3)
            });
            document.Save(files.Destination);

            Assert.Equal(AccessOperationStatus.Supported, document.AssessSave().Status);
            Assert.Equal(original, File.ReadAllBytes(files.Source));
            Assert.True(document.Revision > revision);
            Assert.Equal(3, document.Tables["Items"].RowCount);
            using var edited = AccessDocument.Load(files.Destination);
            Assert.Equal(document.Profile, edited.Profile);
            using var reader = edited.Tables["Items"].OpenDataReader();
            var rows = new Dictionary<int, (string Text, int? Amount)>();
            while (reader.Read()) rows.Add(reader.GetInt32(0), (reader.GetString(1), reader.IsDBNull(2) ? null : reader.GetInt32(2)));
            Assert.Equal(3, rows.Count);
            Assert.Equal(("Original", (int?)100), rows[1]);
            Assert.Equal(("Updated", (int?)200), rows[2]);
            Assert.Equal(("Śnieg", (int?)null), rows[12]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, ".mdb")]
        [InlineData(AccessFileFormat.Accdb, ".accdb")]
        public void NativeIndexChangesValidateExistingAndFutureKeysAndRollBackTogether(AccessFileFormat format, string extension) {
            using var files = new EditFixture(format, extension);
            using var document = AccessDocument.Load(files.Source);
            var table = document.Tables["Items"];
            var original = table.Indexes["PrimaryKey"];
            using (document.BeginUpdate()) {
                table.Indexes.Add("ByName", "Name");
                table.Indexes.Remove("PrimaryKey");
            }
            Assert.Same(original, Assert.Single(table.Indexes));
            table.Indexes.Add("ByName", "Name");
            table.Indexes.AddUnique("ByAmount", "Amount");
            table.Indexes.Remove("ByName");
            var duplicate = AccessRowEdit.Update(2, new AccessRowValues { ["Amount"] = 100 });
            Assert.Throws<InvalidDataException>(() => table.EditRows(new[] { duplicate }));
            document.Save(files.Destination);
            using var copy = AccessDocument.Load(files.Destination);
            var items = copy.Tables["Items"];
            Assert.True(items.Indexes["ByAmount"].IsUnique);
            Assert.Equal(2, items.Indexes.Count);
            items.Indexes.Remove("ByAmount");
            items.EditRows(new[] { duplicate });
            Assert.Throws<InvalidDataException>(() => items.Indexes.AddUnique("Duplicate", "Amount"));
            Assert.True(Assert.Single(items.Indexes).IsPrimaryKey);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, ".mdb", AccessFileFormat.Accdb)]
        [InlineData(AccessFileFormat.Accdb, ".accdb", AccessFileFormat.Mdb)]
        public void FieldRulesValidateExistingRowsAndSurviveEditingAndConversion(
            AccessFileFormat format, string extension, AccessFileFormat target) {
            using var files = new EditFixture(format, extension);
            using var document = AccessDocument.Load(files.Source);
            var items = document.Tables["Items"];
            var label = items.Columns["Name"];
            using (document.BeginUpdate()) {
                label.AllowZeroLength = false;
                label.IsRequired = true;
            }
            Assert.True(label.AllowZeroLength);
            Assert.False(label.IsRequired);
            items.EditRows(new[] { AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = null }) });
            Assert.Throws<InvalidDataException>(() => label.IsRequired = true);
            items.EditRows(new[] { AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "" }) });
            Assert.Throws<InvalidDataException>(() => label.AllowZeroLength = false);
            items.EditRows(new[] { AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "Valid" }) });
            label.AllowZeroLength = false;
            label.IsRequired = true;
            items.Columns["Amount"].IsRequired = true;
            using var output = new MemoryStream();
            Assert.False(document.Save(output, new AccessSaveOptions { Format = target }).HasLoss);
            using var copy = AccessDocument.Load(output);
            var table = copy.Tables["Items"];
            Assert.True(table.Columns["Amount"].IsRequired);
            Assert.True(table.Columns["Name"].IsRequired);
            Assert.False(table.Columns["Name"].AllowZeroLength);
            foreach (var invalid in new[] { null, "" })
                Assert.Throws<ArgumentException>(() => table.EditRows(new[] {
                    AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = invalid })
                }));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, ".mdb")]
        [InlineData(AccessFileFormat.Accdb, ".accdb")]
        public void NewTablesJoinTheLoadedCatalogOnlyOnSuccessfulCommit(AccessFileFormat format, string extension) {
            using var files = new EditFixture(format, extension);
            using var document = AccessDocument.Load(files.Source);
            using (var invalid = document.BeginUpdate()) {
                document.Tables.Add("MissingColumns");
                Assert.Throws<NotSupportedException>(() => invalid.Commit());
            }
            Assert.Single(document.Tables);
            AccessTable added;
            using (var edit = document.BeginUpdate()) {
                added = document.Tables.Add("Products");
                added.Columns.AddAutoNumber("Id", 20);
                added.Columns.Add("Code", AccessDataType.ShortText, 18).IsRequired = true;
                added.Indexes.AddPrimaryKey("PK", "Id");
                added.AppendRow(new AccessRowValues { ["Code"] = "Widget" });
                document.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(3) });
                edit.Commit();
            }
            Assert.Same(added, document.Tables["Products"]);
            added.EditRows(new[] { AccessRowEdit.Update(20, new AccessRowValues { ["Code"] = "Updated" }) });
            document.Save(files.Destination);
            using var copy = AccessDocument.Load(files.Destination);
            Assert.Equal(2, copy.Tables["Items"].RowCount);
            using var rows = copy.Tables["Products"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal("Updated", rows["Code"]);
        }

        [Fact]
        public void OpenBinaryStreamKeepsItsSnapshotAcrossSchemaAndRowCommits() {
            using var model = AccessDocument.Create();
            var table = model.Tables.Add("Data");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Payload", AccessDataType.Binary);
            table.Indexes.AddPrimaryKey("PK", "Id");
            table.AppendRow(new AccessRowValues { ["Id"] = 1 });
            using var file = new MemoryStream();
            model.Save(file);
            using var document = AccessDocument.Load(file);
            var data = document.Tables["Data"];
            byte[] expected = Enumerable.Repeat((byte)42, 6000).ToArray();
            data.EditRows(new[] { AccessRowEdit.Update(1, new AccessRowValues { ["Payload"] = expected }) });
            Stream retained;
            using (var rows = data.OpenDataReader()) {
                Assert.True(rows.Read());
                retained = rows.GetStream(1);
            }
            using (retained) {
                using (var edit = document.BeginUpdate()) {
                    data.Columns.Add("Extra", AccessDataType.Int32);
                    data.EditRows(new[] { AccessRowEdit.Update(1, new AccessRowValues { ["Payload"] = new byte[] { 1 } }) });
                    edit.Commit();
                }
                using var output = new MemoryStream();
                retained.CopyTo(output);
                Assert.Equal(expected, output.ToArray());
                document.Dispose();
                Assert.Throws<ObjectDisposedException>(() => retained.ReadByte());
            }
        }

        [Fact]
        public void IndexedScalarUpdatesPersistNullTransitionsAndKeepNativeIndexPages() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb", indexed: true);
            byte[] original = File.ReadAllBytes(files.Source);
            using var document = AccessDocument.Load(files.Source);
            DateTime date = new DateTime(2026, 12, 1, 13, 15, 17, 125);
            Guid token = new Guid("e6201394-6ec2-4c12-b21b-9635c34447ac");
            document.Tables["Items"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues {
                    ["Name"] = null, ["Amount"] = null, ["Flag"] = true, ["Tiny"] = (byte)230, ["Small"] = (short)-32000,
                    ["Price"] = -45.1234m, ["Real"] = 1.5f, ["Wide"] = -6.25d, ["Date"] = date, ["Token"] = token
                }),
                AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "Śnieg", ["Amount"] = 250, ["Flag"] = false })
            });
            document.Save(files.Destination);

            Assert.Equal(original, File.ReadAllBytes(files.Source));
            byte[] result = File.ReadAllBytes(files.Destination);
            using var edited = AccessDocument.Load(files.Destination);
            int tablePage = edited.Catalog.Single(entry => entry.Name == "Items" && entry.NativeType == 1).NativeId;
            const int pageSize = 4096;
            int[] indexPages = Enumerable.Range(1, original.Length / pageSize - 1).Where(page =>
                (original[page * pageSize] is 3 or 4) && BitConverter.ToInt32(original, page * pageSize + 4) == tablePage).ToArray();
            Assert.Equal(2, indexPages.Length);
            foreach (int page in indexPages)
                Assert.Equal(original.Skip(page * pageSize).Take(pageSize), result.Skip(page * pageSize).Take(pageSize));

            using var rows = edited.Tables["Items"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal(1, rows["Id"]);
            Assert.Equal("Key1", rows["Code"]);
            Assert.Equal(DBNull.Value, rows["Name"]);
            Assert.Equal(DBNull.Value, rows["Amount"]);
            Assert.Equal(true, rows["Flag"]);
            Assert.Equal((byte)230, rows["Tiny"]);
            Assert.Equal((short)-32000, rows["Small"]);
            Assert.Equal(-45.1234m, rows["Price"]);
            Assert.Equal(1.5f, rows["Real"]);
            Assert.Equal(-6.25d, rows["Wide"]);
            Assert.Equal(date, rows["Date"]);
            Assert.Equal(token, rows["Token"]);
            Assert.True(rows.Read());
            Assert.Equal(2, rows["Id"]);
            Assert.Equal("Key2", rows["Code"]);
            Assert.Equal("Śnieg", rows["Name"]);
            Assert.Equal(250, rows["Amount"]);
            Assert.Equal(false, rows["Flag"]);
            Assert.Equal(DBNull.Value, rows["Price"]);
        }

        [Fact]
        public void CompositeUniqueKeysAreCheckedAgainstTheWholeBatch() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb", indexed: true);
            using var document = AccessDocument.Load(files.Source);
            AccessTable table = document.Tables["Items"];
            var replace = AccessRowEdit.Update(1, new AccessRowValues { ["Code"] = "KEY2" });
            Assert.Throws<InvalidDataException>(() => table.EditRows(new[] { replace }));
            Assert.False(document.IsModified);
            table.EditRows(new[] {
                replace, AccessRowEdit.Delete(2),
                AccessRowEdit.Insert(3, new AccessRowValues { ["Code"] = "Key2", ["Band"] = 2, ["Price"] = 3.1245m })
            });
            document.Save();
            using var edited = AccessDocument.Load(files.Source);
            using var rows = edited.Tables["Items"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal("KEY2", rows["Code"]);
            Assert.Equal(100, rows["Amount"]);
            Assert.True(rows.Read());
            Assert.Equal(3.1245m, rows["Price"]);
            Assert.False(rows.Read());
        }

        [Fact]
        public void InvalidEditBatchLeavesTheDestinationAbsentAndCanBeRetried() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            using var document = AccessDocument.Load(files.Source);
            var update = AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = "Update" });

            long revision = document.Revision;
            Assert.Throws<ArgumentException>(() => document.Tables["Items"].EditRows(new[] { update, AccessRowEdit.Delete(99) }));
            Assert.Equal(revision, document.Revision);
            using (var unchanged = document.Tables["Items"].OpenDataReader()) {
                Assert.True(unchanged.Read());
                Assert.Equal("Original", unchanged["Name"]);
            }
            Assert.False(File.Exists(files.Destination));
            Assert.Throws<ArgumentException>(() => document.Tables["Items"].EditRows(new[] { AccessRowEdit.Insert(2, new AccessRowValues()) }));
            Assert.False(File.Exists(files.Destination));
            Assert.Throws<ArgumentException>(() => document.Tables["Items"].EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Id"] = 99 })
            }));
            Assert.False(File.Exists(files.Destination));

            Assert.Throws<ArgumentException>(() => document.Tables["Items"].EditRows(new[] {
                AccessRowEdit.Insert(12, new AccessRowValues { ["Name"] = "\uFEFFchanges meaning on disk" })
            }));
            Assert.False(File.Exists(files.Destination));

            document.Tables["Items"].EditRows(new[] { update });
            document.Save(files.Destination);
            Assert.True(File.Exists(files.Destination));
        }

        [Fact]
        public void ARowIteratorCannotCommitTheCallersUpdateOrLeavePendingChangesBehind() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            using var document = AccessDocument.Load(files.Source);
            var table = document.Tables["Items"];
            using (var update = document.BeginUpdate()) {
                IEnumerable<AccessRowEdit> Reentrant() {
                    yield return AccessRowEdit.Delete(1);
                    update.Commit();
                }
                Assert.Throws<InvalidOperationException>(() => table.EditRows(Reentrant()));
                table.EditRows(new[] { AccessRowEdit.Delete(2) });
                update.Commit();
            }
            document.Save(files.Destination);
            using var reopened = AccessDocument.Load(files.Destination);
            using var reader = reopened.Tables["Items"].OpenDataReader();
            var keys = new List<int>();
            while (reader.Read()) keys.Add(reader.GetInt32(0));
            Assert.Equal(new[] { 1, 3 }, keys.OrderBy(key => key));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, ".mdb", ".ldb")]
        [InlineData(AccessFileFormat.Accdb, ".accdb", ".laccdb")]
        public void ReplaceDoesNotOverrideTheDestinationDatabaseLock(AccessFileFormat format, string extension, string lockExtension) {
            using var files = new EditFixture(format, extension);
            using var document = AccessDocument.Load(files.Source);
            document.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(1) });
            var old = File.ReadAllBytes(files.Source);
            File.WriteAllBytes(files.Destination, old);
            string sidecar = Path.ChangeExtension(files.Destination, lockExtension);
            File.WriteAllText(sidecar, "open");
            var save = new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Replace };
            Assert.Throws<IOException>(() => document.Save(files.Destination, save));
            Assert.Equal(old, File.ReadAllBytes(files.Destination));
            File.Delete(sidecar);
            using (var writer = File.Open(files.Source, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite | FileShare.Delete)) {
                Assert.Throws<IOException>(() => document.Save());
                Assert.Throws<IOException>(() => document.Save(files.Destination, save));
            }
            Assert.Equal(old, File.ReadAllBytes(files.Source));
            using (var active = File.Open(files.Destination, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite | FileShare.Delete))
                Assert.Throws<IOException>(() => document.Save(files.Destination, save));
            Assert.Equal(old, File.ReadAllBytes(files.Destination));
            document.Save(files.Destination, save);
            using var check = AccessDocument.Load(files.Destination);
            Assert.Equal(2, check.Tables["Items"].RowCount);
        }

        [Fact]
        public void EditedCopyRejectsExistingDestinationLockCancellationAndStaleSource() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            using var document = AccessDocument.Load(files.Source);
            document.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(3) });
            byte[] original = File.ReadAllBytes(files.Source);
            var keep = new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail };
            Assert.Throws<IOException>(() => document.Save(files.Source, keep));
            Assert.Equal(original, File.ReadAllBytes(files.Source));

            File.WriteAllText(files.Destination, "Existing output");
            Assert.Throws<IOException>(() => document.Save(files.Destination, keep));
            Assert.Equal("Existing output", File.ReadAllText(files.Destination));
            File.Delete(files.Destination);

            string sidecar = Path.ChangeExtension(files.Source, ".laccdb");
            File.WriteAllBytes(sidecar, Array.Empty<byte>());
            Assert.Throws<IOException>(() => document.Save(files.Destination));
            Assert.False(File.Exists(files.Destination));
            File.Delete(sidecar);

            Assert.ThrowsAny<OperationCanceledException>(() =>
                document.Save(files.Destination, cancellationToken: new CancellationToken(canceled: true)));
            Assert.False(File.Exists(files.Destination));
            using (var competing = File.Open(files.Source, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
                Assert.ThrowsAny<IOException>(() => AccessDocument.Inspect(files.Source));
                Assert.ThrowsAny<IOException>(() => { using var other = AccessDocument.Load(files.Source); });
                Assert.Throws<IOException>(() => document.Save(files.Destination));
                Assert.False(File.Exists(files.Destination));
            }

            // Change the fingerprint while keeping the original size so the check
            // proves byte identity as well as length.
            original[original.Length - 1] ^= 1;
            File.WriteAllBytes(files.Source, original);
            Assert.Throws<IOException>(() => document.Save(files.Destination));
            Assert.False(File.Exists(files.Destination));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, ".mdb")]
        [InlineData(AccessFileFormat.Accdb, ".accdb")]
        public void RelatedEditsValidateTheFinalStateBeforeSaveBack(AccessFileFormat format, string extension) {
            using var files = new EditFixture(format, extension, related: true);
            using var document = AccessDocument.Load(files.Source);
            AccessTable parent = document.Tables["Items"];
            AccessTable child = document.Tables["Child"];
            var remove = AccessRowEdit.Delete(1);
            Assert.Throws<InvalidDataException>(() => parent.EditRows(new[] { remove }));
            Assert.False(document.IsModified);
            using (var scope = document.BeginUpdate()) {
                parent.Columns.Add("Cancelled", AccessDataType.Int32);
                parent.EditRows(new[] { remove });
                Assert.Throws<InvalidDataException>(() => scope.Commit());
            }
            Assert.Equal(3, parent.Columns.Count);
            Assert.Equal(3, parent.RowCount);
            Assert.False(document.IsModified);

            using (var scope = document.BeginUpdate()) {
                child.Columns.Add("Region", AccessDataType.ShortText, 40);
                parent.Columns.Add("Units", AccessDataType.Int32);
                child.EditRows(new[] { AccessRowEdit.Update(1, new AccessRowValues { ["ItemId"] = 4, ["Region"] = "Śląsk" }) });
                parent.EditRows(new[] { remove, AccessRowEdit.Insert(4, new AccessRowValues { ["Name"] = "New" }) });
                scope.Commit();
            }
            using (var rows = child.OpenDataReader()) {
                Assert.True(rows.Read());
                Assert.Equal(4, rows.GetInt32(rows.GetOrdinal("ItemId")));
            }
            document.Save();
            using var reopened = AccessDocument.Load(files.Source);
            Assert.Single(reopened.Relationships);
            using var reader = reopened.Tables["Items"].OpenDataReader();
            var ids = new List<int>();
            while (reader.Read()) {
                ids.Add(reader.GetInt32(0));
                Assert.Equal(DBNull.Value, reader["Units"]);
                if (reader.GetInt32(0) == 2) Assert.Equal("Second", reader["Name"]);
            }
            Assert.Equal(new[] { 2, 3, 4 }, ids.OrderBy(i => i));
            using var children = reopened.Tables["Child"].OpenDataReader();
            Assert.True(children.Read());
            Assert.Equal(4, children.GetInt32(children.GetOrdinal("ItemId")));
            Assert.Equal("Śląsk", children["Region"]);
        }

        [Fact]
        public void UpdatingAnIndexRetainsOmittedLongValuesWithoutDuplicatingTheirPages() {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb });
            var table = model.Tables.Add("Data");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Code", AccessDataType.ShortText);
            table.Columns.Add("Payload", AccessDataType.Binary);
            table.Columns.Add("Memo", AccessDataType.LongText);
            table.Indexes.AddPrimaryKey("PK", "Id");
            table.Indexes.AddUnique("ByCode", "Code");
            byte[] binary = Enumerable.Repeat((byte)42, 256 * 1024).ToArray();
            string memo = new string('Ł', 12000);
            table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Code"] = "One", ["Payload"] = binary, ["Memo"] = memo });
            table.Columns.Add("Enabled", AccessDataType.Boolean);
            using (var rows = table.OpenDataReader()) {
                Assert.True(rows.Read());
                Assert.Equal(false, rows["Enabled"]);
            }
            using var source = new MemoryStream();
            model.Save(source);
            using (var limited = AccessDocument.Load(source, new AccessLoadOptions { MaxChainLength = 8 }))
            using (var rows = limited.Tables["Data"].OpenDataReader()) {
                Assert.Equal("MaxChainLength", Assert.Throws<OfficeLimitExceededException>(() => {
                    Assert.True(rows.Read());
                    _ = rows["Payload"];
                }).LimitName);
            }
            using var edited = AccessDocument.Load(source);
            foreach (var code in new[] { "Two", "Three" })
                edited.Tables["Data"].EditRows(new[] { AccessRowEdit.Update(1, new AccessRowValues { ["Code"] = code }) });
            using var destination = new MemoryStream();
            edited.Save(destination, new AccessSaveOptions { MaxOutputBytes = source.Length + 65536 });
            using var reopened = AccessDocument.Load(destination);
            using var row = reopened.Tables["Data"].OpenDataReader();
            Assert.True(row.Read());
            Assert.Equal(binary, (byte[])row["Payload"]);
            Assert.Equal(memo, row["Memo"]);
            Assert.Equal("Three", row["Code"]);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(8)]
        public void DenseAcePageWithSecondaryIndexRespectsRetainedForwardingLimit(int limit) {
            using var model = AccessDocument.Create();
            var table = model.Tables.Add("Data");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Name", AccessDataType.ShortText);
            table.Indexes.AddPrimaryKey("PK", "Id");
            table.Indexes.Add("ById", "Id");
            for (int id = 1; id <= 9; id++)
                table.AppendRow(new AccessRowValues { ["Id"] = id, ["Name"] = new string('ł', 219) });
            using var source = new MemoryStream();
            model.Save(source);
            using var loaded = AccessDocument.Load(source, new AccessLoadOptions { MaxChainLength = limit });
            string expanded = new string('ł', 255);
            void Grow() => loaded.Tables["Data"].EditRows(new[] { AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = expanded }) });
            if (limit == 1) Assert.Equal("MaxChainLength", Assert.Throws<OfficeLimitExceededException>(Grow).LimitName);
            else Grow();
            using var rows = loaded.Tables["Data"].OpenDataReader();
            Assert.True(rows.Read());
            Assert.Equal(limit == 1 ? new string('ł', 219) : expanded, rows["Name"]);
        }

        [Fact]
        public void EditedCopyAppliesAGrowthThatFitsAfterAShrinkOnTheSamePage() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            string source = Path.Combine(Path.GetDirectoryName(files.Source)!, "full-page.accdb");
            using (var created = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb })) {
                AccessTable table = created.Tables.Add("Items");
                table.Columns.AddAutoNumber("Id");
                table.Columns.Add("Name", AccessDataType.ShortText, 255);
                table.Indexes.AddPrimaryKey("PrimaryKey", "Id");
                // Nine rows of uncompressible text leave only a few bytes free on their data page.
                for (int row = 0; row < 9; row++) table.AppendRow(new AccessRowValues { ["Name"] = new string('\u0142', 219) });
                created.Save(source);
            }

            using var document = AccessDocument.Load(source);
            document.Tables["Items"].EditRows(new[] {
                AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = new string('\u0142', 189) }),
                AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = new string('\u0142', 249) })
            });
            document.Save(files.Destination);

            using var edited = AccessDocument.Load(files.Destination);
            using var reader = edited.Tables["Items"].OpenDataReader();
            var lengths = new Dictionary<int, int>();
            while (reader.Read()) lengths.Add(reader.GetInt32(0), reader.GetString(1).Length);
            Assert.Equal(9, lengths.Count);
            Assert.Equal(249, lengths[1]);
            Assert.Equal(189, lengths[2]);
            Assert.Equal(219, lengths[9]);
        }

        [Fact]
        public void EditedCopyKeepsAnUntouchedForwardedRow() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            ForwardRow(files.Source, "Second");

            using var document = AccessDocument.Load(files.Source);
            document.Tables["Items"].EditRows(new[] {
                AccessRowEdit.Insert(12, new AccessRowValues { ["Name"] = "Added", ["Amount"] = 5 }),
                AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = "Changed" })
            });
            document.Save(files.Destination);
            document.Tables["Items"].EditRows(new[] { AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "Forwarded" }) });
            using (var updated = document.Tables["Items"].OpenDataReader()) {
                Assert.True(updated.Read());
                Assert.True(updated.Read());
                Assert.Equal("Forwarded", updated["Name"]);
            }
            document.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(2) });
            Assert.Equal(3, document.Tables["Items"].RowCount);

            using var edited = AccessDocument.Load(files.Destination);
            using var reader = edited.Tables["Items"].OpenDataReader();
            var names = new Dictionary<int, string>();
            while (reader.Read()) names.Add(reader.GetInt32(0), reader.GetString(1));
            Assert.Equal(new Dictionary<int, string> { [1] = "Changed", [2] = "Second", [3] = "Delete", [12] = "Added" }, names);
        }

        // Moves a row's body to a new page behind an overflow pointer, as Access does when an edit outgrows the page.
        private static void ForwardRow(string path, string text) {
            const int pageSize = 4096;
            byte[] bytes = File.ReadAllBytes(path);
            for (int page = 1; page < bytes.Length / pageSize; page++) {
                int start = page * pageSize;
                if (bytes[start] != 1) continue;
                int count = BitConverter.ToUInt16(bytes, start + 12);
                for (int slot = 0; slot < count; slot++) {
                    int offset = BitConverter.ToUInt16(bytes, start + 14 + slot * 2) & 0x1fff;
                    int end = slot == 0 ? pageSize : BitConverter.ToUInt16(bytes, start + 12 + slot * 2) & 0x1fff;
                    byte[] row = new byte[end - offset];
                    Array.Copy(bytes, start + offset, row, 0, row.Length);
                    if (!ContainsText(row, text)) continue;
                    var copy = new byte[pageSize];
                    Buffer.BlockCopy(bytes, start, copy, 0, pageSize);
                    // The copied page holds the body; its rows are hidden from table scans.
                    for (int hidden = 0; hidden < count; hidden++) copy[14 + hidden * 2 + 1] |= 0x80;
                    int overflow = bytes.Length / pageSize;
                    BitConverter.GetBytes(((uint)overflow << 8) | (uint)slot).CopyTo(bytes, start + offset);
                    bytes[start + 14 + slot * 2 + 1] |= 0x40;
                    File.WriteAllBytes(path, bytes.Concat(copy).ToArray());
                    return;
                }
            }
            throw new InvalidOperationException("The row was not found.");
        }

        private static bool ContainsText(byte[] row, string text) {
            byte[] utf16 = System.Text.Encoding.Unicode.GetBytes(text), ascii = System.Text.Encoding.ASCII.GetBytes(text);
            for (int i = 0; i < row.Length; i++) {
                if (StartsWithAt(row, i, utf16) || StartsWithAt(row, i, ascii)) return true;
            }
            return false;
        }

        private static bool StartsWithAt(byte[] data, int offset, byte[] prefix) {
            if (offset + prefix.Length > data.Length) return false;
            for (int i = 0; i < prefix.Length; i++) {
                if (data[offset + i] != prefix[i]) return false;
            }
            return true;
        }

        [Fact]
        public void SaveReportsOnlyActualWritesAndRechecksSourceAfterStreamWrite() {
            using var files = new EditFixture(AccessFileFormat.Mdb, ".mdb");
            using var database = AccessDocument.Load(files.Source);
            Assert.Equal(0L, database.Save().ItemsWritten);
            database.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(3) });
            string sidecar = Path.ChangeExtension(files.Source, ".ldb");
            using var destination = new NotifyingStream(() => File.WriteAllText(sidecar, "open"));
            Assert.Throws<IOException>(() => database.Save(destination));
            File.Delete(sidecar);
            Assert.Equal(1L, database.Save(files.Destination).ItemsWritten);
        }

        private sealed class NotifyingStream : MemoryStream {
            private readonly Action _callback;
            internal NotifyingStream(Action callback) => _callback = callback;
            public override void Write(byte[] buffer, int offset, int count) {
                base.Write(buffer, offset, count);
                if (Position == count) _callback();
            }
        }

#if NET8_0_OR_GREATER
        [Fact]
        public void OfflineSaveChecksPhysicalSidecarAndResolvesParentAliases() {
            if (OperatingSystem.IsWindows()) return; // Windows link creation requires privileges on some hosts.
            using var files = new EditFixture(AccessFileFormat.Mdb, ".mdb");
            string folder = Path.GetDirectoryName(files.Source)!;
            string alias = Path.Combine(folder, "link.mdb");
            File.CreateSymbolicLink(alias, files.Source);
            using var document = AccessDocument.Load(alias);
            document.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(3) });
            string marker = Path.ChangeExtension(files.Source, ".ldb");
            File.WriteAllText(marker, "open");
            Assert.Throws<IOException>(() => document.Save(files.Destination));
            Assert.False(File.Exists(files.Destination));
            File.Delete(marker);
            string parentAlias = Path.Combine(folder, "parent");
            Directory.CreateSymbolicLink(parentAlias, folder);
            try {
                using var original = AccessDocument.Load(files.Source);
                original.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(3) });
                original.Save(Path.Combine(parentAlias, Path.GetFileName(files.Source)),
                    new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Replace });
                original.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(2) });
                original.Save();
                using var check = AccessDocument.Load(files.Source);
                Assert.Equal(1, check.Tables["Items"].RowCount);
            } finally { Directory.Delete(parentAlias); }
        }
#endif

        [Fact]
        public void StandaloneIndexOnRelatedFieldCanBeRemovedIndependently() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb", related: true);
            using var database = AccessDocument.Load(files.Source);
            var child = database.Tables["Child"];
            child.Indexes.Add("Additional", "ItemId");
            child.Indexes.Remove("Additional");
            database.Save(files.Destination);
            using var reopened = AccessDocument.Load(files.Destination);
            Assert.Single(reopened.Relationships);
            Assert.DoesNotContain(reopened.Tables["Child"].Indexes, i => i.Name == "Additional");
        }

        private sealed class EditFixture : IDisposable {
            private readonly string _directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-Access-Edits-" + Guid.NewGuid().ToString("N"));

            internal EditFixture(AccessFileFormat format, string extension, bool related = false, bool indexed = false) {
                Directory.CreateDirectory(_directory);
                Source = Path.Combine(_directory, "original" + extension);
                Destination = Path.Combine(_directory, "edited" + extension);
                using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
                AccessTable table = document.Tables.Add("Items");
                table.Columns.AddAutoNumber("Id");
                table.Columns.Add("Name", AccessDataType.ShortText, 40);
                table.Columns.Add("Amount", AccessDataType.Int32);
                table.Indexes.AddPrimaryKey("PrimaryKey", "Id");
                if (indexed) {
                    table.Columns.Add("Code", AccessDataType.ShortText, 40);
                    table.Columns.Add("Band", AccessDataType.Int32);
                    table.Columns.Add("Flag", AccessDataType.Boolean);
                    table.Columns.Add("Tiny", AccessDataType.Byte);
                    table.Columns.Add("Small", AccessDataType.Int16);
                    table.Columns.Add("Price", AccessDataType.Currency);
                    table.Columns.Add("Real", AccessDataType.Single);
                    table.Columns.Add("Wide", AccessDataType.Double);
                    table.Columns.Add("Date", AccessDataType.DateTime);
                    table.Columns.Add("Token", AccessDataType.Guid);
                    table.Indexes.AddUnique("ByCodeAndBand", "Code", "Band");
                    table.AppendRow(new AccessRowValues { ["Name"] = "Original", ["Amount"] = 100, ["Code"] = "Key1", ["Band"] = 1 });
                    table.AppendRow(new AccessRowValues { ["Code"] = "Key2", ["Band"] = 1, ["Flag"] = true });
                } else {
                    table.AppendRow(new AccessRowValues { ["Name"] = "Original", ["Amount"] = 100 });
                    table.AppendRow(new AccessRowValues { ["Name"] = "Second", ["Amount"] = 200 });
                    table.AppendRow(new AccessRowValues { ["Name"] = "Delete", ["Amount"] = 300 });
                }
                if (related) {
                    AccessTable child = document.Tables.Add("Child");
                    child.Columns.AddAutoNumber("Id");
                    child.Indexes.AddPrimaryKey("PrimaryKey", "Id");
                    document.Relationships.Add("ItemsToChild", table.Columns["Id"], child.Columns.Add("ItemId", AccessDataType.Int32));
                    child.AppendRow(new AccessRowValues { ["ItemId"] = 1 });
                }
                document.Save(Source);
            }

            internal string Source { get; }
            internal string Destination { get; }

            public void Dispose() => Directory.Delete(_directory, recursive: true);
        }
    }
}
