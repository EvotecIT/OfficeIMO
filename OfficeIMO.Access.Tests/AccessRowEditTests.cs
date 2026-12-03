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

            var report = document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Insert(12, new AccessRowValues { ["Name"] = "Śnieg", ["Amount"] = null }),
                AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "Updated" }),
                AccessRowEdit.Delete(3)
            });

            Assert.Equal(AccessOperationStatus.Supported, report.Status);
            Assert.Equal(original, File.ReadAllBytes(files.Source));
            Assert.Equal(revision, document.Revision);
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

        [Fact]
        public void IndexedScalarUpdatesPersistNullTransitionsAndKeepNativeIndexPages() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb", indexed: true);
            byte[] original = File.ReadAllBytes(files.Source);
            using var document = AccessDocument.Load(files.Source);
            DateTime date = new DateTime(2026, 12, 1, 13, 15, 17, 125);
            Guid token = new Guid("e6201394-6ec2-4c12-b21b-9635c34447ac");
            document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Update(1, new AccessRowValues {
                    ["Name"] = null, ["Amount"] = null, ["Flag"] = true, ["Tiny"] = (byte)230, ["Small"] = (short)-32000,
                    ["Price"] = -45.1234m, ["Real"] = 1.5f, ["Wide"] = -6.25d, ["Date"] = date, ["Token"] = token
                }),
                AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = "Śnieg", ["Amount"] = 250, ["Flag"] = false })
            });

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
        public void SecondaryIndexFieldAndMixedBatchLeaveNoEditedCopy() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb", indexed: true);
            using var document = AccessDocument.Load(files.Source);
            Assert.Throws<ArgumentException>(() => document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Band"] = 2 })
            }));
            Assert.False(File.Exists(files.Destination));

            Assert.Throws<NotSupportedException>(() => document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Amount"] = 99 }), AccessRowEdit.Delete(2)
            }));
            Assert.False(File.Exists(files.Destination));
        }

        [Fact]
        public void InvalidEditBatchLeavesTheDestinationAbsentAndCanBeRetried() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            using var document = AccessDocument.Load(files.Source);
            var update = AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = "Update" });

            Assert.Throws<ArgumentException>(() => document.SaveEditedTableCopy(files.Destination, "Items", new[] { update, AccessRowEdit.Delete(99) }));
            Assert.False(File.Exists(files.Destination));
            Assert.Throws<ArgumentException>(() => document.SaveEditedTableCopy(files.Destination, "Items", new[] { AccessRowEdit.Insert(2, new AccessRowValues()) }));
            Assert.False(File.Exists(files.Destination));
            Assert.Throws<ArgumentException>(() => document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["Id"] = 99 })
            }));
            Assert.False(File.Exists(files.Destination));

            Assert.Throws<ArgumentException>(() => document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Insert(12, new AccessRowValues { ["Name"] = "\uFEFFchanges meaning on disk" })
            }));
            Assert.False(File.Exists(files.Destination));

            document.SaveEditedTableCopy(files.Destination, "Items", new[] { update });
            Assert.True(File.Exists(files.Destination));
        }

        [Fact]
        public void EditedCopyRejectsExistingDestinationLockCancellationAndStaleSource() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb");
            using var document = AccessDocument.Load(files.Source);
            var edits = new[] { AccessRowEdit.Delete(3) };
            byte[] original = File.ReadAllBytes(files.Source);
            Assert.Throws<IOException>(() => document.SaveEditedTableCopy(files.Source, "Items", edits));
            Assert.Equal(original, File.ReadAllBytes(files.Source));

            File.WriteAllText(files.Destination, "Existing output");
            Assert.Throws<IOException>(() => document.SaveEditedTableCopy(files.Destination, "Items", edits));
            Assert.Equal("Existing output", File.ReadAllText(files.Destination));
            File.Delete(files.Destination);

            string sidecar = Path.ChangeExtension(files.Source, ".laccdb");
            File.WriteAllBytes(sidecar, Array.Empty<byte>());
            Assert.Throws<IOException>(() => document.SaveEditedTableCopy(files.Destination, "Items", edits));
            Assert.False(File.Exists(files.Destination));
            File.Delete(sidecar);

            Assert.ThrowsAny<OperationCanceledException>(() =>
                document.SaveEditedTableCopy(files.Destination, "Items", edits, new CancellationToken(canceled: true)));
            Assert.False(File.Exists(files.Destination));
            using (var competing = File.Open(files.Source, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
                Assert.Throws<IOException>(() => document.SaveEditedTableCopy(files.Destination, "Items", edits));
                Assert.False(File.Exists(files.Destination));
            }

            // Change the fingerprint while keeping the original size so the check
            // proves byte identity as well as length.
            original[original.Length - 1] ^= 1;
            File.WriteAllBytes(files.Source, original);
            Assert.Throws<IOException>(() => document.SaveEditedTableCopy(files.Destination, "Items", edits));
            Assert.False(File.Exists(files.Destination));
        }

        [Fact]
        public void EditedCopyRejectsAReferencedTableBeforePublishing() {
            using var files = new EditFixture(AccessFileFormat.Accdb, ".accdb", related: true);
            using var document = AccessDocument.Load(files.Source);
            var error = Assert.Throws<NotSupportedException>(() =>
                document.SaveEditedTableCopy(files.Destination, "Items", new[] { AccessRowEdit.Delete(1) }));

            Assert.Contains("relationships", error.Message);
            Assert.False(File.Exists(files.Destination));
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
            document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Update(2, new AccessRowValues { ["Name"] = new string('\u0142', 189) }),
                AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = new string('\u0142', 249) })
            });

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
            document.SaveEditedTableCopy(files.Destination, "Items", new[] {
                AccessRowEdit.Insert(12, new AccessRowValues { ["Name"] = "Added", ["Amount"] = 5 }),
                AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = "Changed" })
            });
            Assert.Throws<NotSupportedException>(() => document.SaveEditedTableCopy(
                Path.Combine(Path.GetDirectoryName(files.Destination)!, "deleted.accdb"), "Items", new[] { AccessRowEdit.Delete(2) }));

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
