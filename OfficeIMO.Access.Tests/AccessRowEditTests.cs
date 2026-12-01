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

        private sealed class EditFixture : IDisposable {
            private readonly string _directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-Access-Edits-" + Guid.NewGuid().ToString("N"));

            internal EditFixture(AccessFileFormat format, string extension, bool related = false) {
                Directory.CreateDirectory(_directory);
                Source = Path.Combine(_directory, "original" + extension);
                Destination = Path.Combine(_directory, "edited" + extension);
                using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
                AccessTable table = document.Tables.Add("Items");
                table.Columns.AddAutoNumber("Id");
                table.Columns.Add("Name", AccessDataType.ShortText, 40);
                table.Columns.Add("Amount", AccessDataType.Int32);
                table.Indexes.AddPrimaryKey("PrimaryKey", "Id");
                table.AppendRow(new AccessRowValues { ["Name"] = "Original", ["Amount"] = 100 });
                table.AppendRow(new AccessRowValues { ["Name"] = "Second", ["Amount"] = 200 });
                table.AppendRow(new AccessRowValues { ["Name"] = "Delete", ["Amount"] = 300 });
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
