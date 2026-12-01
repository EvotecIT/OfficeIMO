using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessAuditTests {
        [Fact]
        public void InspectionUsesStableObjectNamesAndLeavesDynamicReferencesUnresolved() {
            string path = Fixture("Application", "objects-ace12.accdb");
            using var before = AccessDocument.Load(path);
            using var after = AccessDocument.Load(path);
            AccessAuditSnapshot audit = AccessAudit.Inspect(before);

            Assert.Equal("Ace12", audit.Profile);
            Assert.Contains(audit.Objects, item => item.Kind == "form" && item.Name == "FixtureForm");
            AccessAuditObject module = Assert.Single(audit.Objects, item => item.Kind == "vba-module" && item.Name == "FixtureModule");
            Assert.Contains(module.Properties, property => property.Name == "sourceSha256" && property.Value?.Length == 64);
            Assert.DoesNotContain(module.Properties, property => property.Name is "source" or "path");
            Assert.Contains(audit.References, item => item.SourceName == "FixtureModule" && item.Status == "unresolved" && item.TargetName == null);

            AccessAuditComparison compared = AccessAudit.Compare(before, after);
            Assert.Empty(compared.ObjectChanges);
            Assert.Empty(compared.AddedReferences);
            Assert.Empty(compared.RemovedReferences);

            using var limited = AccessDocument.Load(path, new AccessLoadOptions { DecodeApplicationObjects = false });
            Assert.Throws<NotSupportedException>(() => AccessAudit.Compare(before, limited));
        }

        [Fact]
        public void InspectionMarksFilteredTablesAndComparisonRetainsSharedCoverageLimits() {
            string path = Fixture("Jet3", "testV1997.mdb");
            using var full = AccessDocument.Load(path);
            using var selected = AccessDocument.Load(path, new AccessLoadOptions { TableNames = new[] { full.Tables.First().Name } });

            Assert.False(AccessAudit.Inspect(full).IsTableSelection);
            Assert.True(AccessAudit.Inspect(selected).IsTableSelection);
            Assert.Throws<NotSupportedException>(() => AccessAudit.Compare(full, selected));

            AccessAuditComparison report = AccessAudit.Compare(full, full);
            Assert.Equal("NotDecoded", report.BeforeCoverage.VbaStatus);
            Assert.Equal("NotDecoded", report.AfterCoverage.VbaStatus);
            Assert.Empty(report.ObjectChanges);
        }

        [Fact]
        public void SelectedRowsAreMatchedByKeyAndDistinguishNullFromEmptyText() {
            using var before = Rows((1, null), (2, "removed"), (4, "unchanged"));
            using var after = Rows((4, "unchanged"), (1, ""), (3, "added"));

            AccessAuditComparison audit = AccessAudit.Compare(before, after, "Items", maxRows: 3);

            Assert.Empty(audit.ObjectChanges);
            Assert.Collection(audit.RowChanges,
                change => Assert.Equal(new AccessAuditRowChange("1", "modified"), change),
                change => Assert.Equal(new AccessAuditRowChange("2", "removed"), change),
                change => Assert.Equal(new AccessAuditRowChange("3", "added"), change));
            Assert.Throws<InvalidDataException>(() => AccessAudit.Compare(before, after, "Items", maxRows: 2));
        }

        [Fact]
        public void AttachmentExportWritesIndependentBytesAndLeavesNoDirectoryAfterLimitFailure() {
            string parent = Path.Combine(Path.GetTempPath(), "OfficeIMO-AccessAudit-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(parent);
            try {
                using var document = AccessDocument.Load(Fixture("Readers", "values-ace.accdb"));
                string output = Path.Combine(parent, "export");
                Assert.Throws<InvalidDataException>(() => AccessExtraction.ExportAttachments(document, "Structured", "Files",
                    output, maxAttachmentBytes: 255));
                Assert.Empty(Directory.GetFileSystemEntries(parent));

                AccessAttachmentExportReport report = AccessExtraction.ExportAttachments(document, "Structured", "Files", output + Path.DirectorySeparatorChar);
                AccessAttachmentExportFile attachment = Assert.Single(report.Files);
                Assert.Equal(1, attachment.RowNumber);
                Assert.Equal("attachment-00000001.bin", attachment.FileName);
                Assert.Equal("synthetic.bin", attachment.OriginalName);
                Assert.Equal(256, report.TotalBytes);
                Assert.Equal(Enumerable.Range(0, 256).Select(value => (byte)value).ToArray(),
                    File.ReadAllBytes(Path.Combine(output, attachment.FileName)));

                Assert.Throws<IOException>(() => AccessExtraction.ExportAttachments(document, "Structured", "Files", output));
                Assert.Single(Directory.GetFiles(output));
            } finally {
                Directory.Delete(parent, recursive: true);
            }
        }

        private static string Fixture(string directory, string file) =>
            Path.Combine(AppContext.BaseDirectory, "Fixtures", directory, file);

        private static AccessDocument Rows(params (int Key, string? Text)[] values) {
            using var modeled = AccessDocument.Create(new AccessCreateOptions {
                Format = AccessFileFormat.Accdb,
                CreatedAt = new DateTime(2026, 12, 1)
            });
            AccessTable table = modeled.Tables.Add("Items");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Label", AccessDataType.ShortText, 40);
            table.Indexes.AddPrimaryKey("PK_Items", "Id");
            foreach (var (key, text) in values) {
                table.AppendRow(new AccessRowValues { ["Id"] = key, ["Label"] = text });
            }
            using var file = new MemoryStream();
            modeled.Save(file);
            return AccessDocument.Load(file);
        }
    }
}
