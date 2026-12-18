using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessCascadeTests {
        [Theory]
        [InlineData(AccessFileFormat.Mdb, AccessFileFormat.Accdb)]
        [InlineData(AccessFileFormat.Accdb, AccessFileFormat.Mdb)]
        public void KeyChangesAndExplicitDeletesFollowConvertedLinks(AccessFileFormat source, AccessFileFormat target) {
            using var database = CreateData(source);
            using var original = new MemoryStream();
            database.Save(original);
            using var input = AccessDocument.Load(original);
            var parent = input.Tables["Parents"];
            Assert.Throws<InvalidDataException>(() => parent.EditRows(new[] { AccessRowEdit.ChangeKey(1, 2) }));
            Assert.Throws<InvalidDataException>(() => parent.EditRows(new[] { AccessRowEdit.Delete(1) }));
            parent.EditRows(new[] { AccessRowEdit.ChangeKey(1, 5) });
            using var copy = new MemoryStream();
            input.Save(copy, new AccessSaveOptions { Format = target });
            using var reopened = AccessDocument.Load(copy);
            Assert.Equal(AccessCascades.Update | AccessCascades.Delete, reopened.Relationships["ParentChildren"].Cascade);
            using (var rows = reopened.Tables["Children"].OpenDataReader()) {
                Assert.True(rows.Read());
                Assert.Equal(5, rows.GetInt32(1));
            }
            reopened.Tables["Parents"].EditRows(new[] { AccessRowEdit.Delete(5, cascade: true) });
            Assert.Equal(1, reopened.Tables["Parents"].RowCount);
            using var left = reopened.Tables["Children"].OpenDataReader();
            Assert.True(left.Read());
            Assert.Equal(2, left.GetInt32(1));
            Assert.False(left.Read());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, AccessFileFormat.Accdb, true)]
        [InlineData(AccessFileFormat.Accdb, AccessFileFormat.Mdb, false)]
        public void ConversionCannotTurnInconsistentCascadeMetadataIntoEnforcedActions(AccessFileFormat source,
            AccessFileFormat target, bool delete) {
            using var database = CreateData(source);
            using var original = new MemoryStream();
            database.Save(original);
            byte[] data = original.ToArray();
            // The synthetic child link is the sole related-type 2 logical index with both actions set.
            int link = Enumerable.Range(4096, data.Length - 4096 - 28).Single(i =>
                data[i] == 0x59 && data[i + 1] == 6 && data[i + 12] == 2 &&
                data[i + 21] == 1 && data[i + 22] == 1 && data[i + 23] == 2);
            data[link + (delete ? 22 : 21)] = 0;
            using var damaged = AccessDocument.Load(new MemoryStream(data));
            foreach (bool allowLoss in new[] { false, true }) {
                var options = new AccessSaveOptions { Format = target, LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail };
                Assert.NotEqual(AccessOperationStatus.Supported, damaged.AssessSave(options).Status);
                using var output = new MemoryStream(new byte[] { 1, 2, 3 });
                Assert.Throws<AccessOperationNotSupportedException>(() => damaged.Save(output, options));
                Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray());
            }
        }

        [Fact]
        public void ConflictingCascadeRollsBackBothTablesAndCanBeRetried() {
            using var database = CreateData(AccessFileFormat.Accdb);
            using var original = new MemoryStream();
            database.Save(original);
            using var input = AccessDocument.Load(original);
            var parent = input.Tables["Parents"];
            var child = input.Tables["Children"];
            using (var scope = input.BeginUpdate()) {
                parent.EditRows(new[] { AccessRowEdit.Delete(1, cascade: true) });
                child.EditRows(new[] { AccessRowEdit.Update(10, new AccessRowValues { ["ParentId"] = 2 }) });
                Assert.Throws<InvalidOperationException>(() => scope.Commit());
            }
            Assert.Equal(2, parent.RowCount);
            Assert.Equal(2, child.RowCount);
            parent.EditRows(new[] { AccessRowEdit.Delete(1, cascade: true) });
            Assert.Equal(1, child.RowCount);
        }

        private static AccessDocument CreateData(AccessFileFormat format) {
            var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var parent = document.Tables.Add("Parents");
            var child = document.Tables.Add("Children");
            parent.Columns.Add("Id", AccessDataType.Int32);
            child.Columns.Add("Id", AccessDataType.Int32);
            child.Columns.Add("ParentId", AccessDataType.Int32);
            parent.Indexes.AddPrimaryKey("ParentPK", "Id");
            child.Indexes.AddPrimaryKey("ChildPK", "Id");
            document.Relationships.Add("ParentChildren", parent.Columns["Id"], child.Columns["ParentId"],
                AccessCascades.Update | AccessCascades.Delete);
            for (int i = 1; i <= 2; i++) {
                parent.AppendRow(new AccessRowValues { ["Id"] = i });
                child.AppendRow(new AccessRowValues { ["Id"] = i * 10, ["ParentId"] = i });
            }
            return document;
        }
    }
}
