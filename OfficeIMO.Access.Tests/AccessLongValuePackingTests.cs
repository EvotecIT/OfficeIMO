using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessLongValuePackingTests {
        private static byte[] Save(AccessDocument document) { using MemoryStream output = new MemoryStream(); document.Save(output); return output.ToArray(); }

        [Fact]
        public void LongValuesSharePagesInsteadOfAllocatingOnePagePerValue() {
            const int rowCount = 400;
            string payload = new string('x', 200); // 400 UTF-16 bytes: above the 64-byte inline limit, below one page

            using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
            AccessTable table = database.Tables.Add("Items");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Text", AccessDataType.LongText, null);
            for (int i = 0; i < rowCount; i++) table.AppendRow(new AccessRowValues { ["Id"] = i, ["Text"] = payload });

            byte[] file = Save(database);

            // 400 values x 400 bytes is ~160 KB of payload, which fits in roughly 40 pages. Allocating one
            // 4096-byte page per value - the behaviour this test guards - needs at least 400 pages (1.6 MB).
            Assert.True(file.Length < rowCount * 1024, $"Created database is {file.Length:N0} bytes, so long values are not sharing value pages.");

            using AccessDocument reopened = AccessDocument.Load(new MemoryStream(file));
            using AccessDataReader reader = reopened.Tables["Items"].OpenDataReader();
            int text = reader.GetOrdinal("Text");
            int rows = 0;
            while (reader.Read()) {
                Assert.Equal(payload, reader.GetString(text));
                rows++;
            }
            Assert.Equal(rowCount, rows);
        }

        [Fact]
        public void EachLongValueColumnKeepsItsOwnValuePages() {
            const int rowCount = 300;

            using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
            AccessTable table = database.Tables.Add("Items");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Left", AccessDataType.LongText, null);
            table.Columns.Add("Right", AccessDataType.LongText, null);
            for (int i = 0; i < rowCount; i++) {
                table.AppendRow(new AccessRowValues { ["Id"] = i, ["Left"] = "left-" + i.ToString() + new string('L', 100), ["Right"] = "right-" + i.ToString() + new string('R', 100) });
            }

            byte[] file = Save(database);
            Assert.True(file.Length < rowCount * 1024, $"Created database is {file.Length:N0} bytes, so long values are not sharing value pages.");

            using AccessDocument reopened = AccessDocument.Load(new MemoryStream(file));
            using AccessDataReader reader = reopened.Tables["Items"].OpenDataReader();
            int id = reader.GetOrdinal("Id");
            int left = reader.GetOrdinal("Left");
            int right = reader.GetOrdinal("Right");
            int rows = 0;
            while (reader.Read()) {
                int index = reader.GetInt32(id);
                Assert.Equal("left-" + index.ToString() + new string('L', 100), reader.GetString(left));
                Assert.Equal("right-" + index.ToString() + new string('R', 100), reader.GetString(right));
                rows++;
            }
            Assert.Equal(rowCount, rows);
        }

        [Fact]
        public void LongValuesLargerThanOnePageStillRoundTrip() {
            // 9000 characters is 18000 UTF-16 bytes, so it is chunked across pages rather than packed.
            string payload = string.Concat(Enumerable.Repeat("0123456789", 900));

            using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
            AccessTable table = database.Tables.Add("Items");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Text", AccessDataType.LongText, null);
            table.AppendRow(new AccessRowValues { ["Id"] = 1, ["Text"] = payload });
            table.AppendRow(new AccessRowValues { ["Id"] = 2, ["Text"] = "short" });

            using AccessDocument reopened = AccessDocument.Load(new MemoryStream(Save(database)));
            using AccessDataReader reader = reopened.Tables["Items"].OpenDataReader();
            int id = reader.GetOrdinal("Id");
            int text = reader.GetOrdinal("Text");
            int rows = 0;
            while (reader.Read()) {
                Assert.Equal(rows == 0 ? payload : "short", reader.GetString(text));
                Assert.Equal(rows + 1, reader.GetInt32(id));
                rows++;
            }
            Assert.Equal(2, rows);
        }
    }
}
