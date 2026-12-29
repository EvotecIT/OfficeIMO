using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Cell enumeration of an unchanged workbook reads the package bytes it was loaded from, so
    /// these cover the boundary with editing and the values only that route has to reproduce.
    /// </summary>
    public class ExcelEnumerateCellsSnapshotTests {
        private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private static bool IsWorksheetRootLoaded(ExcelSheet sheet) => ExcelPartRef.WorksheetForMetadata(sheet).IsRootLoaded;

        [Fact]
        public void LargeWorksheetReadsTheSameWhileItInflatesInTheBackground() {
            // Over a megabyte of worksheet XML inflates on a worker while this thread loads a large shared-string table.
            byte[] package;
            using (var created = ExcelDocument.Create()) {
                ExcelSheet sheet = created.AddSheet("Data");
                for (int row = 1; row <= 30_000; row++) {
                    sheet.Cell(row, 1).Value("Shared string item number " + row + " of the large table");
                    sheet.Cell(row, 2).Value(row * 0.25d);
                }
                using var saved = new MemoryStream();
                created.Save(saved);
                package = saved.ToArray();
            }

            var sequential = new ExcelReaderOptions();
            sequential.Execution.Mode = ExcelExecutionMode.Sequential;
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet data = document.Sheets[0];
            // The first read loads the shared strings, so the background one goes first.
            var actual = data.EnumerateCells().Select(cell => (cell.Row, cell.Column, cell.Value)).ToList();
            var expected = data.EnumerateCells(sequential).Select(cell => (cell.Row, cell.Column, cell.Value)).ToList();
            Assert.Equal(60_000, expected.Count);
            Assert.Equal(expected, actual);
        }

        [Fact]
        public void EnumerationFollowsEditsMadeBetweenAndDuringReads() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet sheet = document.Sheets[0];
            Assert.Equal(new object[] { 1d, 2d }, sheet.EnumerateCells().Select(cell => cell.Value!).ToArray());

            using (var cells = sheet.EnumerateCells().GetEnumerator()) {
                Assert.True(cells.MoveNext());
                sheet.Cell(1, 1).Value(10d);
                Assert.True(cells.MoveNext());
                Assert.Equal(2d, cells.Current.Value);
                Assert.False(cells.MoveNext());
            }

            Assert.Equal(new object[] { 10d, 2d }, sheet.EnumerateCells().Select(cell => cell.Value!).ToArray());

            using var saved = new MemoryStream();
            document.Save(saved);
            Assert.Equal(new object[] { 10d, 2d }, sheet.EnumerateCells().Select(cell => cell.Value!).ToArray());

            sheet.Cell(1, 2).Value(20d);
            Assert.Equal(new object[] { 10d, 20d }, sheet.EnumerateCells().Select(cell => cell.Value!).ToArray());
        }

        [Fact]
        public void EditedWorkbookReadsUntouchedSheetsFromThePackageWithoutLoadingThem() {
            byte[] package = CreatePackage(
                ("Edited", "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>"),
                ("Untouched", "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\"><v>2</v></c></row>"));
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet edited = document["Edited"];
            ExcelSheet untouched = document["Untouched"];
            edited.Cell(1, 2).Value("added");

            using (var cells = untouched.EnumerateCells().GetEnumerator()) {
                Assert.True(cells.MoveNext());
                Assert.Equal("shared", cells.Current.Value);
                edited.Cell(1, 3).Value("added later");
                Assert.True(cells.MoveNext());
                Assert.Equal(2d, cells.Current.Value);
            }

            Assert.Equal(new object[] { "shared", "added", "added later" }, edited.EnumerateCells().Select(cell => cell.Value!).ToArray());
            Assert.Equal("shared", untouched.ToDataTable(headersInFirstRow: false).Rows[0][0]);

            var loaded = document.Sheets.ToDictionary(sheet => sheet.Name, IsWorksheetRootLoaded);
            Assert.True(loaded["Edited"]);
            Assert.False(loaded["Untouched"]);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void EditedReadersUseUnsavedOwnedDateFormats(bool flushStyles) {
            byte[] package = CreatePackage(withStyles: true,
                ("Data", "<row r=\"1\"><c r=\"A1\"><v>45351</v></c></row>"));
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet sheet = document["Data"];

            _ = document.Inspect();
            sheet.Cell(1, 1).NumberFormat("yyyy-mm-dd");
            if (flushStyles) _ = document.InspectSignatures();
            Assert.False(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.WorkbookStyles).IsRootLoaded);

            var date = new DateTime(2024, 2, 29);
            Assert.Equal(date, Assert.Single(sheet.EnumerateCells()).Value);
            Assert.Equal(date, sheet.ToDataTable(headersInFirstRow: false).Rows[0][0]);
        }

        [Fact]
        public void EnumerationSeesPendingEditsInTheLiveGrid() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet sheet = document.Sheets[0];
            Assert.Equal(1d, sheet.EnumerateCells().Single().Value);

            _ = sheet.GetOrCreateSheetData();
            sheet.Cell(1, 1).Value(5d);

            Assert.Equal(5d, sheet.EnumerateCells().Single().Value);
        }

        [Fact]
        public void ExplicitBlankAndWhitespaceValuesAreCellContent() {
            byte[] package = CreatePackage(
                "<row r=\"1\"><c r=\"A1\"><v></v></c><c r=\"B1\" t=\"str\"><f>\"\"</f><v></v></c>"
                + "<c r=\"C1\" t=\"str\"><v>  </v></c><c r=\"D1\" t=\"inlineStr\"><is><t>  </t></is></c>"
                + "<c r=\"E1\" t=\"s\"><v>1</v></c><c r=\"F1\"/></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet sheet = document.Sheets[0];

            var cells = sheet.EnumerateCells().Select(cell => (cell.Column, cell.Value)).ToArray();
            Assert.Equal(new (int, object?)[] { (1, ""), (2, ""), (3, "  "), (4, "  "), (5, "   ") }, cells);

            var range = sheet.EnumerateRange("A1:E1").Select(cell => cell.Value).ToArray();
            Assert.Equal(new object?[] { "", "", "  ", "  ", "   " }, range);
        }

        [Fact]
        public void InvalidCellTypeIsRejectedWhetherOrNotTheWorkbookHasBeenEdited() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\" t=\"zz\"><v>1</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));

            Assert.Throws<FormatException>(() => document.Sheets[0].EnumerateCells().ToArray());
        }

        [Theory]
        [InlineData("r=\"bad\"", "")]
        [InlineData("r=\"1\"", "t=\"bogus\"")]
        public void TabularProjectionRejectsMalformedWrittenAttributes(string rowAttribute, string cellAttribute) {
            byte[] package = CreatePackage($"<row {rowAttribute}><c r=\"A1\" {cellAttribute}><v>42</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));

            Assert.Throws<FormatException>(() => document.Sheets[0].ToDataTable(headersInFirstRow: false));
        }

        [Fact]
        public void EditableCellEnumerationRejectsAMalformedStyleIndex() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\" s=\"bad\"><v>42</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            // Open the worksheet for editing so enumeration reads the live tree, not a snapshot of the saved bytes.
            _ = ExcelPartRef.WorksheetForMetadata(document.Sheets[0]).Root;
            document.MarkPackageDirty();

            Assert.Throws<FormatException>(() => document.Sheets[0].EnumerateCells().ToArray());
        }

        [Fact]
        public void NonCanonicalUnloadedWorksheetUsesEditedStyles() {
            byte[] package = CreatePackage(withStyles: true,
                ("Edited", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"),
                ("Untouched", "<row r=\"1\"><c r=\"A1\" s=\"1\"><v>42</v></c><c r=\"B1\" t=\"str\"><v>   </v></c></row>"));
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet untouched = document["Untouched"];
            document["Edited"].Cell(1, 1).Value(2);
            document.EditCellStyles(styles => {
                var format = styles.CellFormat(1);
                format.SetUInt32Attribute("numFmtId", 14U);
                format.SetBooleanAttribute("applyNumberFormat", true);
                return true;
            });
            Assert.False(IsWorksheetRootLoaded(untouched));

            Assert.Equal(new DateTime(1900, 2, 11), untouched.ToDataTable(headersInFirstRow: false).Rows[0][0]);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void OpenDocumentKeepsItsContentWhenTheSourceFileIsReplaced(bool fileBacked) {
            string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Snapshot.{Guid.NewGuid():N}.xlsx");
            try {
                File.WriteAllBytes(path, CreatePackage("<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"));
                using var document = ExcelDocument.Load(path, new ExcelLoadOptions { FileBacked = fileBacked });
                ExcelSheet sheet = document.Sheets[0];

                File.WriteAllBytes(path, CreatePackage("<row r=\"1\"><c r=\"A1\"><v>2</v></c></row>"));

                Assert.Equal(1d, sheet.EnumerateCells().Single().Value);
                using var reader = sheet.CreateDataReader(new ExcelReaderOptions { HasHeaderRow = false });
                Assert.True(reader.Read());
                Assert.Equal(1d, reader.GetValue(0));
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void FileBackedEnumerationSurvivesSaveAndFollowsTheSavedWorkbook() {
            string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Snapshot.{Guid.NewGuid():N}.xlsx");
            try {
                File.WriteAllBytes(path, CreatePackage("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c></row>"));
                using var document = ExcelDocument.Load(path, new ExcelLoadOptions { FileBacked = true });
                ExcelSheet sheet = document.Sheets[0];

                using (var cells = sheet.EnumerateCells().GetEnumerator()) {
                    Assert.True(cells.MoveNext());
                    sheet.Cell(1, 1).Value(10d);
                    document.Save();
                    Assert.True(cells.MoveNext());
                    Assert.Equal(2d, cells.Current.Value);
                }

                Assert.Equal(new object[] { 10d, 2d }, sheet.EnumerateCells().Select(cell => cell.Value!).ToArray());
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void TabularReadersPreserveNonCanonicalWorksheetValues() {
            byte[] whitespace = CreatePackage("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>   </v></c></row>");
            using (var document = ExcelDocument.Load(new MemoryStream(whitespace))) {
                Assert.Equal("   ", document.Sheets[0].ToDataTable(headersInFirstRow: false).Rows[0][0]);
            }

            byte[] outsideGrid = CreatePackage(
                "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row><row r=\"1048577\"><c r=\"A1048577\"><v>2</v></c></row>");
            using (var document = ExcelDocument.Load(new MemoryStream(outsideGrid))) {
                using var reader = document.Sheets[0].CreateDataReader(new ExcelReaderOptions { HasHeaderRow = false });
                Assert.True(reader.Read());
                Assert.Equal(1d, reader.GetValue(0));
            }
        }

        [Fact]
        public void NonCanonicalWorksheetAndItsNeighbourReadWithoutLoadingEditableRoots() {
            byte[] package = CreatePackage(
                ("Good", "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"),
                ("Bad", "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>   </v></c></row>"));
            using var document = ExcelDocument.Load(new MemoryStream(package));

            Assert.Equal(1d, document["Good"].ToDataTable(headersInFirstRow: false).Rows[0][0]);
            Assert.Equal("   ", document["Bad"].ToDataTable(headersInFirstRow: false).Rows[0][0]);

            var loaded = document.Sheets.ToDictionary(sheet => sheet.Name, IsWorksheetRootLoaded);
            Assert.False(loaded["Good"]);
            Assert.False(loaded["Bad"]);
        }

        [Fact]
        public void StreamingReadersPassWholeSheetsThatDenseReadsStillLimit() {
            byte[] package = CreatePackage(string.Concat(Enumerable.Range(1, 30).Select(row =>
                $"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"B{row}\"><v>{row}</v></c></row>")));
            using var document = ExcelDocument.Load(new MemoryStream(package));
            ExcelSheet sheet = document.Sheets[0];
            var options = new ExcelReaderOptions { MaxRangeCells = 10, HasHeaderRow = false };

            using (var reader = sheet.CreateDataReader(options)) {
                int rows = 0;
                while (reader.Read()) rows++;
                Assert.Equal(30, rows);
            }

            Assert.Throws<OfficeLimitExceededException>(() => sheet.ToDataTable(false, options));
        }

        [Fact]
        public void ChunkOverTheBufferedCellLimitFailsTheSameOnBothRoutes() {
            byte[] package = CreatePackage(
                "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row><row r=\"1048576\"><c r=\"CV1048576\"><v>2</v></c></row>");
            var options = new ExcelReaderOptions { HasHeaderRow = false, MaxDataReaderBufferedCells = 50_000 };
            static void ReadFirstRow(ExcelSheet sheet, ExcelReaderOptions readerOptions) {
                using var reader = sheet.CreateDataReader(readerOptions);
                reader.Read();
            }

            using var loaded = ExcelDocument.Load(new MemoryStream(package));
            using var exposed = ExcelDocument.Load(new MemoryStream(package));
            _ = exposed.WorkbookPartRoot;

            Assert.Throws<OfficeLimitExceededException>(() => ReadFirstRow(exposed.Sheets[0], options));
            Assert.Throws<OfficeLimitExceededException>(() => ReadFirstRow(loaded.Sheets[0], options));
        }

        [Fact]
        public void BlankCellsOfAWideSheetDoNotCountAgainstTheBufferedCellLimitOnEitherRoute() {
            byte[] package = CreatePackage(
                "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row><row r=\"5000\"><c r=\"XFD5000\"><v>2</v></c></row>");
            var options = new ExcelReaderOptions { HasHeaderRow = false };
            using var loaded = ExcelDocument.Load(new MemoryStream(package));
            using var exposed = ExcelDocument.Load(new MemoryStream(package));
            _ = exposed.WorkbookPartRoot;

            foreach (ExcelSheet sheet in new[] { exposed.Sheets[0], loaded.Sheets[0] }) {
                using var reader = sheet.CreateDataReader(options);
                Assert.True(reader.Read());
                Assert.Equal(1, reader.GetInt32(0));
                int rows = 1;
                while (reader.Read()) {
                    rows++;
                    Assert.Equal(rows != 5000, reader.IsDBNull(16383));
                }
                Assert.Equal(5000, rows);
            }
        }

        [Theory]
        [InlineData(0)]
        [InlineData(1_048_576)]
        public void SheetWiderThanOneMaximumChunkStaysOnTheReadOnlyRoute(int padding) {
            string prefix = padding == 0 ? string.Empty : "<!--" + new string(' ', padding) + "-->";
            byte[] package = CreatePackage(prefix + string.Concat(Enumerable.Range(1, 30).Select(row =>
                $"<row r=\"{row}\">{string.Concat("ABCDE".Select(column => $"<c r=\"{column}{row}\"><v>{row}</v></c>"))}</row>")));
            var options = new ExcelReaderOptions {
                HasHeaderRow = false, MaxDataReaderBufferedCells = 50, MaxDataReaderChunkRows = 8, SchemaSampleRows = 1, MaxDataReaderSchemaSampleRows = 20
            };
            using var document = ExcelDocument.Load(new MemoryStream(package));

            int cells = 0;
            int rowIndex = 0;
            using (var reader = document.Sheets[0].CreateDataReader(options)) {
                while (reader.Read()) {
                    rowIndex++;
                    for (int column = 0; column < reader.FieldCount; column++) Assert.Equal(rowIndex, reader.GetInt32(column));
                    cells += reader.FieldCount;
                }
            }

            Assert.Equal(30, rowIndex);
            Assert.Equal(150, cells);
            Assert.False(IsWorksheetRootLoaded(document.Sheets[0]));
        }

        [Fact]
        public void CultureAppliesToNumberText() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\"><v>1,25</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            var options = new ExcelReaderOptions { Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE") };

            Assert.Equal(1.25d, document.Sheets[0].EnumerateCells(options).Single().Value);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void LargeSnapshotReadRequiresTheIndexedValueNamespace(bool foreignValueNamespace) {
            string valueNamespace = foreignValueNamespace ? " xmlns:p=\"urn:foreign\"" : string.Empty;
            byte[] package = CreatePackage("<!--" + new string(' ', 1_048_576) + "-->"
                + $"<row r=\"1\"><c r=\"A1\"><v{valueNamespace}>42</v></c></row>");
            using var rewritten = new MemoryStream();
            rewritten.Write(package, 0, package.Length);
            rewritten.Position = 0;
            using (var archive = new ZipArchive(rewritten, ZipArchiveMode.Update, leaveOpen: true)) {
                var entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
                string xml;
                using (var text = new StreamReader(entry.Open())) xml = text.ReadToEnd();
                entry.Delete();
                xml = xml.Replace("<sheetData>", "<dimension ref=\"A1:A1\"/><sheetData>");
                xml = xml.Replace("<worksheet ", $"<p:worksheet xmlns:p=\"{SpreadsheetNamespace}\" ");
                foreach (string tag in new[] { "worksheet", "dimension", "sheetData", "row", "c", "v" }) {
                    xml = xml.Replace("<" + tag + ">", "<p:" + tag + ">")
                        .Replace("<" + tag + " ", "<p:" + tag + " ")
                        .Replace("</" + tag + ">", "</p:" + tag + ">");
                }
                using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false));
                writer.Write(xml);
            }
            using var document = ExcelDocument.Load(new MemoryStream(rewritten.ToArray()));
            var options = new ExcelReaderOptions { HasHeaderRow = false, InferSchema = false };
            if (foreignValueNamespace) {
                Assert.Throws<InvalidDataException>(() => {
                    using var rejected = document.CreateDataReader(options);
                    rejected.Read();
                });
            } else {
                using var reader = document.CreateDataReader(options);
                Assert.True(reader.Read());
                Assert.Equal(42, reader.GetInt32(0));
                Assert.False(reader.Read());
                Assert.False(IsWorksheetRootLoaded(document.Sheets[0]));
            }
        }

        [Fact]
        public void CellValueConverterSeesCellsWithoutContent() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"/></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            var options = new ExcelReaderOptions { CellValueConverter = context => new ExcelCellValue(context.RawText ?? "empty") };

            object?[] values = document.Sheets[0].EnumerateCells(options).Select(cell => cell.Value).ToArray();

            Assert.Equal(new object?[] { "1", "empty" }, values);
        }

        [Fact]
        public void CultureAppliesToDateTextCells() {
            byte[] package = CreatePackage("<row r=\"1\"><c r=\"A1\" t=\"d\"><v>01.02.2024</v></c></row>");
            using var document = ExcelDocument.Load(new MemoryStream(package));
            var options = new ExcelReaderOptions { Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE") };

            Assert.Equal(new DateTime(2024, 2, 1), document.Sheets[0].EnumerateCells(options).Single().Value);
        }

        private static byte[] CreatePackage(string rows) => CreatePackage(("Data", rows));

        private static byte[] CreatePackage(params (string Name, string Rows)[] sheets) => CreatePackage(false, sheets);

        private static byte[] CreatePackage(bool withStyles, params (string Name, string Rows)[] sheets) {
            var overrides = new StringBuilder();
            var sheetElements = new StringBuilder();
            var relationships = new StringBuilder();
            for (int index = 1; index <= sheets.Length; index++) {
                overrides.Append($"<Override PartName=\"/xl/worksheets/sheet{index}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                sheetElements.Append($"<sheet name=\"{sheets[index - 1].Name}\" sheetId=\"{index}\" r:id=\"rId{index}\"/>");
                relationships.Append($"<Relationship Id=\"rId{index}\" Type=\"{RelationshipNamespace}/worksheet\" Target=\"worksheets/sheet{index}.xml\"/>");
            }

            if (withStyles) {
                overrides.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
                relationships.Append($"<Relationship Id=\"rId901\" Type=\"{RelationshipNamespace}/styles\" Target=\"styles.xml\"/>");
            }

            using var output = new MemoryStream();
            using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                Add(archive, "[Content_Types].xml",
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                    + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                    + overrides
                    + "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>"
                    + "</Types>");
                Add(archive, "_rels/.rels",
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + $"<Relationship Id=\"rId1\" Type=\"{RelationshipNamespace}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Add(archive, "xl/workbook.xml",
                    $"<workbook xmlns=\"{SpreadsheetNamespace}\" xmlns:r=\"{RelationshipNamespace}\"><sheets>{sheetElements}</sheets></workbook>");
                Add(archive, "xl/_rels/workbook.xml.rels",
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + relationships
                    + $"<Relationship Id=\"rId900\" Type=\"{RelationshipNamespace}/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>");
                for (int index = 1; index <= sheets.Length; index++) {
                    Add(archive, $"xl/worksheets/sheet{index}.xml",
                        $"<worksheet xmlns=\"{SpreadsheetNamespace}\"><sheetData>{sheets[index - 1].Rows}</sheetData></worksheet>");
                }
                if (withStyles) {
                    Add(archive, "xl/styles.xml",
                        $"<styleSheet xmlns=\"{SpreadsheetNamespace}\"><cellXfs count=\"2\"><xf numFmtId=\"0\"/><xf numFmtId=\"0\"/></cellXfs></styleSheet>");
                }
                Add(archive, "xl/sharedStrings.xml",
                    $"<sst xmlns=\"{SpreadsheetNamespace}\" count=\"2\" uniqueCount=\"2\"><si><t>shared</t></si><si><t>   </t></si></sst>");
            }

            return output.ToArray();
        }

        private static void Add(ZipArchive archive, string name, string content) {
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(content);
        }
    }
}
