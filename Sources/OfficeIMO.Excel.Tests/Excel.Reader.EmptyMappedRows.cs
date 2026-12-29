using OfficeIMO.Data;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Theory]
    [InlineData("Utf8Materialized")]
    [InlineData("Utf8Stream")]
    [InlineData("XmlMaterialized")]
    [InlineData("FastRange")]
    [InlineData("XmlOrdered")]
    [InlineData("XmlStream")]
    [InlineData("BufferedStream")]
    [InlineData("DomMaterialized")]
    [InlineData("DomStream")]
    [InlineData("DomBuffered")]
    [InlineData("Parallel")]
    [InlineData("ParallelSnapshot")]
    [InlineData("PublicSequential")]
    [InlineData("PublicBuffered")]
    [InlineData("PublicParallel")]
    [InlineData("PublicParallelSnapshot")]
#if NET8_0_OR_GREATER
    [InlineData("PublicAsync")]
#endif
    public async Task TypedObjects_SkipOnlyRowsWithNoStoredMappedValue(string readPath) {
        int lastRow = readPath is "Parallel" or "PublicParallel" or "PublicParallelSnapshot" ? 4101 : 10;
        int dimensionEnd = readPath is "XmlMaterialized" or "XmlOrdered" or "XmlStream" ? 11 : lastRow;
        string styleOnly = "<row r=\"4\"><c r=\"A4\" s=\"0\"/></row>";
        string unmappedOnly = "<row r=\"5\"><c r=\"C5\"><v>25</v></c></row>";
        const string zero = "<row r=\"7\"><c r=\"A7\"><v>0</v></c></row>";
        const string emptyText = "<row r=\"8\"><c r=\"B8\" t=\"inlineStr\"><is><t></t></is></c></row>";
        string path = CreateCompactFastPathWorkbook();
        try {
            string xml = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + $"<dimension ref=\"A3:C{dimensionEnd}\"/><sheetData>"
                + (readPath == "FastRange" ? string.Empty
                    : "<row r=\"3\"><c r=\"A3\" t=\"inlineStr\"><is><t>Id</t></is></c>"
                    + "<c r=\"B3\" t=\"inlineStr\"><is><t>Label</t></is></c>"
                    + "<c r=\"C3\" t=\"inlineStr\"><is><t>Ignored</t></is></c></row>")
                + (readPath is "BufferedStream" or "PublicBuffered" or "DomBuffered" ? unmappedOnly + styleOnly : styleOnly + unmappedOnly)
                + zero + emptyText
                + $"<row r=\"{lastRow}\"><c r=\"A{lastRow}\"><v>42</v></c></row>"
                + "</sheetData></worksheet>";
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml));

            var all = await Read(new ExcelReaderOptions());
            Assert.Equal(lastRow - 3, all.Length);
            Assert.Null(all[0].Id);
            Assert.Null(all[1].Id);
            Assert.Equal(0, all[3].Id);

            var populated = await Read(new ExcelReaderOptions { SkipEmptyMappedRows = true });
            Assert.Collection(populated,
                row => Assert.Equal(0, row.Id),
                row => Assert.Equal(string.Empty, row.Label),
                row => Assert.Equal(42, row.Id));
        } finally {
            File.Delete(path);
        }

        async Task<EmptyMappedRow[]> Read(ExcelReaderOptions options) {
            string range = $"A3:C{lastRow}";
            if (readPath.StartsWith("Public", StringComparison.Ordinal)) {
                options.A1Range = range;
                options.InferSchema = readPath == "PublicParallelSnapshot";
                if (readPath == "PublicParallelSnapshot") {
                    options.TypeConverter = static (_, _, _) => (false, null);
                }
                if (readPath == "PublicBuffered") {
                    // Wide rows out of order are kept by their cells, and a converter makes the reader track the stored ones.
                    options.A1Range = $"A3:IV{lastRow}";
                    options.CellValueConverter = static _ => ExcelCellValue.NotHandled;
                }
                using var reader = ExcelDocument.OpenReader(path, options);
#if NET8_0_OR_GREATER
                if (readPath == "PublicAsync") {
                    var rows = new List<EmptyMappedRow>();
                    await foreach (var row in reader.RowsAsAsync<EmptyMappedRow>()) rows.Add(row);
                    return rows.ToArray();
                }
#else
                await Task.CompletedTask;
#endif
                return readPath is "PublicSequential" or "PublicBuffered"
                    ? reader.RowsAs<EmptyMappedRow>().ToArray()
                    : reader.RowsAsParallel<EmptyMappedRow>(new ParallelRowMappingOptions {
                        MaxDegreeOfParallelism = 2, BatchSize = 128
                    }).ToArray();
            }

            if (readPath.StartsWith("Dom", StringComparison.Ordinal)) {
                using var package = ExcelDocument.Load(path);
                using var dom = ExcelDocumentReader.Wrap(package.WorkbookPartRoot, options);
                var domSheet = dom.GetSheet("Data");
                return readPath == "DomMaterialized"
                    ? domSheet.ReadObjects<EmptyMappedRow>(range, ExcelExecutionMode.Sequential).ToArray()
                    : domSheet.ReadObjectsStream<EmptyMappedRow>(range).ToArray();
            }

            using var workbook = ExcelDocumentReader.Open(path, options);
            var sheet = workbook.GetSheet("Data");
            if (readPath is "Utf8Stream" or "XmlStream" or "BufferedStream") {
                return sheet.ReadObjectsStream<EmptyMappedRow>(range).ToArray();
            }

            var mode = readPath switch {
                "Parallel" or "ParallelSnapshot" => ExcelExecutionMode.Parallel,
                "XmlOrdered" => ExcelExecutionMode.Auto,
                _ => ExcelExecutionMode.Sequential
            };
            return sheet.ReadObjects<EmptyMappedRow>(range, mode).ToArray();
        }
    }

    [Fact]
    public void TypedObjects_SkippingEmptyMappedRowsPreservesWorksheetErrorCoordinates() {
        const int invalidRow = 4101;
        string path = CreateCompactFastPathWorkbook();
        try {
            string xml = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + $"<dimension ref=\"A3:A{invalidRow}\"/><sheetData>"
                + "<row r=\"3\"><c r=\"A3\" t=\"inlineStr\"><is><t>Id</t></is></c></row>"
                + "<row r=\"4\"><c r=\"A4\" s=\"0\"/></row>"
                + "<row r=\"5\"><c r=\"A5\"><v>42</v></c></row>"
                + $"<row r=\"{invalidRow}\"><c r=\"A{invalidRow}\" t=\"s\"><v>99999</v></c></row>"
                + "</sheetData></worksheet>";
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml));

            var expected = ReadFailure(skipEmptyMappedRows: false);
            var actual = ReadFailure(skipEmptyMappedRows: true);
            Assert.Contains($"A{invalidRow}", actual.Message);
            Assert.Equal(expected.Message, actual.Message);
        } finally {
            File.Delete(path);
        }

        InvalidDataException ReadFailure(bool skipEmptyMappedRows) {
            using var workbook = ExcelDocumentReader.Open(path, new ExcelReaderOptions {
                SkipEmptyMappedRows = skipEmptyMappedRows, ValidateWorksheetBeforeFirstRow = true
            });
            return Assert.Throws<InvalidDataException>(() => workbook.GetSheet("Data")
                .ReadObjects<EmptyMappedRow>($"A3:A{invalidRow}", ExcelExecutionMode.Parallel).ToArray());
        }
    }

    [Theory]
    [InlineData(7, false, false)]
    [InlineData(7, true, false)]
    [InlineData(7, true, true)]
    [InlineData(4101, false, false)]
    [InlineData(7, false, false, "IV")]
    [InlineData(7, true, false, "IV")]
    [InlineData(7, true, true, "IV")]
    [InlineData(4101, true, false, "IV")]
    public void TypedObjects_SkipEmptyMappedRowsUsesStoredValuesBeforeCellConversion(int lastRow, bool inferSchema, bool unordered, string lastColumn = "A") {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string cleared = "<row r=\"4\"><c r=\"A4\"><v>42</v></c></row>";
            const string formatted = "<row r=\"5\"><c r=\"A5\" s=\"0\"> </c></row>";
            string xml = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + $"<dimension ref=\"A3:{lastColumn}{lastRow}\"/><sheetData>"
                + "<row r=\"3\"><c r=\"A3\" t=\"inlineStr\"><is><t>Id</t></is></c></row>"
                + (unordered ? formatted + cleared : cleared + formatted)
                + $"<row r=\"{lastRow}\"><c r=\"A{lastRow}\"><v>7</v></c></row>"
                + "</sheetData></worksheet>";
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml));

            var options = new ExcelReaderOptions {
                A1Range = $"A3:{lastColumn}{lastRow}",
                InferSchema = inferSchema,
                CellValueConverter = context => context.RawText == "42" ? new ExcelCellValue(null)
                    : context.RawText == null && context.StyleIndex.HasValue ? new ExcelCellValue(99d)
                    : ExcelCellValue.NotHandled
            };

            using (var reader = ExcelDocument.OpenReader(path, options)) {
                var rows = reader.RowsAs<EmptyMappedRow>().ToArray();
                Assert.Null(rows[0].Id);
                Assert.Equal(99, rows[1].Id);
            }

            options.SkipEmptyMappedRows = true;
            using var filtered = ExcelDocument.OpenReader(path, options);
            var mapped = inferSchema
                ? filtered.RowsAsParallel<EmptyMappedRow>(new ParallelRowMappingOptions { MaxDegreeOfParallelism = 2, BatchSize = 1 })
                : filtered.RowsAs<EmptyMappedRow>();
            Assert.Collection(mapped,
                row => Assert.Null(row.Id),
                row => Assert.Equal(7, row.Id));
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false, 1)]
    [InlineData(true, 1)]
    [InlineData(false, 256)]
    [InlineData(true, 256)]
    public void XlsbTypedObjects_SkipEmptyMappedRowsUsesStoredRecordsBeforeCellConversion(bool inferSchema, int columns) {
        using var workbook = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(workbook, new ExcelWriterOptions { Format = ExcelFileFormat.Xlsb, LeaveOpen = true })) {
            writer.WriteTable("Data", new int?[] { 42, null, 7 }, new[] { "Id" }.Concat(Enumerable.Range(2, columns - 1).Select(column => "Other" + column)).ToArray(), (row, item) => {
                if (item.HasValue) row.Write(item.Value);
                else row.WriteBlank();
                for (int column = 2; column <= columns; column++) row.WriteBlank();
            });
        }

        var options = new ExcelReaderOptions {
            InferSchema = inferSchema,
            CellValueConverter = context => context.RawText switch {
                "42" => new ExcelCellValue(null),
                null => new ExcelCellValue(99d),
                _ => ExcelCellValue.NotHandled
            }
        };
        workbook.Position = 0;
        using (var reader = ExcelDocument.OpenReader(workbook, options)) {
            Assert.Collection(reader.RowsAs<EmptyMappedRow>(),
                row => Assert.Null(row.Id),
                row => Assert.Equal(99, row.Id),
                row => Assert.Equal(7, row.Id));
        }

        workbook.Position = 0;
        options.SkipEmptyMappedRows = true;
        using var filtered = ExcelDocument.OpenReader(workbook, options);
        Assert.Collection(filtered.RowsAs<EmptyMappedRow>(),
            row => Assert.Null(row.Id),
            row => Assert.Equal(7, row.Id));
    }

    private sealed class EmptyMappedRow {
        [ExcelColumn("Column1")]
        public int? Id { get; set; }

        [ExcelColumn("Column2")]
        public string? Label { get; set; }
    }
}
