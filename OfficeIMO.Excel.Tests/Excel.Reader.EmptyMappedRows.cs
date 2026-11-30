using DocumentFormat.OpenXml.Packaging;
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
                + (readPath is "BufferedStream" or "DomBuffered" ? unmappedOnly + styleOnly : styleOnly + unmappedOnly)
                + zero + emptyText
                + $"<row r=\"{lastRow}\"><c r=\"A{lastRow}\"><v>42</v></c></row>"
                + "</sheetData></worksheet>";
            ReplaceZipEntry(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml));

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
                return readPath == "PublicSequential"
                    ? reader.RowsAs<EmptyMappedRow>().ToArray()
                    : reader.RowsAsParallel<EmptyMappedRow>(new ParallelRowMappingOptions {
                        MaxDegreeOfParallelism = 2, BatchSize = 128
                    }).ToArray();
            }

            if (readPath.StartsWith("Dom", StringComparison.Ordinal)) {
                using var package = SpreadsheetDocument.Open(path, isEditable: true);
                using var dom = ExcelDocumentReader.Wrap(ExcelPartRef.FromSdk(package.WorkbookPart!), options);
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
                "XmlOrdered" => ExcelExecutionMode.Automatic,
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
            ReplaceZipEntry(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml));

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

    private sealed class EmptyMappedRow {
        [ExcelColumn("Column1")]
        public int? Id { get; set; }

        [ExcelColumn("Column2")]
        public string? Label { get; set; }
    }
}
