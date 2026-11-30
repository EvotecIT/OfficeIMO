using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Data;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Theory]
    [InlineData("XmlStream")]
    [InlineData("XmlMaterialized")]
    [InlineData("XmlOrdered")]
    [InlineData("AdaptiveStream")]
    [InlineData("DomStream")]
    [InlineData("DomMaterialized")]
    [InlineData("ParallelSnapshot")]
    public void TypedObjects_SkipStyledBlankRowBeforeConstructingOrSettingProperties(string readPath) {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.StyledBlank.{Guid.NewGuid():N}.xlsx");
        try {
            using (var workbook = ExcelDocument.Create(path)) {
                var sheet = workbook.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Note");
                sheet.Cell(1, 2).SetValue("Value");
                sheet.Cell(2, 2).SetNumberFormat("0.00");
                sheet.Cell(3, 1).SetNumberFormat("@");
                sheet.Cell(3, 2).SetValue(42);
                workbook.Save();
            }

            var options = new ExcelReaderOptions { SkipEmptyMappedRows = true, FillBlanksInRanges = true };
            if (readPath.StartsWith("Xml", StringComparison.Ordinal)) {
                options.CellValueConverter = static _ => ExcelCellValue.NotHandled;
            }

            int constructorCallsBeforeRead = RejectsNullValueRow.ConstructorCalls;
            var actual = Assert.Single(ReadSavedRows());
            Assert.Equal(1, RejectsNullValueRow.ConstructorCalls - constructorCallsBeforeRead);
            Assert.Equal(42, actual.Value);
            Assert.Null(actual.Note);

            IEnumerable<RejectsNullValueRow> ReadSavedRows() {
                if (readPath.StartsWith("Dom", StringComparison.Ordinal)) {
                    using var package = SpreadsheetDocument.Open(path, isEditable: true);
                    using var dom = ExcelDocumentReader.Wrap(ExcelPartRef.FromSdk(package.WorkbookPart!), options);
                    var domSheet = dom.GetSheet("Data");
                    return readPath == "DomMaterialized"
                        ? domSheet.ReadObjects<RejectsNullValueRow>("A1:B3", ExcelExecutionMode.Sequential).ToArray()
                        : domSheet.ReadObjectsStream<RejectsNullValueRow>("A1:B3").ToArray();
                }

                using var reader = ExcelDocumentReader.Open(path, options);
                var worksheet = reader.GetSheet("Data");
                return readPath switch {
                    "XmlMaterialized" => worksheet.ReadObjects<RejectsNullValueRow>("A1:B3", ExcelExecutionMode.Sequential).ToArray(),
                    "XmlOrdered" => worksheet.ReadObjects<RejectsNullValueRow>("A1:B3", ExcelExecutionMode.Automatic).ToArray(),
                    "ParallelSnapshot" => worksheet.ReadObjects<RejectsNullValueRow>("A1:B3", ExcelExecutionMode.Parallel).ToArray(),
                    _ => worksheet.ReadObjectsStream<RejectsNullValueRow>("A1:B3").ToArray()
                };
            }
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ParallelTypedObjects_FilteredBatchesPreserveTheValidPrefixBeforeASourceError(bool emptyBatch) {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.FilteredBatch.{Guid.NewGuid():N}.xlsx");
        var original = new FormatException("The last source value could not be read.");
        int errorRow = emptyBatch ? 8 : 4;
        try {
            using (var workbook = ExcelDocument.Create(path)) {
                var sheet = workbook.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Id");
                sheet.Cell(2, 1).SetValue(42);
                sheet.Cell(3, 1).SetNumberFormat("0.00");
                if (emptyBatch) {
                    sheet.Cell(6, 1).SetValue(17);
                    sheet.Cell(7, 1).SetNumberFormat("0.00");
                }
                sheet.Cell(errorRow, 1).SetValue(99);
                workbook.Save();
            }

            var unfiltered = Read(skipEmpty: false);
            var filtered = Read(skipEmpty: true);

            Assert.Equal(emptyBatch ? new int?[] { 42, 17 } : new int?[] { 42 },
                unfiltered.Where(id => id.HasValue));
            Assert.Equal(unfiltered.Where(id => id.HasValue), filtered);
        } finally {
            File.Delete(path);
        }

        List<int?> Read(bool skipEmpty) {
            using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions {
                A1Range = $"A1:A{errorRow}",
                SkipEmptyMappedRows = skipEmpty,
                InferSchema = true,
                SchemaSampleRows = 1,
                MaxDataReaderChunkRows = 1,
                CellValueConverter = context => context.RawText == "99" ? throw original : ExcelCellValue.NotHandled
            });
            var rows = new List<int?>();
            Assert.Same(original, Assert.Throws<FormatException>(() => {
                foreach (var row in reader.RowsAsParallel<EmptyMappedRow>(new ParallelRowMappingOptions {
                    MaxDegreeOfParallelism = 2, BatchSize = 2
                })) {
                    rows.Add(row.Id);
                }
            }));
            return rows;
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ParallelTypedObjects_EmptyFilteredBatchesKeepSourceLookaheadBounded(bool skipEmpty) {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Lookahead.{Guid.NewGuid():N}.xlsx");
        try {
            using (var workbook = ExcelDocument.Create(path)) {
                var sheet = workbook.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Id");
                sheet.Cell(2, 1).SetValue(42);
                sheet.Cell(3, 1).SetNumberFormat("0.00");
                sheet.Cell(500, 1).SetValue(99);
                workbook.Save();
            }

            bool convertedLastValue = false;
            using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions {
                A1Range = "A1:A500",
                SkipEmptyMappedRows = skipEmpty,
                InferSchema = true,
                SchemaSampleRows = 1,
                MaxDataReaderChunkRows = 1,
                CellValueConverter = context => {
                    if (context.RawText == "99") convertedLastValue = true;
                    return ExcelCellValue.NotHandled;
                }
            });
            using var rows = reader.RowsAsParallel<EmptyMappedRow>(new ParallelRowMappingOptions {
                MaxDegreeOfParallelism = 2, BatchSize = 1
            }).GetEnumerator();

            Assert.True(rows.MoveNext());
            Assert.Equal(42, rows.Current.Id);
            Assert.False(convertedLastValue, "The first result must be delivered before reading row 500.");

            var remainingValues = new List<int>();
            while (rows.MoveNext()) {
                if (rows.Current.Id is int value) remainingValues.Add(value);
            }
            Assert.Equal(new[] { 99 }, remainingValues);
            Assert.True(convertedLastValue);
        } finally {
            File.Delete(path);
        }
    }

    private sealed class RejectsNullValueRow {
        private static int _constructorCalls;
        private int? _value;

        public RejectsNullValueRow() => Interlocked.Increment(ref _constructorCalls);

        public static int ConstructorCalls => Volatile.Read(ref _constructorCalls);

        public int? Value {
            get => _value;
            set => _value = value ?? throw new InvalidOperationException("Value cannot be null.");
        }

        public string? Note { get; set; } = "initial";
    }
}
