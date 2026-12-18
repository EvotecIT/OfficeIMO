using System.Data.Common;
using System.Globalization;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Data;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Fact]
    public void DataReaderApi_UsesOpenForSourcesAndCreateForOpenDocuments() {
        Assert.Contains(typeof(ExcelWorkbookDataReader), typeof(ExcelDocument).Assembly.GetExportedTypes());

        MethodInfo[] methods = typeof(ExcelDocument).GetMethods(
            BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly);

        Assert.Contains(methods, static method =>
            method.Name == "OpenReader"
            && method.IsStatic
            && method.GetParameters().FirstOrDefault()?.ParameterType == typeof(string)
            && method.ReturnType == typeof(ExcelWorkbookDataReader));
        Assert.Contains(methods, static method =>
            method.Name == "OpenReader"
            && method.IsStatic
            && method.GetParameters().FirstOrDefault()?.ParameterType == typeof(Stream)
            && method.ReturnType == typeof(ExcelWorkbookDataReader));
        Assert.Contains(methods, static method =>
            method.Name == "CreateDataReader"
            && !method.IsStatic
            && method.ReturnType == typeof(ExcelWorkbookDataReader));
    }

    [Fact]
    public void OpenDataReader_ExposesWorksheetsAsOrderedResults() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.DataReader.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                var first = document.AddSheet("First");
                first.Cell(1, 1).Value("Value");
                first.Cell(2, 1).Value("One");
                var second = document.AddSheet("Second");
                second.Cell(1, 1).Value("Value");
                second.Cell(2, 1).Value("Two");
                document.Save();
            }

            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(path);
            Assert.Equal(new[] { "First", "Second" }, reader.SheetNames);
            Assert.Equal("First", reader.CurrentSheetName);
            Assert.Equal(0, reader.CurrentSheetIndex);
            Assert.Equal(0, reader.CurrentResultIndex);
            Assert.True(reader.Read());
            Assert.Equal("One", reader.GetString(0));
            Assert.True(reader.NextResult());
            Assert.Equal(1, reader.CurrentSheetIndex);
            Assert.Equal(1, reader.CurrentResultIndex);
            Assert.Equal("Second", reader.CurrentSheetName);
            Assert.True(reader.Read());
            Assert.Equal("Two", reader.GetString(0));
            Assert.False(reader.NextResult());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_SelectsWorksheetIndexAndA1Range() {
        using var document = ExcelDocument.Create(new MemoryStream());
        document.AddSheet("Ignore").Cell(1, 1).Value("Ignored");
        ExcelSheet selected = document.AddSheet("Data");
        selected.Cell(1, 1).Value("Skip");
        selected.Cell(1, 2).Value("Name");
        selected.Cell(2, 1).Value(1);
        selected.Cell(2, 2).Value("Ada");

        using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(
            document.ToBytes(),
            new ExcelReaderOptions { SheetIndex = 1, A1Range = "B1:B2" });

        Assert.Equal("Data", reader.CurrentSheetName);
        Assert.Equal(1, reader.CurrentSheetIndex);
        Assert.Equal(0, reader.CurrentResultIndex);
        Assert.Equal("Name", reader.GetName(0));
        Assert.True(reader.Read());
        Assert.Equal("Ada", reader.GetString(0));
        Assert.False(reader.NextResult());
    }

    [Fact]
    public void OpenDataReader_RejectsSheetNameAndIndexTogether() {
        using var document = ExcelDocument.Create(new MemoryStream());
        document.AddSheet("Data").Cell(1, 1).Value("Value");

        Assert.Throws<ArgumentException>(() => { using var reader = ExcelDocument.OpenReader(
            document.ToBytes(),
            new ExcelReaderOptions { SheetName = "Data", SheetIndex = 0 }); _ = reader.FieldCount; });
    }

    [Fact]
    public void OpenDataReader_XlsbSupportsA1RangeThroughCanonicalEntryPoint() {
        using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(
            GetDataReaderXlsbFixture("basic-values-formula.xlsb"),
            new ExcelReaderOptions { A1Range = "B1:B3" });

        Assert.Equal("Amount", reader.GetName(0));
        Assert.True(reader.Read());
        Assert.Equal(42, reader.GetInt32(0));
        Assert.True(reader.Read());
        Assert.Equal(50, reader.GetInt32(0));
        Assert.False(reader.Read());
    }

    [Fact]
    public void OpenDataReader_GetFieldValueSupportsNullablePrimitives() {
        using var document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Value");
        sheet.Cell(2, 1).Value(42);
        byte[] workbook = document.ToBytes();

        using DbDataReader reader = ExcelDocument.OpenReader(workbook);

        Assert.True(reader.Read());
        Assert.Equal(42, reader.GetFieldValue<int?>(0));
    }

#if NET6_0_OR_GREATER
    [Fact]
    public void OpenDataReader_GetFieldValueSupportsDateOnlyAndTimeOnlyWithoutChangingSchemaTypes() {
        using var document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Date");
        sheet.Cell(1, 2).Value("Time");
        sheet.Cell(2, 1).Value(new DateOnly(2026, 8, 6));
        sheet.Cell(2, 2).Value(new TimeOnly(14, 35, 12));

        using DbDataReader reader = ExcelDocument.OpenReader(
            document.ToBytes(),
            new ExcelReaderOptions { InferSchema = true });

        Assert.True(reader.Read());
        Assert.Equal(typeof(DateTime), reader.GetFieldType(0));
        Assert.Equal(typeof(DateTime), reader.GetFieldType(1));
        Assert.Equal(new DateOnly(2026, 8, 6), reader.GetFieldValue<DateOnly>(0));
        Assert.Equal(new TimeOnly(14, 35, 12), reader.GetFieldValue<TimeOnly>(1));
    }

    [Fact]
    public void OpenDataReader_DateOnlyGetterRedactsSourceValuesWhenRequested() {
        const string sourceValue = "customer-secret-date";
        using var document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Date");
        sheet.Cell(2, 1).Value(sourceValue);

        using DbDataReader reader = ExcelDocument.OpenReader(
            document.ToBytes(),
            new ExcelReaderOptions {
                InferSchema = false,
                MappingErrorValuePolicy = DataMappingErrorValuePolicy.Redact
            });

        Assert.True(reader.Read());
        DataMappingException exception = Assert.Throws<DataMappingException>(() =>
            reader.GetFieldValue<DateOnly>(0));

        Assert.DoesNotContain(sourceValue, exception.ToString(), StringComparison.Ordinal);
    }
#endif

    [Fact]
    public void OpenDataReader_RejectsCaseInsensitiveDuplicateOpenXmlWorksheetNames() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.DuplicateOpenXmlWorksheetName.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Data").Cell(1, 1).Value("First");
                document.AddSheet("Other").Cell(1, 1).Value("Second");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Sheet[] sheets = package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().ToArray();
                sheets[1].Name = "DATA";
                package.WorkbookPart.Workbook.Save();
            }

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("duplicate worksheet name", exception.Message, StringComparison.OrdinalIgnoreCase);
            using var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Assert.True(exclusive.CanWrite);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_SupportsLegacyXlsThroughTheSameEntryPoint() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.DataReader.{Guid.NewGuid():N}.xls");
        try {
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Legacy");
                sheet.Cell(1, 1).Value("Id");
                sheet.Cell(1, 2).Value("Name");
                sheet.Cell(2, 1).Value(7);
                sheet.Cell(2, 2).Value("Ada");
                document.Save();
            }

            using (DbDataReader reader = ExcelDocument.OpenReader(path)) {
                Assert.Equal("Id", reader.GetName(0));
                Assert.Equal("Name", reader.GetName(1));
                Assert.True(reader.Read());
                Assert.Equal(7, reader.GetInt32(0));
                Assert.Equal("Ada", reader.GetString(1));
                Assert.False(reader.Read());
            }

            byte[] bytes = File.ReadAllBytes(path);
            using var stream = new MemoryStream(bytes, writable: false);
            using DbDataReader streamReader = ExcelDocument.OpenReader(stream);
            Assert.True(streamReader.Read());
            Assert.Equal(7, streamReader.GetInt32(0));
            Assert.Equal("Ada", streamReader.GetString(1));
            Assert.True(stream.CanRead);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_LegacyImportUsesTheConfiguredInputLimit() {
        var options = new ExcelReaderOptions {
            MaxInputBytes = 128L * 1024L * 1024L
        };

        OfficeIMO.Excel.LegacyXls.LegacyXlsImportOptions importOptions =
            ExcelWorkbookDataReader.CreateLegacyImportOptions(options);

        Assert.Equal(128 * 1024 * 1024, importOptions.MaxInputBytes);
    }

    [Fact]
    public void OpenDataReader_ReadsSeekableWorkbookStreamFromCurrentPositionAndRestoresIt() {
        byte[] workbook = File.ReadAllBytes(GetDataReaderXlsbFixture("basic-values-formula.xlsb"));
        byte[] prefix = Encoding.UTF8.GetBytes("already-consumed-envelope");
        using var stream = new MemoryStream(prefix.Length + workbook.Length);
        stream.Write(prefix, 0, prefix.Length);
        stream.Write(workbook, 0, workbook.Length);
        stream.Position = prefix.Length;

        using DbDataReader reader = ExcelDocument.OpenReader(stream);

        Assert.Equal(prefix.Length, stream.Position);
        Assert.True(reader.Read());
        Assert.Equal("Alpha", reader.GetString(0));
        Assert.Equal(42, reader.GetInt32(1));
    }

    [Fact]
    public void OpenDataReader_RejectsUnknownPathExtensionsInsteadOfGuessing() {
        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader("workbook.unknown"); _ = reader.FieldCount; });

        Assert.Contains(".xlsx", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(".xlsb", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(".xls", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void OpenDataReader_SelectsOneWorksheetByName() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.DataReaderSheet.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Ignore").Cell(1, 1).Value("Ignored");
                var selected = document.AddSheet("Data");
                selected.Cell(1, 1).Value("Value");
                selected.Cell(2, 1).Value("Selected");
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { SheetName = "data" });
            Assert.True(reader.Read());
            Assert.Equal("Selected", reader.GetString(0));
            Assert.False(reader.NextResult());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_StreamsXlsbValuesAndCachedFormulas() {
        using DbDataReader reader = ExcelDocument.OpenReader(GetDataReaderXlsbFixture("basic-values-formula.xlsb"));

        Assert.Equal("Name", reader.GetName(0));
        Assert.Equal("Amount", reader.GetName(1));
        Assert.True(reader.Read());
        Assert.Equal("Alpha", reader.GetString(0));
        Assert.Equal(42, reader.GetInt32(1));
        Assert.True(reader.Read());
        Assert.Equal(50, reader.GetInt32(1));
        Assert.False(reader.Read());
    }

    [Fact]
    public void OpenDataReader_XlsbRejectsFormulaTokensWhenCachedResultsAreDisabled() {
        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                GetDataReaderXlsbFixture("basic-values-formula.xlsb"),
                new ExcelReaderOptions { UseCachedFormulaResult = false }); _ = reader.FieldCount; });
        Assert.Contains("formula-token", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void OpenDataReader_XlsxRejectsUnexpandedSharedFormulaFollowersInFormulaTextMode() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SharedFormulaDataReader.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Formula("B2+1");
                sheet.Cell(3, 1).Formula("B3+1");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Cell master = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                Cell follower = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A3");
                master.CellFormula = new CellFormula("B2+1") {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 7U,
                    Reference = "A2:A3"
                };
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 7U
                };
                worksheet.Save();
            }

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                    path,
                    new ExcelReaderOptions { UseCachedFormulaResult = false }); _ = reader.FieldCount; });

            Assert.Contains("shared-formula follower", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_DefersFormulaValidationUntilTheWorksheetIsOpened() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.DeferredFormulaValidation.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet first = document.AddSheet("First");
                first.Cell(1, 1).Value("Value");
                first.Cell(2, 1).Value("Ready");
                ExcelSheet second = document.AddSheet("Second");
                second.Cell(1, 1).Value("Value");
                second.Cell(2, 1).Formula("B2+1");
                second.Cell(3, 1).Formula("B3+1");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet secondSheet = workbookPart.Workbook.Sheets!
                    .Elements<Sheet>()
                    .Single(sheet => sheet.Name?.Value == "Second");
                Worksheet worksheet = ((WorksheetPart)workbookPart.GetPartById(secondSheet.Id!))
                    .Worksheet;
                Cell master = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                Cell follower = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A3");
                master.CellFormula = new CellFormula("B2+1") {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 9U,
                    Reference = "A2:A3"
                };
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 9U
                };
                worksheet.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { UseCachedFormulaResult = false });
            Assert.True(reader.Read());
            Assert.Equal("Ready", reader.GetString(0));

            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => reader.NextResult());
            Assert.Contains("shared-formula follower", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
            Assert.True(reader.IsClosed);
            using var exclusive = new FileStream(
                path,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None);
            Assert.True(exclusive.CanWrite);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_IgnoresExtensionDescendantsWhenCheckingFormulaCache() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.FormulaExtension.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Formula("B2+1");
                sheet.Cell(3, 1).Formula("B3+1");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Cell master = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                Cell follower = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A3");
                master.CellFormula = new CellFormula("B2+1") {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 11U,
                    Reference = "A2:A3"
                };
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 11U
                };
                follower.CellValue = null;
                var extension = new OpenXmlUnknownElement(
                    "x",
                    "extension",
                    "urn:officeimo:formula-test");
                extension.AppendChild(new OpenXmlUnknownElement(
                    "x",
                    "v",
                    "urn:officeimo:formula-test"));
                follower.AppendChild(extension);
                worksheet.Save();
            }

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("shared-formula follower", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_ValidatesSharedFormulaFollowersInStrictWorksheetNamespace() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.StrictSharedFormula.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Formula("B2+1");
                sheet.Cell(3, 1).Formula("B3+1");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Cell master = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                Cell follower = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A3");
                master.CellFormula = new CellFormula("B2+1") {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 12U,
                    Reference = "A2:A3"
                };
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 12U
                };
                follower.CellValue = null;
                worksheet.Save();
            }
            ReplaceFirstWorksheetNamespace(
                path,
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                "http://purl.oclc.org/ooxml/spreadsheetml/main");

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("shared-formula follower", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsxRejectsUnexpandedSharedFormulaFollowerWithoutCachedValue() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SharedFormulaMissingCache.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Formula("B2+1");
                sheet.Cell(3, 1).Formula("B3+1");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Cell master = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                Cell follower = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A3");
                master.CellFormula = new CellFormula("B2+1") {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 8U,
                    Reference = "A2:A3"
                };
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 8U
                };
                follower.CellValue = null;
                worksheet.Save();
            }

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("shared-formula follower", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsxAcceptsSharedFormulaFollowerWithCachedValue() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SharedFormulaCached.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Shared");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Formula("B2+1");
                sheet.Cell(3, 1).Formula("B3+1");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Cell master = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                Cell follower = worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A3");
                master.CellFormula = new CellFormula("B2+1") {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 10U,
                    Reference = "A2:A3"
                };
                master.CellValue = new CellValue(2);
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 10U
                };
                follower.CellValue = new CellValue(3);
                worksheet.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.True(reader.Read());
            Assert.Equal(2, reader.GetInt32(0));
            Assert.True(reader.Read());
            Assert.Equal(3, reader.GetInt32(0));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_MissingWorksheetReleasesTheFile() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.MissingSheet.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Data").Cell(1, 1).Value("Value");
                document.Save();
            }

            Assert.Throws<KeyNotFoundException>(() =>
{ using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { SheetName = "Missing" }); _ = reader.FieldCount; });

            using var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Assert.True(exclusive.CanWrite);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("A1:Z1000")]
    [InlineData("A1:A2")]
    public void OpenDataReader_XlsxDiscoversActualBoundsWhenDeclaredDimensionIsStale(
        string declaredDimension) {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Dimension.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Id");
                sheet.Cell(1, 2).Value("Name");
                sheet.Cell(2, 1).Value(1);
                sheet.Cell(2, 2).Value("Ada");
                sheet.Cell(3, 1).Value(2);
                sheet.Cell(3, 2).Value("Grace");
                document.Save();
            }

            ReplaceWorksheetDimension(path, declaredDimension);

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.Equal(2, reader.FieldCount);
            Assert.Equal("Id", reader.GetName(0));
            Assert.Equal("Name", reader.GetName(1));
            Assert.True(reader.Read());
            Assert.Equal(1, reader.GetInt32(0));
            Assert.Equal("Ada", reader.GetString(1));
            Assert.True(reader.Read());
            Assert.Equal(2, reader.GetInt32(0));
            Assert.Equal("Grace", reader.GetString(1));
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbDiscoversActualColumnsWhenDeclaredDimensionIsStale() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Dimension.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            ReplaceXlsbWorksheetLastColumn(path, 0);

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.Equal(2, reader.FieldCount);
            Assert.Equal("Name", reader.GetName(0));
            Assert.Equal("Amount", reader.GetName(1));
            Assert.True(reader.Read());
            Assert.Equal("Alpha", reader.GetString(0));
            Assert.Equal(42, reader.GetInt32(1));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_HeaderlessXlsbDiscoversColumnsBeyondDeclaredDimension() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.HeaderlessDimension.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            ReplaceXlsbWorksheetLastColumn(path, 0);

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { HasHeaderRow = false });

            Assert.Equal(2, reader.FieldCount);
            Assert.True(reader.Read());
            Assert.Equal("Name", reader.GetString(0));
            Assert.Equal("Amount", reader.GetString(1));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsxUsesConfiguredCultureAndParsesGuidText() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Culture.{Guid.NewGuid():N}.xlsx");
        Guid identifier = Guid.NewGuid();
        try {
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(1, 2).Value("Identifier");
                sheet.Cell(2, 1).Value("1,5");
                sheet.Cell(2, 2).Value(identifier.ToString("D"));
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { Culture = CultureInfo.GetCultureInfo("de-DE") });
            Assert.True(reader.Read());
            Assert.Equal(1.5m, reader.GetDecimal(0));
            Assert.Equal(identifier, reader.GetGuid(1));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbMissingWorksheetReleasesTheFile() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.MissingSheet.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            Assert.Throws<KeyNotFoundException>(() =>
{ using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { SheetName = "Missing" }); _ = reader.FieldCount; });

            using var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            Assert.True(exclusive.CanWrite);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbHasRowsRemainsStableAfterLastRow() {
        using DbDataReader reader = ExcelDocument.OpenReader(
            GetDataReaderXlsbFixture("basic-values-formula.xlsb"));

        Assert.True(reader.HasRows);
        while (reader.Read()) {
        }

        Assert.True(reader.HasRows);
    }

    [Fact]
    public void OpenDataReader_XlsxHasRowsRemainsStableAfterLastRow() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.HasRows.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("One");
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.True(reader.HasRows);
            while (reader.Read()) {
            }

            Assert.True(reader.HasRows);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbEnforcesSharedStringLimits() {
        string path = GetDataReaderXlsbFixture("basic-values-formula.xlsb");

        Assert.Equal("MaxSharedStrings", Assert.Throws<OfficeLimitExceededException>(() =>
{ using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { MaxSharedStringItems = 1 }); _ = reader.FieldCount; }).LimitName);
        Assert.Equal("MaxSharedStringItemCharacters", Assert.Throws<OfficeLimitExceededException>(() =>
{ using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { MaxSharedStringItemCharacters = 3 }); _ = reader.FieldCount; }).LimitName);
        Assert.Equal("MaxSharedStringCharacters", Assert.Throws<OfficeLimitExceededException>(() =>
{ using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { MaxSharedStringCharacters = 5 }); _ = reader.FieldCount; }).LimitName);
    }

    [Fact]
    public void OpenDataReader_ProjectedXlsbEnforcesSharedStringCharacterLimitsDuringImport() {
        string path = GetDataReaderXlsbFixture("basic-values-formula.xlsb");

        Assert.Equal("MaxSharedStringItemCharacters", Assert.Throws<OfficeLimitExceededException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions {
                    A1Range = "A1:B5",
                    MaxSharedStringItemCharacters = 3
                }); _ = reader.FieldCount; }).LimitName);
        Assert.Equal("MaxSharedStringCharacters", Assert.Throws<OfficeLimitExceededException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions {
                    A1Range = "A1:B5",
                    MaxSharedStringCharacters = 5
                }); _ = reader.FieldCount; }).LimitName);
    }

    [Fact]
    public void OpenDataReader_PreCancelledLegacyXlsStopsBeforeLoading() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                "not-opened.xls",
                new ExcelReaderOptions { CancellationToken = cancellation.Token }); _ = reader.FieldCount; });
    }

    [Fact]
    public void CreateDataReader_PreCancelledOpenDocumentDoesNotMaterializeDeferredRows() {
        using var document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.WriteData(new[] { new { Name = "North", Score = 10 } }, ("Name", row => row.Name), ("Score", row => row.Score));
        Assert.True(document.HasDeferredDirectDataSetImport);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            document.CreateDataReader(
                new ExcelReaderOptions { CancellationToken = cancellation.Token }));
        Assert.True(document.HasDeferredDirectDataSetImport);
    }

    [Fact]
    public void CreateDataReader_ObservesCancellationDuringDeferredDataSetMaterialization() {
        var dataSet = new System.Data.DataSet("Export");
        var table = new System.Data.DataTable("Data");
        for (int columnIndex = 0; columnIndex < 8; columnIndex++) {
            table.Columns.Add("Column" + columnIndex.ToString(CultureInfo.InvariantCulture), typeof(int));
        }

        var values = new object[8];
        for (int rowIndex = 0; rowIndex < 50_000; rowIndex++) {
            for (int columnIndex = 0; columnIndex < values.Length; columnIndex++) {
                values[columnIndex] = rowIndex + columnIndex;
            }

            table.Rows.Add(values);
        }

        dataSet.Tables.Add(table);
        // On a busy machine the work can finish before the other thread cancels it; a fresh workbook then tries again.
        for (int attempt = 1; attempt <= 20; attempt++) {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.InsertDataSet(dataSet, createTables: false);
            Assert.True(document.HasDeferredDirectDataSetImport);
            if (!TryCancelDuring(() => document.IsMaterializingDeferredDataSetImport,
                    token => document.CreateDataReader(new ExcelReaderOptions { CancellationToken = token }).Dispose())) continue;

            using DbDataReader reader = document.CreateDataReader();
            int rowCount = 0;
            while (reader.Read()) {
                Assert.Equal(rowCount, reader.GetInt32(0));
                Assert.Equal(rowCount + 7, reader.GetInt32(7));
                rowCount++;
            }

            Assert.Equal(50_000, rowCount);
            Assert.False(document.HasDeferredDirectDataSetImport);
            return;
        }
        Assert.Fail("Materialization finished before it could be cancelled in every attempt.");
    }

    [Fact]
    public void PendingDirectCellValueMaterializationCanResumeAfterCancellation() {
        // On a busy machine the work can finish before the other thread cancels it; a fresh workbook then tries again.
        for (int attempt = 1; attempt <= 20; attempt++) {
            using var document = ExcelDocument.Create(new MemoryStream());
            // The cell buffer serves the model, which a new workbook opens on first use.
            document.OpenDeferredPackage("cell buffer test");
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= 50_000; row++) {
                sheet.Cell(row, 1).Value(row);
            }
            Assert.True(document.HasPendingDirectCellValues);
            if (!TryCancelDuring(() => sheet.IsMaterializingPendingDirectCellValues, sheet.MaterializePendingDirectCellValues)) continue;

            Assert.True(document.HasPendingDirectCellValues);

            sheet.MaterializePendingDirectCellValues();

            Assert.False(document.HasPendingDirectCellValues);
            Assert.True(sheet.TryGetCellText(1, 1, out string first));
            Assert.Equal("1", first);
            Assert.True(sheet.TryGetCellText(50_000, 1, out string last));
            Assert.Equal("50000", last);
            return;
        }
        Assert.Fail("Materialization finished before it could be cancelled in every attempt.");
    }

    private static bool TryCancelDuring(Func<bool> isRunning, Action<CancellationToken> work) {
        using var cancellation = new CancellationTokenSource();
        using var ready = new ManualResetEventSlim();
        bool finished = false;
        var cancelThread = new Thread(() => {
            ready.Set();
            SpinWait.SpinUntil(() => isRunning() || Volatile.Read(ref finished));
            cancellation.Cancel();
        });
        cancelThread.Start();
        ready.Wait();
        try {
            work(cancellation.Token);
            return false;
        } catch (OperationCanceledException) {
            return true;
        } finally {
            Volatile.Write(ref finished, true);
            cancelThread.Join();
        }
    }

    [Fact]
    public void OpenDataReader_PreCancelledLargeSeekableStreamStopsBeforeSizingItsSnapshot() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        using var stream = new LargeLengthSeekableStream((long)int.MaxValue + 1);

        Assert.Throws<OperationCanceledException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                stream,
                new ExcelReaderOptions {
                    CancellationToken = cancellation.Token,
                    MaxInputBytes = long.MaxValue
                }); _ = reader.FieldCount; });
        Assert.False(stream.ReadAttempted);
    }

    [Fact]
    public void OpenDataReader_XlsbObservesCancellationDuringTraversal() {
        using var cancellation = new CancellationTokenSource();
        using DbDataReader reader = ExcelDocument.OpenReader(
            GetDataReaderXlsbFixture("basic-values-formula.xlsb"),
            new ExcelReaderOptions { CancellationToken = cancellation.Token });

        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => reader.Read());
    }

    [Fact]
    public void Load_XlsbImportObservesConfiguredCancellation() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => ExcelDocument.Load(
            GetDataReaderXlsbFixture("basic-values-formula.xlsb"),
            new ExcelLoadOptions {
                AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly,
            }, cancellation.Token));
    }

    [Fact]
    public void OpenDataReader_LegacyXlsObservesCancellationWhileBufferingInput() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Cancel.{Guid.NewGuid():N}.xls");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                for (int row = 2; row <= 2000; row++) {
                    sheet.Cell(row, 1).Value("Value " + row.ToString(CultureInfo.InvariantCulture));
                }
                document.Save();
            }

            using var cancellation = new CancellationTokenSource();
            using var stream = new CancelingReadStream(File.ReadAllBytes(path), cancellation, 1024);
            Assert.Throws<OperationCanceledException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                    stream,
                    new ExcelReaderOptions { CancellationToken = cancellation.Token }); _ = reader.FieldCount; });
            Assert.True(stream.CanRead);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsxInfersSchemaIndependentlyOfDataTableInference() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Schema.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value(42);
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions {
                    InferSchema = true,
                    InferDataTableColumnTypes = false
                });

            Assert.Equal(typeof(double), reader.GetFieldType(0));
            Assert.True(reader.Read());
            Assert.Equal(42, reader.GetInt32(0));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_EmptyHeaderlessXlsxHasNoRows() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Empty.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Empty");
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { HasHeaderRow = false });

            Assert.Equal(0, reader.FieldCount);
            Assert.False(reader.HasRows);
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbHonorsTheCellValueConverter() {
        using DbDataReader reader = ExcelDocument.OpenReader(
            GetDataReaderXlsbFixture("basic-values-formula.xlsb"),
            new ExcelReaderOptions {
                CellValueConverter = context =>
                    context.RawText == "42"
                        ? new ExcelCellValue("converted")
                        : ExcelCellValue.NotHandled
            });

        Assert.True(reader.Read());
        Assert.Equal("converted", reader.GetString(1));
        Assert.Equal(typeof(object), reader.GetFieldType(1));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OpenDataReader_XlsbRejectsFormulaWithoutMandatoryPayloadTail(bool useConverter) {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.TruncatedFormula.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            TruncateFirstXlsbNumericFormulaTail(path);

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                    path,
                    new ExcelReaderOptions {
                        CellValueConverter = useConverter
                            ? static _ => ExcelCellValue.NotHandled
                            : null
                    }); _ = reader.FieldCount; });
            Assert.Contains("formula record", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("token-byte count", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsxInfersSchemaWithinSmallChunkLimit() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SmallChunkSchema.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value(42);
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions {
                    InferSchema = true,
                    MaxDataReaderChunkRows = 1
                });

            Assert.Equal(typeof(double), reader.GetFieldType(0));
            Assert.True(reader.Read());
            Assert.Equal(42, reader.GetInt32(0));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbRejectsMissingCellStyleDuringDiscovery() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidStyle.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            ReplaceFirstXlsbDataCellStyleIndex(path, 0x00FFFFFEU);

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("missing cell format", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(47)]
    [InlineData(618)]
    public void OpenDataReader_XlsbRejectsTruncatedStylesPart(int truncateAfterRecordType) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.TruncatedStyles.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            TruncateXlsbStylesAfterRecord(path, truncateAfterRecordType);

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("styles part", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("boundary", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbRejectsMismatchedCellFormatCount() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidStyleCount.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            IncrementXlsbStyleCollectionDeclaredCount(path, 617);

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("cell-format collection", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("declares", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("contains", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ReadUsedRangeAsDataReaderObservesPreCancelledDiscovery() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.CancelDiscovery.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("One");
                document.Save();
            }

            using ExcelDocumentReader owner = ExcelDocumentReader.Open(
                path,
                new ExcelReaderOptions());
            ExcelSheetReader sheetReader = owner.GetSheet("Data");
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();

            Assert.Throws<OperationCanceledException>(() =>
                sheetReader.ReadUsedRangeAsDataReader(
                    ct: cancellation.Token));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsxObservesCancellationWhileBufferingInput() {
        string path = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Excel.Cancel.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                for (int row = 2; row <= 2000; row++) {
                    sheet.Cell(row, 1).Value("Value " + row.ToString(CultureInfo.InvariantCulture));
                }
                document.Save();
            }

            using var cancellation = new CancellationTokenSource();
            using var stream = new CancelingReadStream(File.ReadAllBytes(path), cancellation, 1024);
            Assert.Throws<OperationCanceledException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                    stream,
                    new ExcelReaderOptions { CancellationToken = cancellation.Token }); _ = reader.FieldCount; });
            Assert.True(stream.CanRead);
        } finally {
            File.Delete(path);
        }
    }

    private static string GetDataReaderXlsbFixture(string name) =>
        Path.Combine(
            AppContext.BaseDirectory,
            "Documents",
            "XlsbCorpus",
            "excel-generated",
            name);

    private static void ReplaceWorksheetDimension(string path, string declaredDimension) {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry("xl/worksheets/sheet1.xml")
            ?? throw new InvalidDataException("The generated workbook has no first worksheet part.");
        string xml;
        using (var reader = new StreamReader(originalEntry.Open(), Encoding.UTF8, detectEncodingFromByteOrderMarks: true)) {
            xml = reader.ReadToEnd();
        }

        int dimensionStart = xml.IndexOf("<dimension ref=\"", StringComparison.Ordinal);
        Assert.True(dimensionStart >= 0);
        int valueStart = dimensionStart + "<dimension ref=\"".Length;
        int valueEnd = xml.IndexOf('"', valueStart);
        Assert.True(valueEnd > valueStart);
        xml = xml.Substring(0, valueStart) + declaredDimension + xml.Substring(valueEnd);

        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            "xl/worksheets/sheet1.xml",
            CompressionLevel.Optimal);
        using var writer = new StreamWriter(
            replacement.Open(),
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(xml);
    }

    private static void ReplaceFirstWorksheetNamespace(
        string path,
        string sourceNamespace,
        string targetNamespace) {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry("xl/worksheets/sheet1.xml")
            ?? throw new InvalidDataException("The generated workbook has no first worksheet part.");
        string xml;
        using (var reader = new StreamReader(
            originalEntry.Open(),
            Encoding.UTF8,
            detectEncodingFromByteOrderMarks: true)) {
            xml = reader.ReadToEnd();
        }

        Assert.Contains(sourceNamespace, xml, StringComparison.Ordinal);
        xml = xml.Replace(sourceNamespace, targetNamespace);

        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            "xl/worksheets/sheet1.xml",
            CompressionLevel.Optimal);
        using var writer = new StreamWriter(
            replacement.Open(),
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(xml);
    }

    private static void ReplaceXlsbWorksheetLastColumn(string path, uint lastColumn) {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry("xl/worksheets/sheet1.bin")
            ?? throw new InvalidDataException("The XLSB fixture has no first worksheet part.");
        byte[] bytes;
        using (Stream input = originalEntry.Open()) {
            using var output = new MemoryStream();
            input.CopyTo(output);
            bytes = output.ToArray();
        }

        bool replaced = false;
        int position = 0;
        while (position < bytes.Length) {
            int firstTypeByte = bytes[position++];
            int type = firstTypeByte & 0x7F;
            if ((firstTypeByte & 0x80) != 0) {
                type |= (bytes[position++] & 0x7F) << 7;
            }

            int size = 0;
            for (int index = 0; index < 4; index++) {
                int current = bytes[position++];
                size |= (current & 0x7F) << (index * 7);
                if ((current & 0x80) == 0 || index == 3) {
                    break;
                }
            }

            if (type == 148) {
                Assert.True(size >= 16);
                WriteUInt32LittleEndian(bytes, position + 12, lastColumn);
                replaced = true;
                break;
            }

            position = checked(position + size);
        }

        Assert.True(replaced);
        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            "xl/worksheets/sheet1.bin",
            CompressionLevel.Optimal);
        using Stream destination = replacement.Open();
        destination.Write(bytes, 0, bytes.Length);
    }

    private static void TruncateFirstXlsbNumericFormulaTail(string path) {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry("xl/worksheets/sheet1.bin")
            ?? throw new InvalidDataException("The XLSB fixture has no first worksheet part.");
        byte[] bytes;
        using (Stream input = originalEntry.Open()) {
            using var output = new MemoryStream();
            input.CopyTo(output);
            bytes = output.ToArray();
        }

        const int brtFmlaNum = 9;
        const int cachedPayloadBytes = sizeof(int) + sizeof(uint) + sizeof(double);
        byte[]? truncated = null;
        int position = 0;
        while (position < bytes.Length) {
            int firstTypeByte = bytes[position++];
            int type = firstTypeByte & 0x7F;
            if ((firstTypeByte & 0x80) != 0) {
                type |= (bytes[position++] & 0x7F) << 7;
            }

            int sizeHeaderStart = position;
            int size = 0;
            int sizeHeaderLength = 0;
            for (int index = 0; index < 4; index++) {
                int current = bytes[position++];
                sizeHeaderLength++;
                size |= (current & 0x7F) << (index * 7);
                if ((current & 0x80) == 0) {
                    break;
                }
            }

            if (type == brtFmlaNum) {
                Assert.True(size > cachedPayloadBytes);
                Assert.Equal(1, sizeHeaderLength);
                int bytesToRemove = size - cachedPayloadBytes;
                truncated = new byte[bytes.Length - bytesToRemove];
                Buffer.BlockCopy(bytes, 0, truncated, 0, position + cachedPayloadBytes);
                truncated[sizeHeaderStart] = cachedPayloadBytes;
                Buffer.BlockCopy(
                    bytes,
                    position + size,
                    truncated,
                    position + cachedPayloadBytes,
                    bytes.Length - position - size);
                break;
            }

            position = checked(position + size);
        }

        Assert.NotNull(truncated);
        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            "xl/worksheets/sheet1.bin",
            CompressionLevel.Optimal);
        using Stream destination = replacement.Open();
        destination.Write(truncated, 0, truncated.Length);
    }

    private static void ReplaceFirstXlsbDataCellStyleIndex(
        string path,
        uint styleIndex,
        string entryName = "xl/worksheets/sheet1.bin") {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry(entryName)
            ?? throw new InvalidDataException($"The XLSB fixture has no '{entryName}' worksheet part.");
        byte[] bytes;
        using (Stream input = originalEntry.Open()) {
            using var output = new MemoryStream();
            input.CopyTo(output);
            bytes = output.ToArray();
        }

        bool replaced = false;
        int rowCount = 0;
        int position = 0;
        while (position < bytes.Length) {
            int firstTypeByte = bytes[position++];
            int type = firstTypeByte & 0x7F;
            if ((firstTypeByte & 0x80) != 0) {
                type |= (bytes[position++] & 0x7F) << 7;
            }

            int size = 0;
            for (int index = 0; index < 4; index++) {
                int current = bytes[position++];
                size |= (current & 0x7F) << (index * 7);
                if ((current & 0x80) == 0 || index == 3) {
                    break;
                }
            }

            if (type == 0) {
                rowCount++;
            } else if (rowCount >= 2
                && (type is >= 1 and <= 11 || type == 62)) {
                Assert.True(size >= sizeof(int) + sizeof(uint));
                WriteUInt32LittleEndian(bytes, position + sizeof(int), styleIndex);
                replaced = true;
                break;
            }

            position = checked(position + size);
        }

        Assert.True(replaced);
        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            entryName,
            CompressionLevel.Optimal);
        using Stream destination = replacement.Open();
        destination.Write(bytes, 0, bytes.Length);
    }

    private static void TruncateXlsbStylesAfterRecord(string path, int recordType) {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry("xl/styles.bin")
            ?? throw new InvalidDataException("The XLSB fixture has no styles part.");
        byte[] bytes;
        using (Stream input = originalEntry.Open()) {
            using var output = new MemoryStream();
            input.CopyTo(output);
            bytes = output.ToArray();
        }

        int truncatedLength = -1;
        int position = 0;
        while (position < bytes.Length) {
            int firstTypeByte = bytes[position++];
            int type = firstTypeByte & 0x7F;
            if ((firstTypeByte & 0x80) != 0) {
                type |= (bytes[position++] & 0x7F) << 7;
            }

            int size = 0;
            for (int index = 0; index < 4; index++) {
                int current = bytes[position++];
                size |= (current & 0x7F) << (index * 7);
                if ((current & 0x80) == 0 || index == 3) {
                    break;
                }
            }

            position = checked(position + size);
            if (type == recordType) {
                truncatedLength = position;
            }
        }

        Assert.InRange(truncatedLength, 1, bytes.Length - 1);
        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            "xl/styles.bin",
            CompressionLevel.Optimal);
        using Stream destination = replacement.Open();
        destination.Write(bytes, 0, truncatedLength);
    }

    private static void IncrementXlsbStyleCollectionDeclaredCount(string path, int recordType) {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry originalEntry = archive.GetEntry("xl/styles.bin")
            ?? throw new InvalidDataException("The XLSB fixture has no styles part.");
        byte[] bytes;
        using (Stream input = originalEntry.Open()) {
            using var output = new MemoryStream();
            input.CopyTo(output);
            bytes = output.ToArray();
        }

        bool replaced = false;
        int position = 0;
        while (position < bytes.Length) {
            int firstTypeByte = bytes[position++];
            int type = firstTypeByte & 0x7F;
            if ((firstTypeByte & 0x80) != 0) {
                type |= (bytes[position++] & 0x7F) << 7;
            }

            int size = 0;
            for (int index = 0; index < 4; index++) {
                int current = bytes[position++];
                size |= (current & 0x7F) << (index * 7);
                if ((current & 0x80) == 0 || index == 3) {
                    break;
                }
            }

            if (type == recordType) {
                Assert.Equal(sizeof(uint), size);
                uint declared = (uint)(
                    bytes[position]
                    | bytes[position + 1] << 8
                    | bytes[position + 2] << 16
                    | bytes[position + 3] << 24);
                WriteUInt32LittleEndian(bytes, position, checked(declared + 1U));
                replaced = true;
                break;
            }

            position = checked(position + size);
        }

        Assert.True(replaced);
        originalEntry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(
            "xl/styles.bin",
            CompressionLevel.Optimal);
        using Stream destination = replacement.Open();
        destination.Write(bytes, 0, bytes.Length);
    }

    private static void WriteUInt32LittleEndian(byte[] bytes, int offset, uint value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    private sealed class CancelingReadStream : MemoryStream {
        private readonly CancellationTokenSource _cancellation;
        private readonly int _maximumReadSize;

        internal CancelingReadStream(
            byte[] bytes,
            CancellationTokenSource cancellation,
            int maximumReadSize)
            : base(bytes, writable: false) {
            _cancellation = cancellation;
            _maximumReadSize = maximumReadSize;
        }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, Math.Min(count, _maximumReadSize));
            if (read > 0) {
                _cancellation.Cancel();
            }
            return read;
        }
    }

    private sealed class LargeLengthSeekableStream : Stream {
        private readonly long _length;
        private long _position;

        internal LargeLengthSeekableStream(long length) {
            _length = length;
        }

        internal bool ReadAttempted { get; private set; }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position {
            get => _position;
            set => _position = value;
        }

        public override void Flush() {
        }

        public override int Read(byte[] buffer, int offset, int count) {
            ReadAttempted = true;
            throw new InvalidOperationException("The cancelled stream must not be read.");
        }

        public override long Seek(long offset, SeekOrigin origin) {
            _position = origin switch {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => checked(_position + offset),
                SeekOrigin.End => checked(_length + offset),
                _ => throw new ArgumentOutOfRangeException(nameof(origin))
            };
            return _position;
        }

        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
