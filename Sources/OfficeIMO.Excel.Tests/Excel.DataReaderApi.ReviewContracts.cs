using System.Data.Common;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.Xlsb.Biff12;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Fact]
    public void OpenDataReader_XlsxKeepsTheOpenedFileSnapshotAfterPathReplacement() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.OpenedSnapshot.{Guid.NewGuid():N}.xlsx");
        string replacementPath = path + ".replacement";
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Original");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Original snapshot");
                document.Save();
            }
            using (var document = ExcelDocument.Create(replacementPath)) {
                ExcelSheet sheet = document.AddSheet("Replacement");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Replacement snapshot");
                document.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            File.Delete(path);
            File.Move(replacementPath, path);

            Assert.Equal(
                "Original",
                Assert.IsType<ExcelWorkbookDataReader>(reader).CurrentSheetName);
            Assert.True(reader.Read());
            Assert.Equal("Original snapshot", reader.GetString(0));
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
            File.Delete(replacementPath);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsMalformedWorksheetXmlAfterSheetData() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.MalformedWorksheetTail.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Ready");
                document.Save();
            }

            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            int worksheetEnd = worksheetXml.LastIndexOf("</", StringComparison.Ordinal);
            Assert.True(worksheetEnd >= 0);
            worksheetXml = worksheetXml.Insert(worksheetEnd, "<broken>");
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(worksheetXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsNestedMarkupInSharedStringValue() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.NestedSharedStringValue.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Ready");
                document.Save();
            }

            const string entryName = "xl/worksheets/sheet1.xml";
            XDocument worksheet = XDocument.Parse(
                Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName)));
            XNamespace spreadsheet = worksheet.Root!.Name.Namespace;
            XElement cell = Assert.Single(
                worksheet.Descendants(spreadsheet + "c"),
                element => string.Equals(
                    (string?)element.Attribute("r"),
                    "A2",
                    StringComparison.Ordinal));
            XElement value = Assert.IsType<XElement>(cell.Element(spreadsheet + "v"));
            value.Add(new XElement(spreadsheet + "ext"));
            PackageEntries.Replace(
                path,
                entryName,
                Encoding.UTF8.GetBytes(worksheet.ToString(SaveOptions.DisableFormatting)));

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
            Assert.Contains("only text", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("A&amp;B", "A&B")]
    [InlineData("Łódź 東京 😀", "Łódź 東京 😀")]
    [InlineData("A&#xD;B", "A\rB")]
    public void OpenDataReader_PreservesSmallSharedStringsAndXmlFallback(string encoded, string expected) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SmallSharedStrings.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Plain");
                sheet.Cell(3, 1).Value("Trailing ");
                document.Save();
            }

            const string root = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"3\" uniqueCount=\"3\">";
            const string suffix = "<si><t xml:space=\"preserve\">Trailing </t></si></sst>";
            const string entryName = "xl/sharedStrings.xml";
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(
                root + "<si><t>Value</t></si><si><t>Plain</t></si>" + suffix));

            using (DbDataReader reader = ExcelDocument.OpenReader(path)) {
                Assert.True(reader.Read());
                Assert.Equal("Plain", reader.GetString(0));
                Assert.True(reader.Read());
                Assert.Equal("Trailing ", reader.GetString(0));
                Assert.False(reader.Read());
            }
            var error = Assert.Throws<OfficeLimitExceededException>(() => { using var reader = ExcelDocument.OpenReader(
                path, new ExcelReaderOptions { MaxSharedStringItems = 2 }); _ = reader.FieldCount; });
            Assert.Equal("excel", error.Owner); Assert.Equal(nameof(ExcelReaderOptions.MaxSharedStringItems), error.LimitName); Assert.Equal(2, error.Limit);

            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(
                root + "<si><t>Value</t></si><si><t>" + encoded + "</t></si>" + suffix));
            using DbDataReader fallbackReader = ExcelDocument.OpenReader(path);
            Assert.True(fallbackReader.Read());
            Assert.Equal(expected, fallbackReader.GetString(0));
            Assert.True(fallbackReader.Read());
            Assert.Equal("Trailing ", fallbackReader.GetString(0));
            Assert.False(fallbackReader.Read());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_WhitespaceOnlySharedStringsMatchAcrossPartSizes() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.WhitespaceSharedStrings.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("First");
                sheet.Cell(3, 1).Value("Second");
                document.Save();
            }

            const string declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
            const string table = "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"3\" uniqueCount=\"3\">"
                + "<si><t>Value</t></si><si><t> </t></si>"
                + "<si><t xml:space=\"preserve\"> </t></si></sst>";
            const string entryName = "xl/sharedStrings.xml";

            foreach (string prefix in new[] { string.Empty, new string(' ', 9000) }) {
                PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(declaration + prefix + table));
                using DbDataReader reader = ExcelDocument.OpenReader(path);
                Assert.True(reader.Read());
                Assert.Equal(string.Empty, reader.GetString(0));
                Assert.True(reader.Read());
                Assert.Equal(" ", reader.GetString(0));
                Assert.False(reader.Read());
            }
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsForeignNamespaceSharedStringValuesOnIndexedPath() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.ForeignNamespaceValue.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Ready");
                document.Save();
            }

            const string entryName = "xl/worksheets/sheet1.xml";
            XDocument worksheet = XDocument.Parse(
                Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName)));
            XNamespace spreadsheet = worksheet.Root!.Name.Namespace;
            XNamespace extension = "urn:officeimo:foreign-value";
            XElement cell = Assert.Single(
                worksheet.Descendants(spreadsheet + "c"),
                element => string.Equals(
                    (string?)element.Attribute("r"),
                    "A2",
                    StringComparison.Ordinal));
            XElement value = Assert.IsType<XElement>(cell.Element(spreadsheet + "v"));
            value.Name = extension + "v";
            PackageEntries.Replace(
                path,
                entryName,
                Encoding.UTF8.GetBytes(worksheet.ToString(SaveOptions.DisableFormatting)));

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
            Assert.Contains("SpreadsheetML namespace", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void OpenDataReader_DecodesCharacterReferencesInSharedFormulaTypes(
        bool useCachedFormulaResult) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SharedFormulaEntity.{Guid.NewGuid():N}.xlsx");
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
                    SharedIndex = 21U,
                    Reference = "A2:A3"
                };
                follower.CellFormula = new CellFormula {
                    FormulaType = CellFormulaValues.Shared,
                    SharedIndex = 21U
                };
                follower.CellValue = null;
                worksheet.Save();
            }

            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            Assert.Contains("t=\"shared\"", worksheetXml, StringComparison.Ordinal);
            worksheetXml = worksheetXml.Replace(
                "t=\"shared\"",
                "t=\"sh&#x61;red\"");
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(worksheetXml));

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                    path,
                    new ExcelReaderOptions { UseCachedFormulaResult = useCachedFormulaResult }); _ = reader.FieldCount; });
            Assert.Contains("shared-formula follower", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void OpenDataReader_RejectsMissingOpenXmlCellStylesBeforeDelivery(
        int invalidSheetIndex) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidOpenXmlCellStyle.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                for (int index = 0; index < 2; index++) {
                    ExcelSheet sheet = document.AddSheet($"Sheet{index + 1}");
                    sheet.Cell(1, 1).Value("Value");
                    sheet.Cell(2, 1).Value($"Sheet {index + 1}");
                }
                document.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet sheet = workbookPart.Workbook.Sheets!
                    .Elements<Sheet>()
                    .ElementAt(invalidSheetIndex);
                WorksheetPart worksheetPart = Assert.IsType<WorksheetPart>(
                    workbookPart.GetPartById(sheet.Id!.Value!));
                Cell dataCell = worksheetPart.Worksheet
                    .Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                dataCell.StyleIndex = uint.MaxValue;
                worksheetPart.Worksheet.Save();
            }

            if (invalidSheetIndex == 0) {
                InvalidDataException openException = Assert.Throws<InvalidDataException>(
                    () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
                Assert.Contains(
                    "missing cell style",
                    openException.Message,
                    StringComparison.OrdinalIgnoreCase);
                return;
            }

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            InvalidDataException nextResultException = Assert.Throws<InvalidDataException>(
                () => reader.NextResult());
            Assert.Contains(
                "missing cell style",
                nextResultException.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.True(reader.IsClosed);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void CreateDataReader_RejectsMissingOpenXmlCellStylesBeforeDelivery() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidWrappedOpenXmlCellStyle.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Ready");
                document.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
                Cell dataCell = worksheetPart.Worksheet
                    .Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                dataCell.StyleIndex = uint.MaxValue;
                worksheetPart.Worksheet.Save();
            }

            using ExcelDocument loadedDocument = ExcelDocument.Load(path);
            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = loadedDocument.CreateDataReader(); _ = reader.FieldCount; });
            Assert.Contains(
                "missing cell style",
                exception.Message,
                StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void OpenDataReader_RejectsMissingOpenXmlSharedStringsBeforeDelivery(
        int invalidSheetIndex) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidOpenXmlSharedString.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                for (int index = 0; index < 2; index++) {
                    ExcelSheet sheet = document.AddSheet($"Sheet{index + 1}");
                    sheet.Cell(1, 1).Value("Value");
                    sheet.Cell(2, 1).Value($"Sheet {index + 1}");
                }
                document.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet sheet = workbookPart.Workbook.Sheets!
                    .Elements<Sheet>()
                    .ElementAt(invalidSheetIndex);
                WorksheetPart worksheetPart = Assert.IsType<WorksheetPart>(
                    workbookPart.GetPartById(sheet.Id!.Value!));
                Cell dataCell = worksheetPart.Worksheet
                    .Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                dataCell.DataType = CellValues.SharedString;
                dataCell.CellValue = new CellValue(uint.MaxValue.ToString());
                worksheetPart.Worksheet.Save();
            }

            if (invalidSheetIndex == 0) {
                InvalidDataException openException = Assert.Throws<InvalidDataException>(
                    () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
                Assert.Contains(
                    "missing shared string",
                    openException.Message,
                    StringComparison.OrdinalIgnoreCase);
                return;
            }

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            InvalidDataException nextResultException = Assert.Throws<InvalidDataException>(
                () => reader.NextResult());
            Assert.Contains(
                "missing shared string",
                nextResultException.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.True(reader.IsClosed);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbNextResultRejectsMissingSharedStringDuringDiscovery() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidSkippedSheetSharedString.{Guid.NewGuid():N}.xlsb");
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet first = document.AddSheet("First");
                first.Cell(1, 1).Value("Value");
                first.Cell(2, 1).Value("Ready");
                ExcelSheet second = document.AddSheet("Second");
                second.Cell(1, 1).Value("Value");
                second.Cell(2, 1).Value("Never delivered");
                File.WriteAllBytes(path, document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            }
            ReplaceXlsbTextCellWithSharedStringIndex(
                path,
                "xl/worksheets/sheet2.bin",
                occurrence: 2,
                uint.MaxValue);

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { InferSchema = false });
            Assert.True(reader.Read());
            Assert.Equal("Ready", reader.GetString(0));

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => reader.NextResult());

            Assert.Contains("missing shared string", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.True(reader.IsClosed);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false, "missing relationship")]
    [InlineData(true, "external relationship")]
    public void OpenDataReader_RejectsInvalidOpenXmlWorksheetRelationship(
        bool external,
        string expectedMessage) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.InvalidWorksheetRelationship.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("First").Cell(1, 1).Value("Ready");
                document.AddSheet("Second").Cell(1, 1).Value("Never delivered");
                document.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet second = workbookPart.Workbook.Sheets!.Elements<Sheet>().ElementAt(1);
                const string relationshipId = "rIdInvalidWorksheet";
                if (external) {
                    workbookPart.AddExternalRelationship(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                        new Uri("https://example.invalid/sheet2.xml"),
                        relationshipId);
                }
                second.Id = relationshipId;
                workbookPart.Workbook.Save();
            }

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains(expectedMessage, exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsSheetRelationshipToUnrelatedInternalPart() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.UnrelatedWorksheetPart.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("First").Cell(1, 1).Value("Ready");
                document.AddSheet("Second").Cell(1, 1).Value("Never delivered");
                document.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet second = workbookPart.Workbook.Sheets!.Elements<Sheet>().ElementAt(1);
                WorkbookStylesPart stylesPart = Assert.IsType<WorkbookStylesPart>(
                    workbookPart.WorkbookStylesPart);
                second.Id = workbookPart.GetIdOfPart(stylesPart);
                workbookPart.Workbook.Save();
            }

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("unsupported internal part", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_SkipsSupportedNonWorksheetSheetParts() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.NonWorksheetParts.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet data = document.AddSheet("Data");
                data.Cell(1, 1).Value("Value");
                data.Cell(2, 1).Value("Ready");
                document.Save();
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheets sheets = Assert.IsType<Sheets>(workbookPart.Workbook.Sheets);
                uint nextSheetId = sheets.Elements<Sheet>().Max(sheet => sheet.SheetId!.Value) + 1U;

                ChartsheetPart chartPart = workbookPart.AddNewPart<ChartsheetPart>();
                chartPart.Chartsheet = new Chartsheet();
                sheets.Append(new Sheet {
                    Name = "Chart",
                    SheetId = nextSheetId,
                    Id = workbookPart.GetIdOfPart(chartPart)
                });

                DialogsheetPart dialogPart = workbookPart.AddNewPart<DialogsheetPart>();
                dialogPart.DialogSheet = new DialogSheet();
                sheets.Append(new Sheet {
                    Name = "Dialog",
                    SheetId = nextSheetId + 1U,
                    Id = workbookPart.GetIdOfPart(dialogPart)
                });
                workbookPart.Workbook.Save();
            }

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.Equal(1, reader.FieldCount);
            Assert.True(reader.Read());
            Assert.Equal("Ready", reader.GetString(0));
            Assert.False(reader.NextResult());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbClassifiesCustomDateStylesAfterAllStyleCollections() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.LateNumberFormats.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("styles-dates-formulas.xlsb"), path);
        try {
            MoveXlsbCollectionAfter(
                path,
                "xl/styles.bin",
                beginRecordType: 615,
                endRecordType: 616,
                targetEndRecordType: 618);

            using DbDataReader reader = ExcelDocument.OpenReader(
                path,
                new ExcelReaderOptions { TreatDatesUsingNumberFormat = true });

            Assert.True(reader.Read());
            Assert.Equal(new DateTime(2024, 2, 29), reader.GetDateTime(0));
            Assert.Equal(new DateTime(2024, 2, 29), Assert.IsType<DateTime>(reader.GetValue(0)));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void Reader_NumericGettersDoNotMaterializeOutOfRangeDateStyles() {
        using var memory = new MemoryStream();
        using (var document = ExcelDocument.Create(
            memory,
            new ExcelCreateOptions {
                PersistenceMode = OfficeIMO.OfficeDocumentPersistenceMode.SaveOnDispose
            })) {
            ExcelSheet sheet = document.AddSheet("Data");
            string[] headers = {
                "AsByte",
                "AsDecimal",
                "AsDouble",
                "AsFloat",
                "AsInt16",
                "AsInt32",
                "AsInt64"
            };
            for (int column = 1; column <= headers.Length; column++) {
                sheet.Cell(1, column).Value(headers[column - 1]);
                sheet.Cell(2, column).Value(column == 3 ? 1E100 : 42D);
                sheet.Cell(2, column).NumberFormat("yyyy-mm-dd");
            }
        }

        using ExcelDocumentReader owner = ExcelDocumentReader.Open(
            memory.ToArray(),
            new ExcelReaderOptions {
                TreatDatesUsingNumberFormat = true,
                NumericAsDecimal = true
            });
        using var reader = owner
            .GetSheet("Data")
            .ReadUsedRangeAsDataReader(schemaSampleRows: 0);

        Assert.True(reader.Read());
        Assert.Equal((byte)42, reader.GetByte(0));
        Assert.Equal(42M, reader.GetDecimal(1));
        Assert.Equal(1E100, reader.GetDouble(2));
        Assert.Equal(42F, reader.GetFloat(3));
        Assert.Equal((short)42, reader.GetInt16(4));
        Assert.Equal(42, reader.GetInt32(5));
        Assert.Equal(42L, reader.GetInt64(6));
    }

    [Fact]
    public void CreateDataReader_NumericGettersPreserveWrappedDocumentDateSerials() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Valid");
        sheet.Cell(1, 2).Value("OutOfRange");
        sheet.Cell(2, 1).Value(45351D);
        sheet.Cell(2, 2).Value(1E100);
        sheet.Cell(2, 1).NumberFormat("yyyy-mm-dd");
        sheet.Cell(2, 2).NumberFormat("yyyy-mm-dd");

        using DbDataReader reader = document.CreateDataReader(
            new ExcelReaderOptions { TreatDatesUsingNumberFormat = true });

        Assert.True(reader.Read());
        Assert.Equal(45351D, reader.GetDouble(0));
        Assert.Equal(new DateTime(2024, 2, 29), Assert.IsType<DateTime>(reader.GetValue(0)));
        Assert.Equal(1E100, reader.GetDouble(1));
    }

    [Theory]
    [InlineData("sharedStrings", "shared-string")]
    [InlineData("styles", "styles")]
    public void OpenDataReader_XlsbRejectsDuplicateSingletonWorkbookRelationships(
        string relationshipSuffix,
        string expectedMessage) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.DuplicateWorkbookRelationship.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("styles-dates-formulas.xlsb"), path);
        try {
            DuplicateXlsbWorkbookRelationship(path, relationshipSuffix);

            InvalidDataException exception = Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Contains("multiple internal", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(expectedMessage, exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    private static void ReplaceXlsbTextCellWithSharedStringIndex(
        string path,
        string entryName,
        int occurrence,
        uint sharedStringIndex) {
        byte[] bytes = PackageEntries.ReadBytes(path, entryName);
        using var input = new MemoryStream(bytes, writable: false);
        IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
        using var output = new MemoryStream();
        int currentOccurrence = 0;
        bool replaced = false;
        foreach (XlsbRecord record in records) {
            byte[] data = record.Data;
            int recordType = record.Type;
            if ((record.Type == 6 || record.Type == 7)
                && ++currentOccurrence == occurrence) {
                Assert.True(data.Length >= 8);
                var replacement = new byte[12];
                Buffer.BlockCopy(data, 0, replacement, 0, 8);
                data = replacement;
                WriteUInt32LittleEndian(data, 8, sharedStringIndex);
                recordType = 7;
                replaced = true;
            }
            XlsbRecordWriter.Write(output, recordType, data);
        }

        Assert.True(replaced);
        PackageEntries.Replace(path, entryName, output.ToArray());
    }

    private static void MoveXlsbCollectionAfter(
        string path,
        string entryName,
        int beginRecordType,
        int endRecordType,
        int targetEndRecordType) {
        byte[] bytes = PackageEntries.ReadBytes(path, entryName);
        using var input = new MemoryStream(bytes, writable: false);
        List<XlsbRecord> records = XlsbRecordReader.ReadAll(input).ToList();
        int beginIndex = records.FindIndex(record => record.Type == beginRecordType);
        int endIndex = records.FindIndex(
            beginIndex,
            record => record.Type == endRecordType);
        int targetEndIndex = records.FindIndex(record => record.Type == targetEndRecordType);
        Assert.True(beginIndex >= 0);
        Assert.True(endIndex >= beginIndex);
        Assert.True(targetEndIndex > endIndex);
        List<XlsbRecord> moved = records.GetRange(beginIndex, endIndex - beginIndex + 1);

        using var output = new MemoryStream();
        for (int index = 0; index < records.Count; index++) {
            if (index < beginIndex || index > endIndex) {
                XlsbRecord record = records[index];
                XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
            if (index == targetEndIndex) {
                foreach (XlsbRecord record in moved) {
                    XlsbRecordWriter.Write(output, record.Type, record.Data);
                }
            }
        }

        PackageEntries.Replace(path, entryName, output.ToArray());
    }

    private static void DuplicateXlsbWorkbookRelationship(
        string path,
        string relationshipSuffix) {
        const string entryName = "xl/_rels/workbook.bin.rels";
        XDocument relationships = XDocument.Parse(
            Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName)));
        XNamespace packageRelationships =
            "http://schemas.openxmlformats.org/package/2006/relationships";
        XElement source = Assert.Single(
            relationships.Descendants(packageRelationships + "Relationship"),
            element =>
                ((string?)element.Attribute("Type"))?.EndsWith(
                    "/" + relationshipSuffix,
                    StringComparison.Ordinal) == true);
        var duplicate = new XElement(source);
        duplicate.SetAttributeValue("Id", "rIdDuplicateSingleton");
        source.AddAfterSelf(duplicate);

        PackageEntries.Replace(
            path,
            entryName,
            Encoding.UTF8.GetBytes(relationships.ToString(SaveOptions.DisableFormatting)));
    }
}
