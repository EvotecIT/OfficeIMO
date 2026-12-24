using System.Data;
using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private const double Excel1904DateOffsetDays = 1462d;

        [Theory]
        [InlineData(1900, 1, 1, 1d)]
        [InlineData(1900, 2, 28, 59d)]
        [InlineData(1900, 3, 1, 61d)]
        [InlineData(1904, 1, 1, 1462d)]
        public void DateSystem_Early1900Dates_PreserveExcelSerialAndTime(int year, int month, int day, double expectedSerial) {
            DateTime date = new DateTime(year, month, day, 12, 0, 0);
            Assert.Equal(expectedSerial + 0.5d, ExcelDateSystemConverter.ToSerial(date, ExcelDateSystem.NineteenHundred));
            Assert.Equal(date, ExcelDateSystemConverter.FromSerial(expectedSerial + 0.5d, ExcelDateSystem.NineteenHundred));
            string path = Path.Combine(_directoryWithFiles, $"EarlyDate{year}{month}{day}.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Dates").Cell(1, 1).Value(date);
                document.Save();
            }
            using (var package = SpreadsheetDocument.Open(path, false)) {
                Assert.Equal((expectedSerial + 0.5d).ToString(CultureInfo.InvariantCulture),
                    GetCellValueText(package.WorkbookPart!.WorksheetParts.First(), "A1"));
            }
            using var reader = ExcelDocumentReader.Open(path, new ExcelReaderOptions { TreatDatesUsingNumberFormat = true });
            Assert.Equal(date, Assert.IsType<DateTime>(reader.GetSheet("Dates").ReadRange("A1:A1")[0, 0]));
        }

        [Fact]
        public void DateSystem_FictitiousLeapDay_UsesDocumentedDateTimeSurrogate() {
            Assert.Equal(new DateTime(1900, 2, 28, 12, 0, 0),
                ExcelDateSystemConverter.FromSerial(60.5d, ExcelDateSystem.NineteenHundred));
        }

        [Theory]
        [InlineData(1899, 12, 30, -0.5d)]
        [InlineData(1899, 12, 29, -1.5d)]
        [InlineData(1800, 1, 1, -36522.5d)]
        public void DateSystem_Negative1900Serials_RoundTripHistoricalTimes(int year, int month, int day, double expectedSerial) {
            DateTime date = new DateTime(year, month, day, 12, 0, 0);
            Assert.Equal(expectedSerial, ExcelDateSystemConverter.ToSerial(date, ExcelDateSystem.NineteenHundred));
            Assert.Equal(date, ExcelDateSystemConverter.FromSerial(expectedSerial, ExcelDateSystem.NineteenHundred));
        }

        [Fact]
        public void DateSystem_1904_WritesWorkbookFlagAndAdjustedSerials() {
            string filePath = Path.Combine(_directoryWithFiles, "DateSystem1904.xlsx");
            var date = new DateTime(2024, 1, 1);
            var minimum = new DateTime(2024, 1, 1);
            var maximum = new DateTime(2024, 12, 31);

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    document.DateSystem = ExcelDateSystem.NineteenFour;
                    var sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).Value(date);
                    sheet.Range("A1:A10").Validation().Date(ExcelDataValidationOperator.Between, minimum, maximum);
                    document.Save();
                }

                using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                    AssertWorkbookUses1904DateSystem(spreadsheet);

                    WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                    string serialText = GetCellValueText(worksheetPart, "A1");
                    Assert.Equal(Expected1904Serial(date), double.Parse(serialText, CultureInfo.InvariantCulture), 6);

                    DataValidation validation = Assert.Single(worksheetPart.Worksheet.Descendants<DataValidation>());
                    Assert.Equal(Expected1904Serial(minimum), double.Parse(validation.GetFirstChild<Formula1>()!.Text, CultureInfo.InvariantCulture), 6);
                    Assert.Equal(Expected1904Serial(maximum), double.Parse(validation.GetFirstChild<Formula2>()!.Text, CultureInfo.InvariantCulture), 6);
                }

                using (var reader = ExcelDocumentReader.Open(filePath, new ExcelReaderOptions { TreatDatesUsingNumberFormat = true })) {
                    var cell = reader.GetSheet("Data").EnumerateCells().Single(item => item.Row == 1 && item.Column == 1);
                    DateTime readDate = Assert.IsType<DateTime>(cell.Value);
                    Assert.Equal(date, readDate);
                }

                using (ExcelDocument loaded = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                    Assert.Equal(ExcelDateSystem.NineteenFour, loaded.DateSystem);
                    Assert.Equal(ExcelDateSystem.NineteenFour, loaded.Inspect().DateSystem);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void DirectDataSet_1904_WritesWorkbookFlagAndAdjustedDateSerials() {
            var date = new DateTime(2024, 2, 3);
            using var stream = new MemoryStream();
            var table = new DataTable("Data");
            table.Columns.Add("When", typeof(DateTime));
            table.Rows.Add(date);
            var dataSet = new DataSet();
            dataSet.Tables.Add(table);

            using (var writer = ExcelDocument.CreateWriter(stream, new ExcelWriterOptions { DateSystem = ExcelDateSystem.NineteenFour, CreateTable = true, SharedStrings = false, LeaveOpen = true })) {
                foreach (DataTable source in dataSet.Tables) writer.WriteTable(source.TableName, source);
            }
            stream.Position = 0;

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(stream, false);
            AssertWorkbookUses1904DateSystem(spreadsheet);

            WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
            string serialText = GetCellValueText(worksheetPart, "A2");
            Assert.Equal(Expected1904Serial(date), double.Parse(serialText, CultureInfo.InvariantCulture), 6);
        }

        [Fact]
        public void DateSystem_ChangingExistingWorkbook_ConvertsDateStyledSerials() {
            string filePath = Path.Combine(_directoryWithFiles, "DateSystemChangeConvertsSerials.xlsx");
            var date = new DateTime(2024, 3, 4);

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).Value(date);
                    document.Save();
                }

                DateTime pendingDate = date.AddDays(1);
                DateTime laterDate = date.AddDays(2);
                using (var document = ExcelDocument.Load(filePath)) {
                    document["Data"].Cell(1, 2).Value(pendingDate);
                    document.DateSystem = ExcelDateSystem.NineteenFour;
                    document["Data"].Cell(1, 3).Value(laterDate);
                    document.Save();
                    Assert.True(document.IsPackageDeferred);
                }

                using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                    AssertWorkbookUses1904DateSystem(spreadsheet);
                    WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                    string serialText = GetCellValueText(worksheetPart, "A1");
                    Assert.Equal(Expected1904Serial(date), double.Parse(serialText, CultureInfo.InvariantCulture), 6);
                    Assert.Equal(Expected1904Serial(pendingDate), double.Parse(GetCellValueText(worksheetPart, "B1"), CultureInfo.InvariantCulture), 6);
                    Assert.Equal(Expected1904Serial(laterDate), double.Parse(GetCellValueText(worksheetPart, "C1"), CultureInfo.InvariantCulture), 6);
                }

                using (var reader = ExcelDocumentReader.Open(filePath, new ExcelReaderOptions { TreatDatesUsingNumberFormat = true })) {
                    var cell = reader.GetSheet("Data").EnumerateCells().Single(item => item.Row == 1 && item.Column == 1);
                    Assert.Equal(date, Assert.IsType<DateTime>(cell.Value));
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void DateSystem_ConvertsDateStyledSerialsWithWhitespaceInTheStyleIndex() {
            var date = new DateTime(2024, 3, 4);
            using var package = new MemoryStream();
            using (var original = ExcelDocument.Create()) {
                original.AddSheet("Dates").Cell(1, 1).Value(date);
                original.Save(package);
            }
            package.Position = 0;
            using (var authored = SpreadsheetDocument.Open(package, true)) {
                Worksheet worksheet = authored.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Cell cell = worksheet.Descendants<Cell>().Single();
                cell.StyleIndex = new DocumentFormat.OpenXml.UInt32Value {
                    InnerText = " " + cell.StyleIndex!.InnerText + " "
                };
                worksheet.Save();
            }

            package.Position = 0;
            using var document = ExcelDocument.Load(package);
            document.Sheets.Single().GetWorksheetGridIncludingPendingCells();
            document.DateSystem = ExcelDateSystem.NineteenFour;

            using var bytes = new MemoryStream(document.ToBytes());
            using var saved = SpreadsheetDocument.Open(bytes, false);
            AssertWorkbookUses1904DateSystem(saved);
            string serial = GetCellValueText(saved.WorkbookPart!.WorksheetParts.Single(), "A1");
            Assert.Equal(Expected1904Serial(date), double.Parse(serial, CultureInfo.InvariantCulture), 6);
        }

        private static double Expected1904Serial(DateTime value)
            => value.ToOADate() - Excel1904DateOffsetDays;

        private static string GetCellValueText(WorksheetPart worksheetPart, string cellReference) {
            Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single(item => item.CellReference == cellReference);
            return cell.CellValue?.Text ?? string.Empty;
        }

        private static void AssertWorkbookUses1904DateSystem(SpreadsheetDocument spreadsheet) {
            WorkbookProperties? properties = spreadsheet.WorkbookPart!.Workbook.GetFirstChild<WorkbookProperties>();
            Assert.NotNull(properties);
            Assert.True(properties!.Date1904?.Value);
        }

        [Theory]
        [InlineData(ExcelDateSystem.NineteenHundred)]
        [InlineData(ExcelDateSystem.NineteenFour)]
        public void Date_cells_convert_times_like_the_public_converter(ExcelDateSystem dateSystem) {
            var random = new Random(1904);
            for (int sample = 0; sample < 20_000; sample++) {
                double serial = sample % 4 == 0
                    ? random.Next(60, 2_900_000) + (random.Next(0, 86_400_000) + 0.5) / 86_400_000d
                    : 60 + random.NextDouble() * 2_900_000;
                Assert.True(ExcelDateSystemConverter.TryFromSerial(serial, dateSystem, calendarStyle: true, out DateTime actual));
                Assert.Equal(ExcelDateSystemConverter.FromSerial(serial, dateSystem), actual);
                Assert.True(ExcelDateSystemConverter.TryFromSerial(serial, dateSystem, calendarStyle: false, out DateTime elapsed));
                Assert.Equal(ExcelDateSystemConverter.FromElapsedSerial(serial), elapsed);
            }
        }
    }
}
