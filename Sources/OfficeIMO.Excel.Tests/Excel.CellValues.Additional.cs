using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void NullableValuesAreStoredLikeTheirPlainValuesAndNullClearsTheCell() {
            int? number = 42;
            decimal? amount = 12.5m;
            bool? flag = true;
            DateTime? date = new DateTime(2024, 1, 2, 3, 4, 5);
            DateTime? missing = null;
            using var stream = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(number);
                sheet.Cell(1, 2).Value(number.Value);
                sheet.Cell(2, 1).Value(amount);
                sheet.Cell(2, 2).Value(amount.Value);
                sheet.Cell(3, 1).Value(flag);
                sheet.Cell(3, 2).Value(flag.Value);
                sheet.Cell(4, 1).Value(date);
                sheet.Cell(4, 2).Value(date.Value);
                sheet.Cell(5, 1).Value("old").Value(missing);
                document.Save(stream);
            }

            stream.Position = 0;
            using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
            Dictionary<string, Cell> cells = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            for (int row = 1; row <= 4; row++) {
                Cell nullable = cells["A" + row];
                Cell plain = cells["B" + row];
                Assert.False(string.IsNullOrEmpty(plain.CellValue?.Text));
                Assert.Equal(plain.CellValue!.Text, nullable.CellValue?.Text);
                Assert.Equal(plain.DataType?.InnerText, nullable.DataType?.InnerText);
                Assert.Equal(plain.StyleIndex?.Value, nullable.StyleIndex?.Value);
            }
            Assert.True(!cells.TryGetValue("A5", out Cell? cleared) || string.IsNullOrEmpty(cleared.InnerText));
        }

        [Fact]
        public void Test_CellValues_AdditionalTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesAdditional.xlsx");
            var dateOffset = new DateTimeOffset(2024, 1, 2, 3, 4, 5, TimeSpan.Zero);
            var time = new TimeSpan(1, 2, 3, 4);
#if NET6_0_OR_GREATER
            var dateOnly = new DateOnly(2024, 1, 2);
            var timeOnly = new TimeOnly(3, 4, 5);
#endif
            uint ui = 123u;
            ulong ul = 1234567890UL;
            ushort us = 32100;
            byte by = 200;
            int? nullableInt = 42;
            int? nullableNull = null;
            DateTimeOffset? nullableDto = dateOffset;
            TimeSpan? nullableTs = time;

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(dateOffset);
                sheet.Cell(1, 1).NumberFormat("yyyy-mm-dd hh:mm");
                sheet.Cell(2, 1).Value(time);
                sheet.Cell(2, 1).NumberFormat("hh:mm:ss");
                sheet.Cell(3, 1).Value(ui);
                sheet.Cell(3, 1).NumberFormat("000000");
                sheet.Cell(4, 1).Value(ul);
                sheet.Cell(5, 1).Value(us);
                sheet.Cell(6, 1).Value(by);
                sheet.Cell(7, 1).Value(nullableInt);
                sheet.Cell(7, 1).NumberFormat("0");
                sheet.Cell(8, 1).Value(nullableNull);
                sheet.Cell(9, 1).Value(nullableDto);
                sheet.Cell(9, 1).NumberFormat("yyyy-mm-dd hh:mm");
                sheet.Cell(10, 1).Value(nullableTs);
                sheet.Cell(10, 1).NumberFormat("hh:mm:ss");
#if NET6_0_OR_GREATER
                sheet.Cell(11, 1).Value(dateOnly);
                sheet.Cell(11, 1).NumberFormat("yyyy-mm-dd");
                sheet.Cell(12, 1).Value(timeOnly);
                sheet.Cell(12, 1).NumberFormat("hh:mm:ss");
#endif
                document.Save();
            }

            SpreadsheetDocument spreadsheet = null!;
            Exception? ex = Record.Exception(() => spreadsheet = SpreadsheetDocument.Open(filePath, false));
            Assert.Null(ex);
            using (spreadsheet) {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToList();

                string CellText(Cell cell) => cell.DataType?.Value == CellValues.SharedString
                    ? spreadsheet.WorkbookPart!.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>().ElementAt(int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture)).InnerText
                    : cell.CellValue!.Text;

                Cell cellDto = cells.First(c => c.CellReference == "A1");
                Assert.Equal("2024-01-02T03:04:05.0000000+00:00", CellText(cellDto));

                Cell cellTs = cells.First(c => c.CellReference == "A2");
                AssertRoundTripNumericText(MillisecondSerial(time), cellTs.CellValue!.Text);

                Cell cellUint = cells.First(c => c.CellReference == "A3");
                Assert.Equal(ui.ToString(CultureInfo.InvariantCulture), cellUint.CellValue!.Text);

                Cell cellUlong = cells.First(c => c.CellReference == "A4");
                Assert.Equal(((double)ul).ToString(CultureInfo.InvariantCulture), cellUlong.CellValue!.Text);

                Cell cellUshort = cells.First(c => c.CellReference == "A5");
                Assert.Equal(us.ToString(CultureInfo.InvariantCulture), cellUshort.CellValue!.Text);

                Cell cellByte = cells.First(c => c.CellReference == "A6");
                Assert.Equal(by.ToString(CultureInfo.InvariantCulture), cellByte.CellValue!.Text);

                Cell cellNullableInt = cells.First(c => c.CellReference == "A7");
                Assert.Equal(nullableInt.Value.ToString(CultureInfo.InvariantCulture), cellNullableInt.CellValue!.Text);

                Cell cellNullableNull = cells.First(c => c.CellReference == "A8");
                Assert.Null(cellNullableNull.DataType);
                Assert.Null(cellNullableNull.CellValue);
                Assert.Null(cellNullableNull.InlineString);

                Cell cellNullableDto = cells.First(c => c.CellReference == "A9");
                Assert.Equal("2024-01-02T03:04:05.0000000+00:00", CellText(cellNullableDto));

                Cell cellNullableTs = cells.First(c => c.CellReference == "A10");
                AssertRoundTripNumericText(MillisecondSerial(nullableTs.Value), cellNullableTs.CellValue!.Text);
#if NET6_0_OR_GREATER
                Cell cellDateOnly = cells.First(c => c.CellReference == "A11");
                AssertRoundTripNumericText(dateOnly.ToDateTime(TimeOnly.MinValue).ToOADate(), cellDateOnly.CellValue!.Text);

                Cell cellTimeOnly = cells.First(c => c.CellReference == "A12");
                AssertRoundTripNumericText(MillisecondSerial(timeOnly.ToTimeSpan()), cellTimeOnly.CellValue!.Text);
#endif

                var styles = spreadsheet.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                var numberingFormats = styles.NumberingFormats!.Elements<NumberingFormat>().ToList();
                Assert.Contains(numberingFormats, n => n.FormatCode != null && n.FormatCode.Value == "yyyy-mm-dd hh:mm");
                Assert.Contains(numberingFormats, n => n.FormatCode != null && n.FormatCode.Value == "hh:mm:ss");
                Assert.Contains(numberingFormats, n => n.FormatCode != null && n.FormatCode.Value == "000000");
#if NET6_0_OR_GREATER
                Assert.Contains(numberingFormats, n => n.FormatCode != null && n.FormatCode.Value == "yyyy-mm-dd");
#endif
            }
        }

#if NET6_0_OR_GREATER
        [Fact]
        public void Test_CellValues_DateOnlyAndTimeOnly_AutomaticallyApplyNumberFormats() {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesDateOnlyTimeOnlyStyles.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(new DateOnly(2026, 5, 22));
                sheet.Cell(2, 1).Value(new TimeOnly(14, 30, 0));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                var cellFormats = spreadsheet.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!;

                Cell dateCell = cells["A1"];
                Assert.Equal(CellValues.Number, dateCell.DataType!.Value);
                Assert.NotNull(dateCell.StyleIndex);
                var dateFormat = cellFormats.Elements<CellFormat>().ElementAt((int)dateCell.StyleIndex!.Value);
                Assert.Equal(14U, dateFormat.NumberFormatId!.Value);

                Cell timeCell = cells["A2"];
                Assert.Equal(CellValues.Number, timeCell.DataType!.Value);
                Assert.NotNull(timeCell.StyleIndex);
                var timeFormat = cellFormats.Elements<CellFormat>().ElementAt((int)timeCell.StyleIndex!.Value);
                Assert.Equal(46U, timeFormat.NumberFormatId!.Value);
            }
        }
#endif

        [Fact]
        public void Test_CellValues_LargeIntegers_AreSerializedExactly() {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesLargeIntegers.xlsx");
            ulong largeUnsigned = ulong.MaxValue;
            long largeSigned = long.MinValue;

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(largeUnsigned);
                sheet.Cell(2, 1).Value((object)largeSigned);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToList();

                // Excel holds numbers as doubles, so integers wider than 15 digits are kept as exact text.
                string CellText(Cell cell) => cell.DataType?.Value == CellValues.SharedString
                    ? spreadsheet.WorkbookPart!.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>().ElementAt(int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture)).InnerText
                    : cell.CellValue!.Text;

                Cell cellLargeUnsigned = cells.First(c => c.CellReference == "A1");
                Assert.NotEqual(CellValues.Number, cellLargeUnsigned.DataType!.Value);
                Assert.Equal(largeUnsigned.ToString(CultureInfo.InvariantCulture), CellText(cellLargeUnsigned));

                Cell cellLargeSigned = cells.First(c => c.CellReference == "A2");
                Assert.NotEqual(CellValues.Number, cellLargeSigned.DataType!.Value);
                Assert.Equal(largeSigned.ToString(CultureInfo.InvariantCulture), CellText(cellLargeSigned));
            }
        }

        [Fact]
        public void Test_CellValues_DateTimeOffset_RoundTrip_LocalTimes()
        {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesDateTimeOffsetRoundTrip.xlsx");
            var positive = new DateTimeOffset(2024, 5, 1, 10, 30, 0, TimeSpan.FromHours(9));
            var negative = new DateTimeOffset(2024, 5, 1, 10, 30, 0, TimeSpan.FromHours(-4));

            using (var document = ExcelDocument.Create(filePath))
            {
                document.DateTimeOffsetWriteMode = ExcelDateTimeOffsetWriteMode.Serial;
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(positive);
                sheet.Cell(2, 1).Value(negative);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToList();

                Cell cellPositive = cells.First(c => c.CellReference == "A1");
                Cell cellNegative = cells.First(c => c.CellReference == "A2");

                double positiveSerial = double.Parse(cellPositive.CellValue!.Text, CultureInfo.InvariantCulture);
                double negativeSerial = double.Parse(cellNegative.CellValue!.Text, CultureInfo.InvariantCulture);

                Assert.Equal(positive.LocalDateTime, DateTime.FromOADate(positiveSerial));
                Assert.Equal(negative.LocalDateTime, DateTime.FromOADate(negativeSerial));
            }
        }

        [Fact]
        public void Test_CellValues_DateTimeOffset_CustomStrategy_UsesProvidedDelegate()
        {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesDateTimeOffsetUtc.xlsx");
            var value = new DateTimeOffset(2024, 5, 1, 10, 30, 0, TimeSpan.FromHours(2));

            using (var document = ExcelDocument.Create(filePath))
            {
                document.DateTimeOffsetWriteStrategy = dto => dto.UtcDateTime;
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(value);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cell = wsPart.Worksheet.Descendants<Cell>().First(c => c.CellReference == "A1");

                AssertRoundTripNumericText(value.UtcDateTime.ToOADate(), cell.CellValue!.Text);
            }
        }

        [Fact]
        public void Test_CellValues_DateTimeOffset_BeforeExcelEpoch_FallsBackToSharedString()
        {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesDateTimeOffsetBeforeEpoch.xlsx");
            var historical = new DateTimeOffset(1899, 12, 31, 23, 59, 0, TimeSpan.Zero);

            using (var document = ExcelDocument.Create(filePath))
            {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(historical);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cell = wsPart.Worksheet.Descendants<Cell>().First(c => c.CellReference == "A1");

                Assert.Equal(CellValues.SharedString, cell.DataType!.Value);

                var sharedTable = spreadsheet.WorkbookPart!.SharedStringTablePart!;
                int index = int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture);
                var text = sharedTable.SharedStringTable!.ElementAt(index).InnerText;

                Assert.Equal(historical.ToString("o", CultureInfo.InvariantCulture), text);
            }
        }

        [Fact]
        public void Test_CellValues_DateTimeOffset_StrategyExceptionWrapped()
        {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesDateTimeOffsetStrategyException.xlsx");
            var value = new DateTimeOffset(2024, 5, 1, 10, 30, 0, TimeSpan.FromHours(1));

            using (var document = ExcelDocument.Create(filePath))
            {
                document.DateTimeOffsetWriteStrategy = _ => throw new InvalidOperationException("boom");
                var sheet = document.AddSheet("Data");

                var ex = Assert.Throws<InvalidOperationException>(() => sheet.Cell(1, 1).Value(value));
                Assert.Contains("DateTimeOffset write strategy", ex.Message);
                Assert.IsType<InvalidOperationException>(ex.InnerException);
            }
        }

        [Fact]
        public void Test_CellValues_TimeSpanFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "CellValuesTimeSpanFormat.xlsx");
            var duration = new TimeSpan(1, 2, 3, 4);

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(duration);
                sheet.Cell(2, 1).SetValue((TimeSpan?)duration);
                document.Save();
            }

            SpreadsheetDocument spreadsheet = null!;
            Exception? ex = Record.Exception(() => spreadsheet = SpreadsheetDocument.Open(filePath, false));
            Assert.Null(ex);

            using (spreadsheet) {
                ValidateSpreadsheetDocument(filePath, spreadsheet);

                var workbookPart = spreadsheet.WorkbookPart!;
                Assert.NotNull(workbookPart.WorkbookStylesPart);

                WorksheetPart wsPart = workbookPart.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToList();

                Cell cellDuration = cells.First(c => c.CellReference == "A1");
                Assert.Equal(CellValues.Number, cellDuration.DataType!.Value);
                AssertRoundTripNumericText(MillisecondSerial(duration), cellDuration.CellValue!.Text);
                Assert.NotNull(cellDuration.StyleIndex);

                var styles = workbookPart.WorkbookStylesPart!.Stylesheet!;
                Assert.NotNull(styles.CellFormats);
                var cellFormats = styles.CellFormats!.Elements<CellFormat>().ToList();
                var cellFormat = cellFormats[(int)cellDuration.StyleIndex!.Value];
                Assert.NotNull(cellFormat.NumberFormatId);
                Assert.Equal(46U, cellFormat.NumberFormatId!.Value);
                Assert.True(cellFormat.ApplyNumberFormat?.Value ?? false);

                Cell cellNullable = cells.First(c => c.CellReference == "A2");
                AssertRoundTripNumericText(MillisecondSerial(duration), cellNullable.CellValue!.Text);
                Assert.NotNull(cellNullable.StyleIndex);
                Assert.Equal(cellDuration.StyleIndex!.Value, cellNullable.StyleIndex!.Value);
            }
        }
    }
}
