using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class ExcelDateTimeOffsetStrategyTests {
        [Theory]
        [InlineData("dom")]
        [InlineData("multipleSheets")]
        [InlineData("direct")]
        [InlineData("outsideA1")]
        [InlineData("overwrite")]
        [InlineData("skipRow")]
        [InlineData("beforeEpoch")]
        public void UpfrontDirectSaveRejectionDoesNotRepeatDateConversion(string route) {
            using var source = new MemoryStream();
            using var document = ExcelDocument.Create(source);
            ExcelSheet sheet = document.AddSheet("Data");
            int row = 1;
            if (route == "dom") {
                sheet.Cell(1, 1).Value("Existing\nmultiline cell");
                row = 2;
            } else if (route == "multipleSheets") {
                document.AddSheet("Other");
            } else if (route == "outsideA1") {
                row = 2;
            } else if (route == "overwrite" || route == "skipRow") {
                sheet.Cell(1, 1).Value("Existing");
                row = route == "skipRow" ? 3 : 1;
            }
            var date = new DateTimeOffset(route == "beforeEpoch" ? 1800 : 2026, 10, 11, 8, 30, 0, TimeSpan.Zero);
            int conversions = 0;
            document.DateTimeOffsetWriteStrategy = value => value.UtcDateTime.AddDays(conversions++);

            sheet.Cell(row, 1).Value(date);

            Assert.Equal(1, conversions);
            using var saved = new MemoryStream();
            document.Save(saved);
            using var reopened = ExcelDocument.Load(saved);
            Assert.Equal(1, conversions);
            if (route == "beforeEpoch")
                Assert.Equal(date.ToString("O"), reopened.Sheets[0].Cell(row, 1).GetValue<string>());
            else
                Assert.Equal(date.UtcDateTime.ToOADate(), reopened.Sheets[0].Cell(row, 1).GetValue<double>());
        }

        // The strategy is the caller's code, so it may use the very sheet its date is being written to.
        [Theory]
        [InlineData("B201")]
        [InlineData("B150")]
        [InlineData("A150")]
        public void DateIsKeptWhenItsConversionUsesTheSheet(string target) {
            var effects = new Action<ExcelDocument, ExcelSheet>[] {
                (_, sheet) => Assert.Equal(1.5m, sheet.Cell("A201").GetValue<decimal>()),
                (_, sheet) => {
                    sheet.Cell("A202").Value(202);
                    sheet.Cell("B149").Value(149);
                },
                (document, _) => document.Save(new MemoryStream())
            };
            var date = new DateTimeOffset(2026, 10, 11, 8, 30, 0, TimeSpan.Zero);
            for (int effect = 0; effect < effects.Length; effect++) {
                using ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Data");
                for (int row = 1; row <= 200; row++) sheet.Cell(row, 1).Value(row);
                sheet.Cell("A201").Value(1.5m);
                int conversions = 0;
                document.DateTimeOffsetWriteStrategy = value => {
                    conversions++;
                    effects[effect](document, sheet);
                    return value.UtcDateTime;
                };

                sheet.Cell(target).Value(date);

                using var saved = new MemoryStream();
                document.Save(saved);
                using ExcelDocument reopened = ExcelDocument.Load(saved);
                ExcelSheet data = reopened.Sheets[0];
                Assert.Equal(1, conversions);
                Assert.Equal(date.UtcDateTime, data.Cell(target).GetValue<DateTime>());
                Assert.Equal(200, data.Cell("A200").GetValue<int>());
                Assert.Equal(1.5m, data.Cell("A201").GetValue<decimal>());
                if (effect == 1) {
                    Assert.Equal(202, data.Cell("A202").GetValue<int>());
                    Assert.Equal(149, data.Cell("B149").GetValue<int>());
                }
            }
        }
    }
}
