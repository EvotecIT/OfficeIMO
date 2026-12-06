using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void SnapshotBudgetOverrunsAlwaysReportTheConfiguredLimit() {
            int overruns = 0;
            for (long budget = 400; budget <= 16_000; budget += 400) {
                using ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Data");
                for (int row = 1; row <= 400; row++) sheet.CellValue(row, 1, row);

                Exception? error = Record.Exception(() =>
                    sheet.InsertRowsTransactional(1, 1, new ExcelMutationPlanOptions { MaximumSnapshotCharacters = budget }));
                if (error == null) continue;
                overruns++;
                InvalidOperationException limit = Assert.IsType<InvalidOperationException>(error);
                Assert.Contains("MaximumSnapshotCharacters", limit.Message, StringComparison.Ordinal);
            }

            Assert.True(overruns > 0);
        }
    }
}
