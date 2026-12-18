using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Theory]
    [InlineData(ExcelFileFormat.Xlsx, false)]
    [InlineData(ExcelFileFormat.Xlsx, true)]
    [InlineData(ExcelFileFormat.Xlsb, false)]
    [InlineData(ExcelFileFormat.Xls, false)]
    public void StreamingWriter_DisposalPreservesTheOriginalRowError(ExcelFileFormat format, bool autoFit) {
        var original = new FormatException("A value in the source row could not be read.");
        var output = new RowFailureDestination();
        var actual = Assert.Throws<FormatException>(() => {
            using var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions {
                AutoFit = autoFit, CreateTable = false, SharedStrings = false,
                Format = format, LeaveOpen = false
            });
            writer.WriteTable("Data", new[] { 42 }, new[] { "Id", "Value" }, (row, item) => {
                row.Write(item);
                output.FailOnDispose = true;
                throw original;
            });
        });

        Assert.Same(original, actual);
        Assert.True(output.DisposalAttempted);
    }

    private sealed class RowFailureDestination : MemoryStream {
        internal bool FailOnDispose { get; set; }
        internal bool DisposalAttempted { get; private set; }

        protected override void Dispose(bool disposing) {
            base.Dispose(disposing);
            DisposalAttempted = true;
            if (disposing && FailOnDispose) throw new IOException("The destination could not be closed.");
        }
    }
}
