using System.Data.Common;
using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class FullThreadPoolCollection {
    public const string Name = "Reading with a full thread pool";
}

[Collection(FullThreadPoolCollection.Name)]
public sealed class ExcelReadingWithFullThreadPoolTests {
    private const int Rows = 20_000;

    /// <summary>A server whose thread pool threads are all blocked still gets every row, not a reader that waits for one.</summary>
    [Theory]
    [InlineData(ExcelFileFormat.Xlsx, false)]
    [InlineData(ExcelFileFormat.Xlsx, true)]
    [InlineData(ExcelFileFormat.Xlsb, false)]
    [InlineData(ExcelFileFormat.Xlsb, true)]
    public void WorksheetsAreReadWhileEveryPoolThreadIsBlocked(ExcelFileFormat format, bool singlePass) {
        byte[] workbook = CreateWorkbook(format);
        using var release = new ManualResetEventSlim();
        ThreadPool.GetMinThreads(out int minimum, out _);
        ThreadPool.GetMaxThreads(out int maximum, out _);
        ThreadPool.GetAvailableThreads(out int available, out _);
        // The pool adds about one thread a second once these occupy it, so queued reader work would wait for minutes.
        int blockers = Math.Max(minimum, maximum - available) + 200;
        using var finished = new CountdownEvent(blockers);
        for (int index = 0; index < blockers; index++) {
            ThreadPool.QueueUserWorkItem(_ => {
                release.Wait();
                finished.Signal();
            });
        }

        double read = 0, enumerated = 0;
        Exception? failure = null;
        var reading = new Thread(() => {
            try {
                read = SumRows(workbook, singlePass);
                enumerated = SumCells(workbook);
            } catch (Exception exception) {
                failure = exception;
            }
        }) { IsBackground = true };
        bool completed;
        try {
            reading.Start();
            completed = reading.Join(TimeSpan.FromSeconds(60));
        } finally {
            release.Set();
            finished.Wait();
        }

        Assert.True(completed, "Reading waited for a thread pool thread.");
        Assert.Null(failure);
        double expected = Enumerable.Range(1, Rows).Sum(row => row + row * 0.25);
        Assert.Equal(expected, read);
        Assert.Equal(expected, enumerated);
    }

    private static double SumRows(byte[] workbook, bool singlePass) {
        double sum = 0;
        using DbDataReader reader = ExcelDocument.OpenReader(new MemoryStream(workbook, writable: false),
            new ExcelReaderOptions { EnableSinglePassReading = singlePass });
        while (reader.Read()) {
            sum += Convert.ToDouble(reader.GetValue(0), CultureInfo.InvariantCulture)
                + Convert.ToDouble(reader.GetValue(2), CultureInfo.InvariantCulture);
        }
        return sum;
    }

    private static double SumCells(byte[] workbook) {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook, writable: false));
        return document.Sheets[0].EnumerateCells().Sum(cell => cell.Value is string ? 0 : Convert.ToDouble(cell.Value, CultureInfo.InvariantCulture));
    }

    private static byte[] CreateWorkbook(ExcelFileFormat format) {
        using var output = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(new MemoryStream())) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.CellValue(1, 1, "Id");
            sheet.CellValue(1, 2, "Text");
            sheet.CellValue(1, 3, "Amount");
            for (int row = 1; row <= Rows; row++) {
                sheet.CellValue(row + 1, 1, row);
                sheet.CellValue(row + 1, 2, "Item number " + row.ToString(CultureInfo.InvariantCulture));
                sheet.CellValue(row + 1, 3, row * 0.25);
            }
            document.Save(output, format);
        }
        return output.ToArray();
    }
}
