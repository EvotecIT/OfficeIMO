using System.Globalization;
using System.IO.Compression;
using OfficeIMO.Excel;
using OfficeIMO.Reader.Excel;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>
/// The worksheet's used range holds more cells than extraction projects, so a read that carries on after the
/// cancellation reports that limit instead of <see cref="OperationCanceledException"/>.
/// </summary>
public sealed class ReaderExcelSetupCancellationTests {
    [Fact]
    public void ReadDocumentObservesCancellationDuringSetupAfterItsEntryCheck() {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(CreateSparseWorkbook()),
            new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        using var cancellation = new CancellationTokenSource();
        // The read options are copied after the entry check and before the worksheet is read.
        var format = new ReaderExcelOptions {
            ReadOptions = new ExcelReaderOptions { Culture = new CancellingCulture(cancellation.Cancel) }
        };

        OperationCanceledException error = Assert.ThrowsAny<OperationCanceledException>(() =>
            document.ReadDocument("sparse.xlsx", formatOptions: format, cancellationToken: cancellation.Token));

        Assert.True(cancellation.IsCancellationRequested);
        Assert.Equal(cancellation.Token, error.CancellationToken);
    }

    [Fact]
    public void ExtractionStopsReadingTheWorksheetWhenCancelledDuringUsedRangeDiscovery() {
        byte[] workbook = CreateSparseWorkbook();
        using var cancellation = new CancellationTokenSource();
        using var input = new CancellingStream(workbook, cancellation.Cancel);
        using ExcelDocumentReader reader = ExcelDocumentReader.Wrap(ExcelPackageReadSnapshot.TryOpen(
            new object(), OpenXmlPackagePartBufferReader.TryOpen(input), ownedFile: null, styles: null)!, new ExcelReaderOptions());
        _ = reader.GetSheet("Data");
        input.Arm();

        Assert.ThrowsAny<OperationCanceledException>(() =>
            reader.ExtractChunks("Data", cancellationToken: cancellation.Token).First());

        Assert.True(cancellation.IsCancellationRequested);
        Assert.InRange(input.BytesReadAfterArming, 1, workbook.Length / 4);
    }

    private static byte[] CreateSparseWorkbook() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        var random = new Random(7);
        for (int row = 1; row <= 20_000; row++) sheet.Cell(row, 1).Value(random.NextDouble());
        sheet.Cell(20_000, 1_000).Value(1);
        sheet.Cell(1, 1).NumberFormat("#,##0.00");
        // Stored entries keep the bytes read from the package proportional to the worksheet read so far.
        using var source = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        var output = new MemoryStream();
        using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in source.Entries) {
                using Stream from = entry.Open();
                using Stream to = target.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open();
                from.CopyTo(to);
            }
        }
        return output.ToArray();
    }

    private sealed class CancellingCulture : CultureInfo {
        private readonly Action _cancel;
        internal CancellingCulture(Action cancel) : base("en-US") => _cancel = cancel;
        public override object Clone() { _cancel(); return base.Clone(); }
    }

    private sealed class CancellingStream : MemoryStream {
        private readonly Action _cancel;
        private bool _armed;
        internal CancellingStream(byte[] bytes, Action cancel) : base(bytes, writable: false) => _cancel = cancel;
        internal long BytesReadAfterArming { get; private set; }
        internal void Arm() => _armed = true;
        public override int Read(byte[] buffer, int offset, int count) => Observe(base.Read(buffer, offset, count));
#if NET
        public override int Read(Span<byte> buffer) {
            byte[] block = new byte[buffer.Length];
            int read = base.Read(block, 0, block.Length);
            block.AsSpan(0, read).CopyTo(buffer);
            return Observe(read);
        }
#endif
        private int Observe(int read) {
            if (_armed) { BytesReadAfterArming += read; _cancel(); }
            return read;
        }
    }
}
