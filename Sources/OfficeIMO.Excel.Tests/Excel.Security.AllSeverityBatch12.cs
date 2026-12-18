using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public async Task LoadApisEnforceInputBudgetForPathAndStreams() {
            byte[] workbook = CreateBatch12Workbook();
            var restrictive = new ExcelLoadOptions {
                MaxInputBytes = workbook.Length - 1L
            };
            string path = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid().ToString("N") + ".xlsx");
            try {
                File.WriteAllBytes(path, workbook);
                Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                    ExcelDocument.Load(path, restrictive)).LimitName);

                using var stream = new Batch12NonSeekableStream(workbook);
                Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                    ExcelDocument.Load(stream, restrictive)).LimitName);

                using var asyncStream = new Batch12NonSeekableStream(workbook);
                Assert.Equal("MaxInputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
                    ExcelDocument.LoadAsync(asyncStream, restrictive))).LimitName);

                using var validStream = new MemoryStream(workbook,
                    writable: false);
                using ExcelDocument valid = ExcelDocument.Load(validStream,
                    new ExcelLoadOptions { MaxInputBytes = workbook.Length });
                Assert.Single(valid.Sheets);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        private static byte[] CreateBatch12Workbook() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("safe");
            return document.ToBytes();
        }

        private sealed class Batch12NonSeekableStream : Stream {
            private readonly MemoryStream _inner;

            internal Batch12NonSeekableStream(byte[] bytes) {
                _inner = new MemoryStream(bytes, writable: false);
            }

            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position {
                get => throw new NotSupportedException();
                set => throw new NotSupportedException();
            }
            public override void Flush() { }
            public override int Read(byte[] buffer, int offset, int count) =>
                _inner.Read(buffer, offset, count);
            public override long Seek(long offset, SeekOrigin origin) =>
                throw new NotSupportedException();
            public override void SetLength(long value) =>
                throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) =>
                throw new NotSupportedException();
            protected override void Dispose(bool disposing) {
                if (disposing) _inner.Dispose();
                base.Dispose(disposing);
            }
        }
    }
}
