using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void OpenDataReader_ReadsEveryRowWhenThePoolHandsOutUnequalArrays() {
            // On .NET Framework the shared pool gives twice the length asked for once 50 arrays of a size are out, and the
            // exact length again after 50 of those. Each read here starts one array further into that sequence, so the
            // arrays that index the rows get every mix of the two.
            const int rows = 4_200, indexedRows = 4_096;
            using var file = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                for (int row = 1; row <= rows; row++) sheet.Cell(row, 1).Value(row);
                document.Save(file);
            }

            var held = new List<int[]>();
            try {
                for (int read = 0; read < 120; read++) {
                    held.Add(ExcelArrayPool.RentInts(indexedRows));
                    using var reader = ExcelDocument.OpenReader(new MemoryStream(file.ToArray()), new ExcelReaderOptions { HasHeaderRow = false, ValidateWorksheetBeforeFirstRow = true });
                    int row = 0;
                    while (reader.Read()) Assert.Equal(++row, reader.GetInt32(0));
                    Assert.Equal(rows, row);
                }
            } finally {
                foreach (int[] array in held) ExcelArrayPool.Return(array);
            }
        }

        [Fact]
        public void OpenXmlPartBufferPool_BoundsCapacityAndClearsDiscardedStorage() {
            const int requestedLength = 34_402_657;
            byte[] first = OpenXmlPartBufferPool.Rent(requestedLength);
            try {
                Assert.InRange(first.Length, requestedLength, requestedLength + (64 * 1024) - 1);
                first[0] = 0x5A;
                first[requestedLength - 1] = 0xA5;
                first[first.Length - 1] = 0xFF;
            } finally {
                // Retention is optional and can decline when other reads fill the pool.
                // Discarding keeps this buffer private while its clearing is verified.
                OpenXmlPartBufferPool.Return(first, retain: false);
            }

            Assert.Equal(0, first[0]);
            Assert.Equal(0, first[requestedLength - 1]);
            Assert.Equal(0, first[first.Length - 1]);
        }

        [Fact]
        public void OpenXmlPartBufferPool_ReusesWholePartBuffersAboveTheLongLivedLimit() {
            // A worksheet of about 1M typed rows inflates to roughly this size. Reads in a batch must reuse its buffer
            // rather than allocate the whole part again on each read.
            // A fresh store with the pool's limits keeps the result independent of buffers other tests leave retained.
            const int requestedLength = 170_561_745;
            var store = OpenXmlPartBufferPool.CreateLargeBufferStore();
            byte[] buffer = new byte[OpenXmlPartBufferPool.GetCapacity(requestedLength)];
            Assert.True(store.TryAdd(buffer));
            Assert.Same(buffer, store.TryTake(buffer.Length));
        }

        [Fact]
        public void OpenXmlPartBufferPool_ReleasedBuffersAreReusedUntilTheyAreCollected() {
            const int length = 8 * 1024 * 1024;
            var store = OpenXmlPartBufferPool.CreateLargeBufferStore();
            byte[] buffer = new byte[length];
            Assert.True(store.TryAdd(buffer));
            store.ReleaseIdle();
            Assert.Same(buffer, store.TryTake(length));

            AddUnreferenced();
            store.ReleaseIdle();
            GC.Collect();
            Assert.Null(store.TryTake(length));

            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
            void AddUnreferenced() => Assert.True(store.TryAdd(new byte[length]));
        }

        [Fact]
        public void OpenXmlPartBufferPool_RejectsPartsAboveTheBoundedFastPath() {
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                OpenXmlPartBufferPool.Rent((256 * 1024 * 1024) + 1));
        }
    }
}
