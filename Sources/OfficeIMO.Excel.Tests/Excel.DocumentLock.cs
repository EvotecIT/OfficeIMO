using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>The thread that made a workbook adds cells without the lock until another thread takes it.</summary>
    public class ExcelDocumentLockTests {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public async Task AnotherThreadWaitsForARunningAppendAndEndsLockFreeAppends(bool write) {
            using var documentLock = new ExcelDocumentLock();
            Assert.True(documentLock.TryEnterOwnerAppend());
            using var starting = new ManualResetEventSlim();
            bool entered = false;
            Task other = Task.Factory.StartNew(() => {
                starting.Set();
                if (write) documentLock.EnterWriteLock();
                else documentLock.EnterReadLock();
                Volatile.Write(ref entered, true);
                if (write) documentLock.ExitWriteLock();
                else documentLock.ExitReadLock();
            }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
            starting.Wait();
            Thread.Sleep(50);
            Assert.False(Volatile.Read(ref entered));

            documentLock.ExitOwnerAppend();
            Assert.True(SpinWait.SpinUntil(() => other.IsCompleted, TimeSpan.FromSeconds(30)));
            Assert.False(documentLock.TryEnterOwnerAppend());
            await other;
        }

        [Fact]
        public void TheMakingThreadCannotAppendInsideItsOwnRead() {
            using var documentLock = new ExcelDocumentLock();
            documentLock.EnterReadLock();
            Assert.False(documentLock.TryEnterOwnerAppend());
            documentLock.ExitReadLock();
            Assert.True(documentLock.TryEnterOwnerAppend());
            documentLock.ExitOwnerAppend();
        }
    }
}
