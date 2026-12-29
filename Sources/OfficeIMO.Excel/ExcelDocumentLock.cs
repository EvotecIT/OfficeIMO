namespace OfficeIMO.Excel;

/// <summary>
/// The workbook's reader-writer lock, without recursion. The thread that created it can append cells without entering it
/// for as long as no other thread has entered it, which is how nearly every workbook is written. The first other thread
/// to enter ends that for good, and every change then takes the lock.
/// </summary>
internal sealed class ExcelDocumentLock : IDisposable {
    private const int Idle = 0;
    private const int Appending = 1;
    private const int Shared = 2;

    private readonly ReaderWriterLockSlim _lock = new();
    private readonly int _ownerThreadId = Environment.CurrentManagedThreadId;
    private int _ownerState;

    internal bool IsReadLockHeld => _lock.IsReadLockHeld;

    internal bool IsUpgradeableReadLockHeld => _lock.IsUpgradeableReadLockHeld;

    internal bool IsWriteLockHeld => _lock.IsWriteLockHeld;

    internal int WaitingReadCount => _lock.WaitingReadCount;

    internal int WaitingUpgradeCount => _lock.WaitingUpgradeCount;

    internal int WaitingWriteCount => _lock.WaitingWriteCount;

    /// <summary>
    /// Starts one append by the creating thread, which keeps other threads out until <see cref="ExitOwnerAppend"/>. False
    /// when the lock is needed: on another thread, once another thread has entered, or inside a read, whose cells must
    /// not change. Code between the two calls must not enter this lock or run callers' code.
    /// </summary>
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    internal bool TryEnterOwnerAppend() =>
        _ownerThreadId == Environment.CurrentManagedThreadId
        && _lock.CurrentReadCount == 0
        && Interlocked.CompareExchange(ref _ownerState, Appending, Idle) == Idle;

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    internal void ExitOwnerAppend() => Volatile.Write(ref _ownerState, Idle);

    internal void EnterReadLock() {
        ShareWithOtherThreads();
        _lock.EnterReadLock();
    }

    internal void ExitReadLock() => _lock.ExitReadLock();

    internal void EnterUpgradeableReadLock() {
        ShareWithOtherThreads();
        _lock.EnterUpgradeableReadLock();
    }

    internal void ExitUpgradeableReadLock() => _lock.ExitUpgradeableReadLock();

    internal void EnterWriteLock() {
        ShareWithOtherThreads();
        _lock.EnterWriteLock();
    }

    internal bool TryEnterWriteLock(int millisecondsTimeout) {
        ShareWithOtherThreads();
        return _lock.TryEnterWriteLock(millisecondsTimeout);
    }

    internal void ExitWriteLock() => _lock.ExitWriteLock();

    public void Dispose() => _lock.Dispose();

    // The creating thread never appends while it enters the lock, so only other threads end its exclusive use. One append
    // takes nanoseconds; the spin waits for it.
    private void ShareWithOtherThreads() {
        if (_ownerThreadId == Environment.CurrentManagedThreadId || Volatile.Read(ref _ownerState) == Shared) return;
        var spin = new SpinWait();
        while (Interlocked.CompareExchange(ref _ownerState, Shared, Idle) == Appending) spin.SpinOnce();
    }
}
