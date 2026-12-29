namespace OfficeIMO.Excel {
    internal static class Locking {
        private static readonly AsyncLocal<bool> _noLockScope = new();

        public static IDisposable EnterNoLockScope() {
            var prev = _noLockScope.Value;
            _noLockScopeOpened = true;
            _noLockScope.Value = true;
            return new Scope(() => _noLockScope.Value = prev);
        }

        // Every cell write asks, few programs ever open a scope, and reading the flowing value costs more than the answer.
        private static volatile bool _noLockScopeOpened;

        public static bool IsNoLock => _noLockScopeOpened && _noLockScope.Value;

        private sealed class Scope : IDisposable {
            private readonly Action _onDispose;
            public Scope(Action onDispose) => _onDispose = onDispose;
            public void Dispose() => _onDispose();
        }

        /// <summary>
        /// Enters the workbook read lock for a read of worksheet cells, so no writer changes them meanwhile. A thread that
        /// already holds the lock in any mode, or has opted out of locking, reads under what it holds: the lock allows no
        /// recursion. Take it outside any monitor a reader can wait on, and never ask for the write lock inside it.
        /// </summary>
        public static ReadScope EnterRead(ReaderWriterLockSlim lck) {
            if (lck.IsWriteLockHeld || lck.IsUpgradeableReadLockHeld || lck.IsReadLockHeld || IsNoLock) return default;
            lck.EnterReadLock();
            return new ReadScope(lck);
        }

        /// <summary>The read lock <see cref="EnterRead"/> took, if any; disposing it leaves the lock.</summary>
        internal readonly struct ReadScope : IDisposable {
            private readonly ReaderWriterLockSlim? _taken;

            internal ReadScope(ReaderWriterLockSlim taken) => _taken = taken;

            /// <summary>Whether this scope entered the read lock itself.</summary>
            internal bool Taken => _taken != null;

            public void Dispose() => _taken?.ExitReadLock();
        }

        /// <summary>Serialize the short apply-to-DOM stage only.</summary>
        public static void ExecuteWrite(ReaderWriterLockSlim? lck, Action apply) {
            if (IsNoLock || lck is null || lck.IsWriteLockHeld) {
                apply();
                return;
            }

            lck.EnterWriteLock();
            try {
                apply();
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <summary>Serialize the short apply-to-DOM stage only, passing state so a hot caller needs no closure.</summary>
        public static void ExecuteWrite<TState>(ReaderWriterLockSlim? lck, TState state, Action<TState> apply) {
            if (IsNoLock || lck is null || lck.IsWriteLockHeld) {
                apply(state);
                return;
            }

            lck.EnterWriteLock();
            try {
                apply(state);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <summary>Serialize the short apply-to-DOM stage only with return value.</summary>
        public static T ExecuteWrite<T>(ReaderWriterLockSlim? lck, Func<T> apply) {
            if (IsNoLock || lck is null || lck.IsWriteLockHeld) {
                return apply();
            }

            lck.EnterWriteLock();
            try {
                return apply();
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <summary>
        /// Execute a read of the package model with optional locking. Reading a part the package has not loaded yet
        /// reads the package stream and fills the part, which two readers can't do at once, so these reads take the
        /// upgradeable lock: one at a time, beside plain readers, and still able to upgrade to a write.
        /// </summary>
        public static T ExecuteRead<T>(ReaderWriterLockSlim? lck, Func<T> read) {
            if (IsNoLock || lck is null || lck.IsWriteLockHeld || lck.IsReadLockHeld || lck.IsUpgradeableReadLockHeld) {
                return read();
            }

            lck.EnterUpgradeableReadLock();
            try {
                return read();
            } finally {
                lck.ExitUpgradeableReadLock();
            }
        }

        /// <summary>Execute a read of the package model with optional locking, one reader at a time.</summary>
        public static void ExecuteRead(ReaderWriterLockSlim? lck, Action read) {
            if (IsNoLock || lck is null || lck.IsWriteLockHeld || lck.IsReadLockHeld || lck.IsUpgradeableReadLockHeld) {
                read();
                return;
            }

            lck.EnterUpgradeableReadLock();
            try {
                read();
            } finally {
                lck.ExitUpgradeableReadLock();
            }
        }

    }
}
