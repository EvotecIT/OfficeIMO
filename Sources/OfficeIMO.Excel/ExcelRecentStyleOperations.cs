namespace OfficeIMO.Excel {
    /// <summary>
    /// The style changes made for the last few distinct arguments, found again without building the change's full key.
    /// Entries are immutable and replaced whole, so concurrent use can only miss.
    /// </summary>
    internal sealed class ExcelRecentStyleOperations<TKey> where TKey : struct {
        private const int SlotBits = 7;
        private readonly Entry?[] _entries = new Entry?[1 << SlotBits];
        // Consecutive changes mostly repeat one argument.
        private Entry? _last;

        /// <summary>The change kept for <paramref name="key"/> while <paramref name="theme"/> was in use.</summary>
        internal bool TryGet(in TKey key, OfficeTheme? theme, out ExcelStyleOperation? operation) {
            if (_last is { } last && last.Matches(key, theme)) {
                operation = last.Operation;
                return true;
            }
            int slot = Slot(key);
            if (_entries[slot] is { } first && first.Matches(key, theme)) {
                _last = first;
                operation = first.Operation;
                return true;
            }
            if (_entries[slot ^ 1] is { } second && second.Matches(key, theme)) {
                _last = second;
                operation = second.Operation;
                return true;
            }
            operation = null;
            return false;
        }

        internal ExcelStyleOperation Keep(in TKey key, OfficeTheme? theme, ExcelStyleOperation operation) {
            int slot = Slot(key);
            // The entry it displaces moves to the slot's pair, which holds the older of the two.
            if (_entries[slot] is { } displaced) _entries[slot ^ 1] = displaced;
            _entries[slot] = new Entry(key, theme, operation);
            return operation;
        }

        private static int Slot(in TKey key) =>
            (int)(unchecked((uint)EqualityComparer<TKey>.Default.GetHashCode(key) * 0x9E3779B1U) >> (32 - SlotBits));

        private sealed class Entry {
            private readonly TKey _key;
            private readonly OfficeTheme? _theme;

            internal Entry(in TKey key, OfficeTheme? theme, ExcelStyleOperation operation) {
                _key = key;
                _theme = theme;
                Operation = operation;
            }

            internal ExcelStyleOperation Operation { get; }

            internal bool Matches(in TKey key, OfficeTheme? theme) =>
                ReferenceEquals(_theme, theme) && EqualityComparer<TKey>.Default.Equals(_key, key);
        }
    }
}
