namespace OfficeIMO.Excel {
    internal sealed partial class SharedStringCache {
        private const int MaximumScanHelpers = 3;

        /// <summary>The threads a table may use beside the reader's own, which counts towards the caller's limit.</summary>
        internal static int GetScanHelperLimit(ExcelExecutionPolicy execution) =>
            !execution.AllowsBackgroundProcessing ? 0
            : execution.MaxDegreeOfParallelism is int maximumDegree ? Math.Min(MaximumScanHelpers, maximumDegree - 1) : MaximumScanHelpers;

        /// <summary>
        /// Indexes a large table while its part is still being inflated: finished ranges of items go to pool threads,
        /// and the inflating thread takes the rest. Every range gets the checks a single scan makes, and a range that
        /// starts and ends between items is accepted exactly when the single scan would accept those items.
        /// </summary>
        private sealed class OverlappedScan : OpenXmlPartProgress {
            // Smaller tables are read about as fast on one thread and need no other one to start.
            private const int MinimumPartBytes = 1024 * 1024;
            private const int RangeBytes = 512 * 1024;
            private readonly SharedStringCache _owner;
            private readonly List<(TableScan Scan, ExcelBackgroundWork<bool> Work)> _ranges = new();
            private TableHeader _header;
            private byte[]? _bytes;
            private bool _declined;
            private int _next;
            private int _searched;
            private int _helpers;
            private int _running;

            internal OverlappedScan(SharedStringCache owner) => _owner = owner;

            internal bool Holds(byte[] bytes) => ReferenceEquals(_bytes, bytes);

            internal override void Written(byte[] buffer, int written, int total) {
                if (_declined) return;
                if (_bytes == null) {
                    if (total < MinimumPartBytes || !TryReadTableHeader(buffer, written, out _header)
                        || (_helpers = ExcelParallelReadBudget.Reserve(_owner._scanHelpers)) == 0) {
                        _declined = true;
                        return;
                    }
                    _bytes = buffer;
                    _next = _header.Position;
                }
                while (written - _next >= RangeBytes && Volatile.Read(ref _running) < _helpers) {
                    // A long item may span many calls, so bytes already searched are skipped, except for a closing tag they cut.
                    int end = FindLastItemEnd(buffer, Math.Max(_next, _searched - _header.PrefixLength - 4), written);
                    _searched = written;
                    if (end < 0) return;
                    var scan = new TableScan(_next, end, isLast: false);
                    Interlocked.Increment(ref _running);
                    _ranges.Add((scan, new ExcelBackgroundWork<bool>(() => {
                        try {
                            return Scan(scan);
                        } finally {
                            Interlocked.Decrement(ref _running);
                        }
                    })));
                    _next = end;
                }
            }

            private bool Scan(TableScan scan) =>
                // Short text takes about thirty bytes with its markup; longer lists grow.
                _owner.TryScan(_bytes!, _header, scan, (scan.End - scan.Start) / 32);

            private int FindLastItemEnd(byte[] buffer, int start, int end) {
                int prefixLength = _header.PrefixLength;
                ReadOnlySpan<byte> text = buffer.AsSpan(start, end - start);
                while (true) {
                    int close = text.LastIndexOf("si>"u8);
                    if (close < 0) return -1;
                    int tag = start + close - prefixLength - 2;
                    if (tag >= start && buffer[tag] == (byte)'<' && buffer[tag + 1] == (byte)'/'
                        && buffer.AsSpan(tag + 2, prefixLength).SequenceEqual(buffer.AsSpan(_header.PrefixStart, prefixLength))) {
                        return start + close + 3;
                    }
                    text = text.Slice(0, close);
                }
            }

            /// <summary>Scans what is left and joins the ranges once the whole part has been inflated and checked.</summary>
            internal bool TryFinish(OpenXmlPooledPartStream stream, int length, out IndexedItems? items) {
                items = null;
                var last = new TableScan(_next, length, isLast: true);
                try {
                    bool valid = Scan(last);
                    foreach ((_, ExcelBackgroundWork<bool> work) in _ranges) {
                        if (!valid) return false;
                        valid = work.GetResult();
                    }
                    if (!valid) return false;
                    var scans = new List<TableScan>(_ranges.Count + 1);
                    foreach ((TableScan scan, _) in _ranges) scans.Add(scan);
                    scans.Add(last);
                    items = _owner.CreateIndexedItems(stream, _bytes!, _header, scans);
                    return items != null;
                } finally {
                    last.Return();
                    Stop();
                }
            }

            /// <summary>Waits for ranges still being scanned, so the part's buffer can be reused.</summary>
            internal override void Stop() {
                foreach ((TableScan scan, ExcelBackgroundWork<bool> work) in _ranges) {
                    work.Join();
                    scan.Return();
                }
                _ranges.Clear();
                ExcelParallelReadBudget.Release(_helpers);
                _helpers = 0;
                _bytes = null;
                _declined = true;
            }
        }
    }
}
