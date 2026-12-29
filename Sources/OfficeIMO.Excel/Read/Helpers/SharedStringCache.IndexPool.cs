namespace OfficeIMO.Excel {
    internal sealed partial class SharedStringCache {
        /// <summary>
        /// Reuses one private text index after its workbook closes. Entry storage has
        /// no text references, and retained capacity is bounded to 2 MiB of payload.
        /// Other sizes and simultaneous readers keep independently allocated lists.
        /// </summary>
        private static class IndexEntryPool {
            private const int MinimumRetainedCapacity = 8192;
            private const int MaximumRetainedCapacity = 262144;
            private static readonly object Sync = new object();
            private static List<TextEntry>? _retained;

            internal static List<TextEntry> Rent(int minimumCapacity) {
                if (minimumCapacity >= MinimumRetainedCapacity
                    && minimumCapacity <= MaximumRetainedCapacity) {
                    lock (Sync) {
                        List<TextEntry>? retained = _retained;
                        if (retained != null && retained.Capacity >= minimumCapacity
                            && retained.Capacity <= (long)minimumCapacity * 2) {
                            _retained = null;
                            return retained;
                        }
                    }
                }

                // A cold read preserves the scanner's exact bounded capacity.
                return new List<TextEntry>(minimumCapacity);
            }

            internal static void Return(List<TextEntry> entries, bool retain = true) {
                // Reset the actual count. Every visible entry is overwritten by the
                // next scan; offset/length values contain no workbook text references.
                entries.Clear();
                if (!retain || entries.Capacity < MinimumRetainedCapacity
                    || entries.Capacity > MaximumRetainedCapacity) return;

                lock (Sync) {
                    // One slot follows the most recently completed eligible read.
                    _retained = entries;
                }
            }
        }
    }
}
