using System.Text;

namespace OfficeIMO.Excel {
    internal sealed partial class SharedStringCache {
        private readonly struct AsciiTextEntry {
            internal AsciiTextEntry(int offset, int length) {
                Offset = offset;
                Length = length;
            }

            internal int Offset { get; }
            internal int Length { get; }
        }

        /// <summary>
        /// Owns a fully validated table buffer. Only requested UTF-16 strings are decoded;
        /// borrowed UTF-8 text uses the canonical ASCII bytes until the workbook closes.
        /// </summary>
        private sealed class IndexedAsciiItems : IDisposable {
            private const int TextPageShift = 10;
            private const int TextPageSize = 1 << TextPageShift;
            private readonly OpenXmlPooledPartStream _stream;
            private readonly byte[] _bytes;
            private readonly List<AsciiTextEntry> _entries;
            // Text of rich items with several runs, joined; their entries hold the complemented offset here.
            private readonly byte[]? _richText;
            private readonly object _textLock = new object();
            private string?[]?[]? _textPages;
            private int _disposed;

            internal IndexedAsciiItems(OpenXmlPooledPartStream stream, byte[] bytes, List<AsciiTextEntry> entries, byte[]? richText) {
                _stream = stream;
                _bytes = bytes;
                _entries = entries;
                _richText = richText;
            }

            internal int Count => _entries.Count;

            internal string? Get(int index) {
                if ((uint)index >= (uint)_entries.Count) return null;
                int pageIndex = index >> TextPageShift;
                string?[]?[]? pages = Volatile.Read(ref _textPages);
                string?[] text = (pages == null ? null : Volatile.Read(ref pages[pageIndex]))
                    ?? InitializeTextPage(pageIndex);
                int pageOffset = index & (TextPageSize - 1);
                string? value = Volatile.Read(ref text[pageOffset]);
                if (value != null) return value;
                AsciiTextEntry entry = _entries[index];
                value = entry.Offset >= 0
                    ? Encoding.ASCII.GetString(_bytes, entry.Offset, entry.Length)
                    : Encoding.ASCII.GetString(_richText!, ~entry.Offset, entry.Length);
                return Interlocked.CompareExchange(ref text[pageOffset], value, null) ?? value;
            }

            internal bool TryGetUtf8(int index, out ArraySegment<byte> value) {
                if ((uint)index >= (uint)_entries.Count) {
                    value = default;
                    return false;
                }
                AsciiTextEntry entry = _entries[index];
                value = entry.Offset >= 0
                    ? new ArraySegment<byte>(_bytes, entry.Offset, entry.Length)
                    : new ArraySegment<byte>(_richText!, ~entry.Offset, entry.Length);
                return true;
            }

            // Materializing a few strings should not allocate slots for the complete table.
            private string?[] InitializeTextPage(int pageIndex) {
                lock (_textLock) {
                    string?[]?[]? pages = Volatile.Read(ref _textPages);
                    if (pages == null) {
                        int pageCount = ((_entries.Count - 1) >> TextPageShift) + 1;
                        pages = new string?[pageCount][];
                        Volatile.Write(ref _textPages, pages);
                    }
                    string?[]? text = Volatile.Read(ref pages[pageIndex]);
                    if (text == null) {
                        text = System.Buffers.ArrayPool<string?>.Shared.Rent(TextPageSize);
                        // A leftover string from an earlier renter would be returned as this table's text.
                        Array.Clear(text, 0, TextPageSize);
                        Volatile.Write(ref pages[pageIndex], text);
                    }
                    return text;
                }
            }

            private void ReturnTextPages() {
                lock (_textLock) {
                    string?[]?[]? pages = _textPages;
                    if (pages == null) return;
                    for (int index = 0; index < pages.Length; index++) {
                        string?[]? text = pages[index];
                        if (text == null) continue;
                        pages[index] = null;
                        // Only this many slots are ever used, whatever length the pool handed out.
                        Array.Clear(text, 0, TextPageSize);
                        System.Buffers.ArrayPool<string?>.Shared.Return(text);
                    }
                }
            }

            public void Dispose() {
                if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
                try {
                    _stream.Dispose();
                } finally {
                    IndexedAsciiEntryPool.Return(_entries);
                    if (_richText != null) System.Buffers.ArrayPool<byte>.Shared.Return(_richText);
                    ReturnTextPages();
                }
            }
        }
    }
}
