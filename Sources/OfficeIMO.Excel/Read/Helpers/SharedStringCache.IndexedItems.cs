using System.Text;

namespace OfficeIMO.Excel {
    internal sealed partial class SharedStringCache {
        private readonly struct TextEntry {
            internal TextEntry(int offset, int length) {
                Offset = offset;
                Length = length;
            }

            internal int Offset { get; }
            internal int Length { get; }
        }

        /// <summary>
        /// Owns a fully validated table buffer. Only requested UTF-16 strings are decoded;
        /// borrowed UTF-8 text uses the validated bytes until the workbook closes.
        /// </summary>
        private sealed class IndexedItems : IDisposable {
            private const int TextPageShift = 10;
            private const int TextPageSize = 1 << TextPageShift;
            private readonly OpenXmlPooledPartStream _stream;
            private readonly byte[] _bytes;
            private readonly List<TextEntry> _entries;
            // Text the part doesn't hold in one piece: joined runs and decoded escapes. Its entries hold the complemented offset.
            private readonly byte[]? _composedText;
            private readonly bool _ascii; // Of the part, not of the composed text.
            // Every string of a large table whose items are mostly used once would otherwise stay in memory until the workbook closes.
            private readonly bool _keepText;
            private readonly object _textLock = new object();
            private string?[]?[]? _textPages;
            private int _disposed;

            internal IndexedItems(OpenXmlPooledPartStream stream, byte[] bytes, List<TextEntry> entries, byte[]? composedText, bool ascii, bool keepText) {
                _stream = stream;
                _bytes = bytes;
                _entries = entries;
                _composedText = composedText;
                _ascii = ascii;
                _keepText = keepText;
            }

            internal int Count => _entries.Count;

            internal string? Get(int index) {
                if ((uint)index >= (uint)_entries.Count) return null;
                if (!_keepText) return Decode(_entries[index]);
                int pageIndex = index >> TextPageShift;
                string?[]?[]? pages = Volatile.Read(ref _textPages);
                string?[] text = (pages == null ? null : Volatile.Read(ref pages[pageIndex]))
                    ?? InitializeTextPage(pageIndex);
                int pageOffset = index & (TextPageSize - 1);
                string? value = Volatile.Read(ref text[pageOffset]);
                if (value != null) return value;
                value = Decode(_entries[index]);
                return Interlocked.CompareExchange(ref text[pageOffset], value, null) ?? value;
            }

            private string Decode(TextEntry entry) {
                if (entry.Offset < 0) return Encoding.UTF8.GetString(_composedText!, ~entry.Offset, entry.Length);
                // ASCII needs no counting pass before the characters are written.
                return (_ascii ? Encoding.ASCII : Encoding.UTF8).GetString(_bytes, entry.Offset, entry.Length);
            }

            internal bool TryGetUtf8(int index, out ArraySegment<byte> value) {
                if ((uint)index >= (uint)_entries.Count) {
                    value = default;
                    return false;
                }
                TextEntry entry = _entries[index];
                value = entry.Offset >= 0
                    ? new ArraySegment<byte>(_bytes, entry.Offset, entry.Length)
                    : new ArraySegment<byte>(_composedText!, ~entry.Offset, entry.Length);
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
                        int pageLength = Math.Min(TextPageSize, _entries.Count - (pageIndex << TextPageShift));
                        text = new string?[pageLength];
                        Volatile.Write(ref pages[pageIndex], text);
                    }
                    return text;
                }
            }

            public void Dispose() {
                if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
                try {
                    _stream.Dispose();
                } finally {
                    IndexEntryPool.Return(_entries);
                    if (_composedText != null) System.Buffers.ArrayPool<byte>.Shared.Return(_composedText);
                }
            }
        }
    }
}
