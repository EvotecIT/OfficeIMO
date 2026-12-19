using System.Collections;

namespace OfficeIMO.Yaml;

/// <summary>
/// A depth-first, document-order walk over a node and everything below it, returned by <see cref="YamlNode.Descendants()"/>.
/// <c>foreach</c> over it allocates nothing per node: the pending nodes live on one pooled stack that the enumerator
/// returns when it is disposed.
/// </summary>
public readonly struct YamlNodeWalk : IEnumerable<YamlNode> {
    private readonly YamlNode _root;

    internal YamlNodeWalk(YamlNode root) => _root = root;

    /// <summary>Returns the enumerator.</summary>
    public Enumerator GetEnumerator() => new Enumerator(_root);

    IEnumerator<YamlNode> IEnumerable<YamlNode>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>Enumerates the walk. Dispose it (as <c>foreach</c> does) to return its pooled stack.</summary>
    public struct Enumerator : IEnumerator<YamlNode> {
        private readonly YamlNode _root;
        private struct Frame {
            public YamlNode Parent;
            public int Next;
        }

        private Frame[]? _stack;
        private int _count;
        private YamlNode? _current;

        internal Enumerator(YamlNode root) {
            _root = root;
            _stack = null;
            _count = -1;
            _current = null;
        }

        /// <inheritdoc />
        public YamlNode Current => _current!;

        object IEnumerator.Current => Current;

        /// <inheritdoc />
        public bool MoveNext() => MoveNext(null);

        internal bool MoveNext(YamlRecordKind? kind) {
            if (_count < 0) {
                _count = 0;
                _current = _root;
                return _current != null;
            }

            // Defer creating children until the caller requests them. A path search
            // that stops at the first match need not load the rest of a wide tree.
            if (_current is YamlMapping or YamlSequence) {
                Reserve(1);
                _stack![_count++] = new Frame { Parent = _current };
            }
            while (_count > 0) {
                ref Frame frame = ref _stack![_count - 1];
                int index = frame.Next++;
                if (frame.Parent is YamlMapping mapping && index / 2 < mapping._count) {
                    if (kind.HasValue && (index & 1) == 0 && !mapping.IsLoaded(index / 2) &&
                        System.Threading.Volatile.Read(ref mapping._slots) is { } keys &&
                        mapping._part!._table is { } table &&
                        !table.MayContain(table.KeyRecord(mapping, keys, index / 2), kind.Value, pair: true)) {
                        frame.Next++; // Skip the key and its value together.
                        continue;
                    }
                    var entry = mapping.EntryAt(index / 2);
                    _current = (index & 1) == 0 ? entry.Key : entry.Value;
                    return true;
                }
                if (frame.Parent is YamlSequence sequence && index < sequence._count) {
                    if (kind.HasValue && !sequence.IsLoaded(index) &&
                        System.Threading.Volatile.Read(ref sequence._slots) is { } items &&
                        sequence._part!._table is { } table &&
                        !table.MayContain(table.ItemRecord(sequence, items, index), kind.Value, pair: false)) continue;
                    _current = sequence.ItemAt(index);
                    return true;
                }
                frame = default;
                _count--;
            }
            _current = null;
            return false;
        }

        /// <inheritdoc />
        public void Reset() {
            Dispose();
            _count = -1;
        }

        /// <inheritdoc />
        public void Dispose() {
            _current = null;
            if (_stack is null) return;
            Array.Clear(_stack, 0, Math.Max(_count, 0));
            ArrayPool<Frame>.Shared.Return(_stack);
            _stack = null;
            _count = 0;
        }

        private void Reserve(int extra) {
            _stack ??= ArrayPool<Frame>.Shared.Rent(16);
            if (_count + extra <= _stack!.Length) return;
            Frame[] larger = ArrayPool<Frame>.Shared.Rent(Math.Max(_stack.Length * 2, _count + extra));
            Array.Copy(_stack, larger, _count);
            Array.Clear(_stack, 0, _count);
            ArrayPool<Frame>.Shared.Return(_stack);
            _stack = larger;
        }
    }
}
