namespace OfficeIMO.Word.LegacyDoc.Write {
    /// <summary>
    /// The source elements the native DOC writer is walking, innermost last, while a save that leaves out content it
    /// can't encode is in progress on this thread. Element enumerators add the element they are on; a refusal reads the
    /// stack before it unwinds, so the save knows which element the refusal is about.
    /// </summary>
    internal sealed class LegacyDocWriteTrace : IDisposable {
        [ThreadStatic] private static LegacyDocWriteTrace? t_active;

        private readonly LegacyDocWriteTrace? _outer;
        private readonly Dictionary<Exception, LegacyDocElement[]> _captured = new(ReferenceEqualityComparer.Instance);
        private LegacyDocElement[] _stack = new LegacyDocElement[32];
        private int _count;

        private LegacyDocWriteTrace() {
            _outer = t_active;
            t_active = this;
        }

        internal static LegacyDocWriteTrace Begin() => new();

        /// <summary>Takes a slot for an enumerator, or -1 when no trace is active.</summary>
        internal static int Push() {
            LegacyDocWriteTrace? trace = t_active;
            if (trace == null) return -1;
            if (trace._count == trace._stack.Length) Array.Resize(ref trace._stack, trace._count * 2);
            trace._stack[trace._count] = LegacyDocElement.None;
            return trace._count++;
        }

        /// <summary>Records the element an enumerator moved to.</summary>
        internal static void Set(int slot, LegacyDocElement element) {
            LegacyDocWriteTrace? trace = t_active;
            if (slot < 0 || trace == null || slot >= trace._count) return;
            trace._stack[slot] = element;
        }

        /// <summary>Releases an enumerator's slot and any slot taken after it.</summary>
        internal static void Pop(int slot) {
            LegacyDocWriteTrace? trace = t_active;
            if (slot < 0 || trace == null || slot >= trace._count) return;
            Array.Clear(trace._stack, slot, trace._count - slot);
            trace._count = slot;
        }

        /// <summary>Marks an element the writer works on outside an element enumerator, such as one read from a list.</summary>
        internal static Scope Enter(LegacyDocElement element) {
            int slot = Push();
            Set(slot, element);
            return new Scope(slot);
        }

        /// <summary>
        /// Keeps the elements in progress for a refusal before the stack unwinds. Use it as an exception filter; it
        /// never catches anything by itself.
        /// </summary>
        internal static bool Capture(Exception exception) {
            LegacyDocWriteTrace? trace = t_active;
            if (trace == null || trace._captured.ContainsKey(exception)) return true;
            var elements = new List<LegacyDocElement>(trace._count);
            for (int index = 0; index < trace._count; index++) {
                if (trace._stack[index].Exists) elements.Add(trace._stack[index]);
            }
            trace._captured[exception] = elements.ToArray();
            return true;
        }

        /// <summary>The elements in progress when the innermost refusal in the exception chain was raised, innermost last.</summary>
        internal IReadOnlyList<LegacyDocElement> ElementsFor(Exception exception) {
            IReadOnlyList<LegacyDocElement> found = Array.Empty<LegacyDocElement>();
            for (Exception? current = exception; current != null; current = current.InnerException) {
                if (_captured.TryGetValue(current, out LegacyDocElement[]? elements) && elements.Length > 0) found = elements;
            }
            return found;
        }

        /// <summary>Forgets what one attempt captured, before the next attempt starts.</summary>
        internal void Reset() {
            _captured.Clear();
            Array.Clear(_stack, 0, _count);
            _count = 0;
        }

        public void Dispose() => t_active = _outer;

        internal readonly struct Scope : IDisposable {
            private readonly int _slot;

            internal Scope(int slot) => _slot = slot;

            public void Dispose() => Pop(_slot);
        }

        private sealed class ReferenceEqualityComparer : IEqualityComparer<Exception> {
            internal static readonly ReferenceEqualityComparer Instance = new();

            public bool Equals(Exception? x, Exception? y) => ReferenceEquals(x, y);

            public int GetHashCode(Exception obj) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj);
        }
    }
}
