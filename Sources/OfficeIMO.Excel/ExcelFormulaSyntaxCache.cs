namespace OfficeIMO.Excel {
    /// <summary>
    /// Formula syntax a workbook's calculation passes reuse: function calls, argument lists, compiled scalar
    /// expressions and reference coordinates, each keyed by the exact text it was parsed from. Every entry is
    /// determined by its text alone, so an edited formula, being new text, is parsed afresh and an old entry is never
    /// wrong, only unused.
    /// A pass installs the cache for its thread while it holds the workbook's write lock; evaluation outside a pass
    /// parses as before. The cache is cleared once it holds too much text, so a long-lived workbook stays bounded.
    /// </summary>
    internal sealed class ExcelFormulaSyntaxCache {
        private const int MaxEntries = 524288;
        private const long MaximumKeyCharacters = 8L * 1024 * 1024;

        [ThreadStatic]
        private static ExcelFormulaSyntaxCache? _current;

        private readonly Dictionary<string, Entry> _texts = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _shapes = new(StringComparer.Ordinal);
        // Cells of one shape ask about the same string instances over and over, so an instance finds its entry again
        // without hashing its characters. A slot another instance took only costs the dictionary lookup.
        private readonly (string? Text, Entry? Entry)[] _instances = new (string?, Entry?)[1024];
        private char[] _shapeBuffer = new char[256];
        private long _keyCharacters;

        /// <summary>The cache installed for the calling thread's calculation pass, if one is running.</summary>
        internal static ExcelFormulaSyntaxCache? Current => _current;

        /// <summary>Installs this cache for the calling thread until the returned scope is disposed.</summary>
        internal Scope Enter() {
            ExcelFormulaSyntaxCache? previous = _current;
            _current = this;
            return new Scope(previous);
        }

        /// <summary>What is known about one text; each part is filled in when it is first asked for.</summary>
        internal sealed class Entry {
            /// <summary>The text as a function call, or null when <see cref="HasCall"/> records that it is none.</summary>
            internal ExcelFormulaFunctionCallSyntax? Call;
            internal bool HasCall;
            /// <summary>The text as an argument list, without and with its empty arguments.</summary>
            internal string[]? Arguments, ArgumentsWithEmpty;
            /// <summary>The compiled scalar expression, or null when <see cref="HasScalar"/> records that the compiler does not accept the text.</summary>
            internal object? Scalar;
            internal bool HasScalar;
            /// <summary>The expression compiled for array evaluation, which also accepts array constants as operands.</summary>
            internal object? Array;
            internal bool HasArray;
            internal System.Runtime.CompilerServices.StrongBox<ExcelSheet.FormulaReferenceSyntax>? Reference;
        }

        /// <summary>The entry of a text, new when the text has not been seen.</summary>
        internal Entry Get(string text) {
            ref (string? Text, Entry? Entry) slot = ref _instances[System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(text) & (_instances.Length - 1)];
            if (ReferenceEquals(slot.Text, text)) return slot.Entry!;
            if (!_texts.TryGetValue(text, out Entry? entry)) {
                Reserve(text);
                _texts.Add(text, entry = new Entry());
            }
            slot = (text, entry);
            return entry;
        }

        /// <summary>
        /// The text a formula cell evaluates: its relative shape (see <see cref="ExcelFormulaShape"/>), one instance per
        /// shape, so every cell of the shape reuses the syntax parsed from it. A formula without a relative reference,
        /// or with anything a shape does not read the same way, is its own text.
        /// </summary>
        internal string GetShape(string formula, int row, int column) {
            if (!ExcelFormulaShape.TryEncode(formula, row, column, ref _shapeBuffer, out int length)) return formula;
#if NET9_0_OR_GREATER
            if (_shapes.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(_shapeBuffer.AsSpan(0, length), out string? shape)) return shape;
            shape = new string(_shapeBuffer, 0, length);
#else
            string shape = new string(_shapeBuffer, 0, length);
            if (_shapes.TryGetValue(shape, out string? existing)) return existing;
#endif
            Reserve(shape);
            _shapes[shape] = shape;
            return shape;
        }

        private void Reserve(string text) {
            if (_texts.Count + _shapes.Count >= MaxEntries || _keyCharacters + text.Length > MaximumKeyCharacters) {
                _texts.Clear();
                _shapes.Clear();
                Array.Clear(_instances, 0, _instances.Length);
                _keyCharacters = 0;
            }
            _keyCharacters += text.Length;
        }

        internal readonly struct Scope : IDisposable {
            private readonly ExcelFormulaSyntaxCache? _previous;

            internal Scope(ExcelFormulaSyntaxCache? previous) {
                _previous = previous;
            }

            public void Dispose() {
                _current = _previous;
            }
        }
    }

    public partial class ExcelDocument {
        private ExcelFormulaSyntaxCache? _formulaSyntaxCache;

        /// <summary>Formula syntax kept across this workbook's calculation passes; use it only under the write lock.</summary>
        internal ExcelFormulaSyntaxCache FormulaSyntaxCache => _formulaSyntaxCache ??= new ExcelFormulaSyntaxCache();
    }
}
