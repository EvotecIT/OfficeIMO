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

        private readonly Dictionary<string, ExcelFormulaFunctionCallSyntax?> _calls = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string[]> _arguments = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string[]> _argumentsWithEmpty = new(StringComparer.Ordinal);
        private readonly Dictionary<string, object?> _scalars = new(StringComparer.Ordinal);
        private readonly Dictionary<string, object?> _arrays = new(StringComparer.Ordinal);
        private readonly Dictionary<string, ExcelSheet.FormulaReferenceSyntax> _references = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _shapes = new(StringComparer.Ordinal);
        private char[] _shapeBuffer = new char[256];
        private int _entries;
        private long _keyCharacters;

        /// <summary>The cache installed for the calling thread's calculation pass, if one is running.</summary>
        internal static ExcelFormulaSyntaxCache? Current => _current;

        /// <summary>Installs this cache for the calling thread until the returned scope is disposed.</summary>
        internal Scope Enter() {
            ExcelFormulaSyntaxCache? previous = _current;
            _current = this;
            return new Scope(previous);
        }

        internal bool TryGetCall(string text, out ExcelFormulaFunctionCallSyntax? call) => _calls.TryGetValue(text, out call);

        internal void AddCall(string text, ExcelFormulaFunctionCallSyntax? call) {
            Reserve(text);
            _calls[text] = call;
        }

        internal bool TryGetArguments(string text, bool preserveEmpty, out string[] arguments) =>
            (preserveEmpty ? _argumentsWithEmpty : _arguments).TryGetValue(text, out arguments!);

        internal void AddArguments(string text, bool preserveEmpty, string[] arguments) {
            Reserve(text);
            (preserveEmpty ? _argumentsWithEmpty : _arguments)[text] = arguments;
        }

        /// <summary>Compiled scalar expressions; a null entry records text the compiler does not accept.</summary>
        internal bool TryGetScalar(string text, out object? compiled) => _scalars.TryGetValue(text, out compiled);

        internal void AddScalar(string text, object? compiled) {
            Reserve(text);
            _scalars[text] = compiled;
        }

        /// <summary>Expressions compiled for array evaluation, which also accept array constants as operands.</summary>
        internal bool TryGetArray(string text, out object? compiled) => _arrays.TryGetValue(text, out compiled);

        internal void AddArray(string text, object? compiled) {
            Reserve(text);
            _arrays[text] = compiled;
        }

        internal bool TryGetReference(string text, out ExcelSheet.FormulaReferenceSyntax syntax) => _references.TryGetValue(text, out syntax);

        internal void AddReference(string text, ExcelSheet.FormulaReferenceSyntax syntax) {
            Reserve(text);
            _references[text] = syntax;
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
            if (_entries >= MaxEntries || _keyCharacters + text.Length > MaximumKeyCharacters) {
                _calls.Clear();
                _arguments.Clear();
                _argumentsWithEmpty.Clear();
                _scalars.Clear();
                _arrays.Clear();
                _references.Clear();
                _shapes.Clear();
                _entries = 0;
                _keyCharacters = 0;
            }
            _entries++;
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
