namespace OfficeIMO.AsciiDoc;

/// <summary>Behavior when attribute substitution encounters an unset name.</summary>
public enum AsciiDocUndefinedAttributeBehavior {
    /// <summary>Keep the original <c>{name}</c> reference.</summary>
    Preserve = 0,
    /// <summary>Remove the reference.</summary>
    Drop,
    /// <summary>Keep the reference and report an error.</summary>
    Error
}

/// <summary>Bounded attribute-reference substitution options.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocAttributeSubstitutionOptions {
    /// <summary>Maximum recursive expansion passes.</summary>
    public int MaxDepth { get; set; } = 32;

    /// <summary>Maximum produced character count.</summary>
    public int MaxOutputLength { get; set; } = 64 * 1024 * 1024;

    /// <summary>Unset reference behavior.</summary>
    public AsciiDocUndefinedAttributeBehavior UndefinedAttributeBehavior { get; set; } = AsciiDocUndefinedAttributeBehavior.Preserve;
}

/// <summary>Diagnostic emitted during explicit AsciiDoc evaluation.</summary>
internal sealed class AsciiDocEvaluationDiagnostic {
    internal AsciiDocEvaluationDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, int offset) {
        Code = code;
        Severity = severity;
        Message = message;
        Offset = offset;
    }

    /// <summary>Stable diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Diagnostic severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Human-readable message.</summary>
    public string Message { get; }

    /// <summary>UTF-16 offset in the evaluated input.</summary>
    public int Offset { get; }
}

/// <summary>Result of bounded attribute substitution.</summary>
internal sealed class AsciiDocAttributeSubstitutionResult {
    internal AsciiDocAttributeSubstitutionResult(string value, IReadOnlyList<AsciiDocEvaluationDiagnostic> diagnostics) {
        Value = value;
        Diagnostics = diagnostics;
    }

    /// <summary>Evaluated text.</summary>
    public string Value { get; }

    /// <summary>Cycles, missing values, and limit diagnostics.</summary>
    public IReadOnlyList<AsciiDocEvaluationDiagnostic> Diagnostics { get; }
}

/// <summary>Limits the text that attribute references add across one document. A short document can repeat a long value.</summary>
internal sealed class AsciiDocExpansionBudget {
    private const int DefaultMaximum = 64 * 1024 * 1024;
    private readonly int? _maxOutputLength;
    private long _remaining;
    private long _remainingWork;

    /// <param name="maxOutputLength">
    /// The caller's MaxOutputLength, or null where no option sets the limit. Values can be assigned without being written,
    /// so an option below the default does not lower the limit.
    /// </param>
    internal AsciiDocExpansionBudget(int? maxOutputLength = null) {
        _maxOutputLength = maxOutputLength;
        _remaining = Math.Max(DefaultMaximum, maxOutputLength ?? 0);
        _remainingWork = _remaining * 4L;
    }

    /// <summary>Counts the text read and copied to resolve references, which can add nothing to the document.</summary>
    internal void ChargeWork(long characters) {
        _remainingWork -= characters;
        if (_remainingWork < 0) throw Exceeded();
    }

    internal void Charge(int characters) {
        _remaining -= characters;
        if (_remaining < 0) throw Exceeded();
    }

    private Exception Exceeded() => _maxOutputLength is int limit
        ? AsciiDocDocument.Limit(nameof(AsciiDocProcessorOptions.MaxOutputLength),
            Math.Max(DefaultMaximum, limit), "Attribute references expand the document beyond MaxOutputLength.")
        : new InvalidDataException("Attribute references expand the AsciiDoc document by more than " + DefaultMaximum + " characters.");
}

/// <summary>Deterministic, bounded document attribute substitution.</summary>
internal static class AsciiDocAttributeSubstitutor {
    /// <summary>Substitutes <c>{name}</c> references using explicit attributes.</summary>
    public static AsciiDocAttributeSubstitutionResult Substitute(
        string value,
        AsciiDocDocumentAttributes attributes,
        AsciiDocAttributeSubstitutionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(value);
        ArgumentNullException.ThrowIfNull(attributes);
        options ??= new AsciiDocAttributeSubstitutionOptions();
        ValidateOptions(options);

        var diagnostics = new List<AsciiDocEvaluationDiagnostic>();
        var expansion = new Expansion(attributes, options, diagnostics);
        return new AsciiDocAttributeSubstitutionResult(expansion.Expand(value, 0, 0, out _), diagnostics);
    }

    /// <summary>What the expansion of a value depends on besides the attributes.</summary>
    private struct Dependencies {
        /// <summary>Levels of nested values below this one.</summary>
        internal int Height;

        /// <summary>A value was left as it is because it lies deeper than MaxDepth.</summary>
        internal bool Truncated;

        /// <summary>A reference was kept because it lies inside its own value, so the text depends on where the expansion started.</summary>
        internal bool Cyclic;

        internal void Include(Dependencies nested) {
            Height = Math.Max(Height, nested.Height + 1);
            Truncated |= nested.Truncated;
            Cyclic |= nested.Cyclic;
        }
    }

    private sealed class Expansion {
        private static readonly char[] SpecialCharacters = { '{', '\\' };
        private readonly AsciiDocDocumentAttributes _attributes;
        private readonly AsciiDocAttributeSubstitutionOptions _options;
        private readonly List<AsciiDocEvaluationDiagnostic> _diagnostics;
        private readonly AsciiDocExpansionBudget _budget;
        private readonly HashSet<string> _active = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // A stored value can repeat one unresolved name millions of times, so each value reports it once.
        private readonly HashSet<string> _reported = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // The values met inside one reference of the text. Values that refer to each other repeatedly are expanded once.
        private readonly Dictionary<string, (string Text, Dependencies Dependencies)> _expanded =
            new Dictionary<string, (string Text, Dependencies Dependencies)>(StringComparer.OrdinalIgnoreCase);

        internal Expansion(AsciiDocDocumentAttributes attributes, AsciiDocAttributeSubstitutionOptions options,
            List<AsciiDocEvaluationDiagnostic> diagnostics) {
            _attributes = attributes;
            _options = options;
            _diagnostics = diagnostics;
            _budget = attributes.Budget ?? new AsciiDocExpansionBudget(options.MaxOutputLength);
        }

        internal string Expand(string value, int depth, int baseOffset, out Dependencies dependencies) {
            dependencies = default;
            if (depth > _options.MaxDepth) {
                dependencies.Truncated = true;
                _diagnostics.Add(new AsciiDocEvaluationDiagnostic("ADOCEVAL003", OfficeDiagnosticSeverity.Error,
                    "Attribute expansion exceeded MaxDepth.", baseOffset));
                return value;
            }

            if (depth > 0) _budget.ChargeWork(value.Length + 16L);
            var output = new StringBuilder(value.Length);
            for (int index = 0; index < value.Length;) {
                int special = value.IndexOfAny(SpecialCharacters, index);
                if (special < 0) special = value.Length;
                if (special > index) {
                    output.Append(value, index, special - index);
                    EnforceLength(output, _options);
                    index = special;
                    continue;
                }
                if (value[index] == '\\') {
                    bool escapes = index + 1 < value.Length && value[index + 1] == '{';
                    output.Append(escapes ? '{' : '\\');
                    index += escapes ? 2 : 1;
                    continue;
                }
                int close = value.IndexOf('}', index + 1);
                if (close < 0) {
                    output.Append(value, index, value.Length - index);
                    break;
                }
                string name = value.Substring(index + 1, close - index - 1);
                if (!AsciiDocText.IsAttributeName(name)) {
                    output.Append(value, index, close - index + 1);
                } else if (!_attributes.TryGetValue(name, out string replacement)) {
                    HandleUndefined(output, value, index, close, name, _options, _diagnostics, depth == 0 ? null : _reported, baseOffset);
                } else if (_active.Contains(name)) {
                    dependencies.Cyclic = true;
                    if (_reported.Add(name)) {
                        _diagnostics.Add(new AsciiDocEvaluationDiagnostic("ADOCEVAL002", OfficeDiagnosticSeverity.Error,
                            "Cyclic document attribute reference '" + name + "'.", baseOffset + index));
                    }
                    output.Append(value, index, close - index + 1);
                } else {
                    if (depth == 0) {
                        _reported.Clear();
                        _expanded.Clear();
                    }
                    string expanded = ExpandAttribute(name, replacement, depth + 1, baseOffset + index, out Dependencies nested);
                    dependencies.Include(nested);
                    if (depth == 0) _attributes.Budget?.Charge(expanded.Length);
                    else _budget.ChargeWork(expanded.Length);
                    output.Append(expanded);
                    EnforceLength(output, _options);
                }
                index = close + 1;
            }
            EnforceLength(output, _options);
            return output.ToString();
        }

        private string ExpandAttribute(string name, string value, int depth, int offset, out Dependencies dependencies) {
            if (_expanded.TryGetValue(name, out (string Text, Dependencies Dependencies) known) && known.Dependencies.Height <= _options.MaxDepth - depth ||
                _expanded.Count > 0 && _expanded.TryGetValue(TruncatedKey(), out known)) {
                dependencies = known.Dependencies;
                return known.Text;
            }

            _active.Add(name);
            string text = Expand(value, depth, offset, out dependencies);
            _active.Remove(name);
            if (!dependencies.Cyclic) _expanded[dependencies.Truncated ? TruncatedKey() : name] = (text, dependencies);
            return text;

            // Text that was cut off at MaxDepth is the same only at the same depth.
            string TruncatedKey() => depth.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" + name;
        }
    }

    private static void HandleUndefined(
        StringBuilder output,
        string input,
        int start,
        int close,
        string name,
        AsciiDocAttributeSubstitutionOptions options,
        List<AsciiDocEvaluationDiagnostic> diagnostics,
        HashSet<string>? reported,
        int baseOffset) {
        if (options.UndefinedAttributeBehavior != AsciiDocUndefinedAttributeBehavior.Drop) {
            output.Append(input, start, close - start + 1);
        }
        if (reported != null && !reported.Add(name)) return;
        OfficeDiagnosticSeverity severity = options.UndefinedAttributeBehavior == AsciiDocUndefinedAttributeBehavior.Error
            ? OfficeDiagnosticSeverity.Error
            : OfficeDiagnosticSeverity.Warning;
        diagnostics.Add(new AsciiDocEvaluationDiagnostic("ADOCEVAL001", severity,
            "Document attribute '" + name + "' is not set.", baseOffset + start));
    }

    private static void EnforceLength(StringBuilder output, AsciiDocAttributeSubstitutionOptions options) {
        if (output.Length > options.MaxOutputLength) throw AsciiDocDocument.Limit("MaxOutputLength", options.MaxOutputLength, "Attribute expansion exceeds MaxOutputLength.");
    }

    private static void ValidateOptions(AsciiDocAttributeSubstitutionOptions options) {
        if (options.MaxDepth < 1) throw new ArgumentOutOfRangeException(nameof(options), "MaxDepth must be positive.");
        if (options.MaxOutputLength < 1) throw new ArgumentOutOfRangeException(nameof(options), "MaxOutputLength must be positive.");
    }
}
