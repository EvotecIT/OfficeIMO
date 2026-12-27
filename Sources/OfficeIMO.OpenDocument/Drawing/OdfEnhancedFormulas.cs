namespace OfficeIMO.OpenDocument;

/// <summary>Evaluates the modifiers and equations a custom shape uses in its path, text areas and glue points (ODF 1.3, 19.144 and 19.171).</summary>
internal sealed class OdfEnhancedFormulas {
    private const int MaximumEquations = 4096, MaximumFormulaLength = 16384, MaximumDepth = 128, MaximumHyphenatedNameLength = 256;
    private readonly Dictionary<string, string> _formulas = new(StringComparer.Ordinal);
    private readonly Dictionary<string, double> _values = new(StringComparer.Ordinal);
    private readonly HashSet<string> _active = new(StringComparer.Ordinal);
    private readonly Dictionary<string, double> _constants;
    private readonly double[] _modifiers;
    private int _depth;
    private bool _hyphenatedNames;

    internal OdfEnhancedFormulas(XElement geometry, Dictionary<string, double> constants) {
        _constants = constants;
        _modifiers = ReadModifiers((string?)geometry.Attribute(OdfNamespaces.Draw + "modifiers") ?? string.Empty);
        foreach (XElement equation in geometry.Elements(OdfNamespaces.Draw + "equation")) {
            string? name = (string?)equation.Attribute(OdfNamespaces.Draw + "name");
            if (name == null) continue;
            if (_formulas.Count >= MaximumEquations) throw new InvalidDataException("Enhanced geometry exceeds 4096 equations.");
            _formulas[name] = (string?)equation.Attribute(OdfNamespaces.Draw + "formula") ?? "0";
            _hyphenatedNames |= name.IndexOf('-') >= 0;
        }
    }

    private static double[] ReadModifiers(string text) {
        static bool Separator(char c) => c is ' ' or ',' or '\t' or '\r' or '\n';
        var values = new List<double>();
        int i = 0;
        while (i < text.Length && values.Count < MaximumEquations) {
            if (Separator(text[i])) { i++; continue; }
            int start = i;
            while (i < text.Length && !Separator(text[i])) {
                if (++i - start > MaximumFormulaLength) throw new InvalidDataException("Enhanced geometry modifier is too long.");
            }
            values.Add(double.TryParse(text.Substring(start, i - start), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : 0D);
        }
        return values.ToArray();
    }

    /// <summary>Reads one parameter of a path, text area or glue point: a number, <c>?equation</c>, <c>$modifier</c> or named value.</summary>
    internal double ReadParameter(string text, ref int position) {
        double value = ReadOperand(text, ref position, allowCalls: false);
        if (double.IsNaN(value) || double.IsInfinity(value)) throw new InvalidDataException("Enhanced path coordinates must be finite.");
        return value;
    }

    /// <summary>Reads a list of parameters separated by spaces or commas.</summary>
    internal List<double> ReadParameters(string? text) {
        var values = new List<double>();
        if (text == null) return values;
        int position = 0;
        while (true) {
            SkipSeparators(text, ref position);
            if (position >= text.Length) return values;
            if (values.Count >= OdgShape.MaximumGeometryItems) throw new InvalidDataException("Enhanced geometry exceeds the parameter limit.");
            values.Add(ReadParameter(text, ref position));
        }
    }

    internal static void SkipSeparators(string text, ref int position) {
        while (position < text.Length && (char.IsWhiteSpace(text[position]) || text[position] == ',')) position++;
    }

    private double Equation(string name) {
        if (_values.TryGetValue(name, out double value)) return value;
        if (!_formulas.TryGetValue(name, out string? formula)) throw new InvalidDataException("Enhanced geometry equation is missing: " + name + ".");
        if (formula.Length > MaximumFormulaLength) throw new InvalidDataException("Enhanced geometry equation is too long.");
        if (!_active.Add(name)) throw new InvalidDataException("Enhanced geometry equations refer to each other in a circle.");
        int position = 0;
        value = Sum(formula, ref position);
        SkipSpaces(formula, ref position);
        if (position != formula.Length) throw new FormatException("Invalid enhanced geometry equation: " + name + ".");
        _active.Remove(name);
        _values.Add(name, value);
        return value;
    }

    private double Sum(string text, ref int position) {
        // Nested parentheses, signs and equations all pass through here.
        if (++_depth > MaximumDepth) throw new InvalidDataException("Enhanced geometry equations are nested too deeply.");
        double value = Product(text, ref position);
        while (true) {
            SkipSpaces(text, ref position);
            if (position >= text.Length || text[position] is not ('+' or '-')) break;
            bool subtract = text[position++] == '-';
            double next = Product(text, ref position);
            value = subtract ? value - next : value + next;
        }
        _depth--;
        return value;
    }

    private double Product(string text, ref int position) {
        double value = Signed(text, ref position);
        while (true) {
            SkipSpaces(text, ref position);
            if (position >= text.Length || text[position] is not ('*' or '/')) return value;
            bool divide = text[position++] == '/';
            double next = Signed(text, ref position);
            value = divide ? value / next : value * next;
        }
    }

    private double Signed(string text, ref int position) {
        bool negative = false;
        while (true) {
            SkipSpaces(text, ref position);
            if (position >= text.Length || text[position] is not ('+' or '-')) break;
            negative ^= text[position++] == '-';
        }
        double value = ReadOperand(text, ref position, allowCalls: true);
        return negative ? -value : value;
    }

    private double ReadOperand(string text, ref int position, bool allowCalls) {
        if (position >= text.Length) throw new FormatException("Enhanced geometry expression ends early.");
        char first = text[position];
        if (first == '?') {
            position++;
            return Equation(ReadEquationName(text, ref position));
        }
        if (first == '$') {
            position++;
            return int.TryParse(ReadName(text, ref position), NumberStyles.None, CultureInfo.InvariantCulture, out int index)
                ? index < _modifiers.Length ? _modifiers[index] : 0D
                : throw new FormatException("Invalid enhanced geometry modifier reference.");
        }
        if (allowCalls && first == '(') {
            position++;
            double value = Sum(text, ref position);
            Expect(text, ref position, ')');
            return value;
        }
        if (first is >= 'a' and <= 'z') {
            string name = ReadName(text, ref position);
            if (_constants.TryGetValue(name, out double constant)) return constant;
            return allowCalls ? Call(name, text, ref position) : throw new FormatException("Unknown enhanced geometry value: " + name + ".");
        }
        return ReadNumber(text, ref position, allowSign: !allowCalls);
    }

    private double Call(string name, string text, ref int position) {
        Expect(text, ref position, '(');
        double first = Sum(text, ref position);
        double second = 0D, third = 0D;
        if (name is "min" or "max" or "atan2" or "if") {
            Expect(text, ref position, ',');
            second = Sum(text, ref position);
            if (name == "if") {
                Expect(text, ref position, ',');
                third = Sum(text, ref position);
            }
        }
        Expect(text, ref position, ')');
        return name switch {
            "abs" => Math.Abs(first),
            "sqrt" => Math.Sqrt(first),
            "sin" => Math.Sin(first),
            "cos" => Math.Cos(first),
            "tan" => Math.Tan(first),
            "atan" => Math.Atan(first),
            "atan2" => Math.Atan2(first, second),
            "min" => Math.Min(first, second),
            "max" => Math.Max(first, second),
            "if" => first > 0D ? second : third,
            _ => throw new NotSupportedException("Unknown enhanced geometry function: " + name + ".")
        };
    }

    private static double ReadNumber(string text, ref int position, bool allowSign) {
        int start = position;
        if (allowSign && text[position] is '+' or '-') position++;
        int digits = 0;
        while (position < text.Length && text[position] is >= '0' and <= '9') { position++; digits++; }
        if (position < text.Length && text[position] == '.') {
            position++;
            while (position < text.Length && text[position] is >= '0' and <= '9') { position++; digits++; }
        }
        if (digits == 0) throw new FormatException("Invalid enhanced path notation.");
        if (position < text.Length && text[position] is 'e' or 'E') {
            int exponent = position + 1;
            if (exponent < text.Length && text[exponent] is '+' or '-') exponent++;
            if (exponent < text.Length && text[exponent] is >= '0' and <= '9') {
                position = exponent;
                while (position < text.Length && text[position] is >= '0' and <= '9') position++;
            }
        }
        return OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(text.Substring(start, position - start), NumberStyles.Float, CultureInfo.InvariantCulture);
    }

    private static string ReadName(string text, ref int position) {
        int start = position;
        while (position < text.Length && (text[position] is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_')) position++;
        return position > start ? text.Substring(start, position - start) : throw new FormatException("Enhanced geometry reference has no name.");
    }

    /// <summary>A hyphen belongs to the name when an equation is called that. Otherwise it subtracts.</summary>
    private string ReadEquationName(string text, ref int position) {
        int start = position;
        string name = ReadName(text, ref position);
        if (!_hyphenatedNames) return name;
        int end = position;
        while (end + 1 < text.Length && text[end] == '-' && end - start < MaximumHyphenatedNameLength &&
            text[end + 1] is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_') {
            end++;
            ReadName(text, ref end);
            string longer = text.Substring(start, end - start);
            if (!_formulas.ContainsKey(longer)) continue;
            name = longer;
            position = end;
        }
        return name;
    }

    private static void Expect(string text, ref int position, char expected) {
        SkipSpaces(text, ref position);
        if (position >= text.Length || text[position] != expected) throw new FormatException("Enhanced geometry equation needs '" + expected + "'.");
        position++;
    }

    private static void SkipSpaces(string text, ref int position) {
        while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
    }
}
