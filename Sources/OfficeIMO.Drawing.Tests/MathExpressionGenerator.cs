using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

/// <summary>Builds random formulas that use every kind of node, always the same ones for a seed.</summary>
internal sealed class MathExpressionGenerator {
    private static readonly string[] Identifiers = { "x", "y", "α", "Γ", "ab", "𝐱", "ℝ", "𝟏" }, Numbers = { "2", "1.5", ".5", "𝟏" }, Operators = { "+", "=", "≤", "→", "⋅", "′", "%", "&", "_", "#", "'", "''", "/" };
    private static readonly OfficeMathLayoutHint[] Classes = { OfficeMathLayoutHint.Unspaced, OfficeMathLayoutHint.BinaryOperator, OfficeMathLayoutHint.RelationOperator, OfficeMathLayoutHint.SeparatorOperator };
    // TeX gives most of these characters a meaning of their own.
    private static readonly string[] Texts = { "", "", "if n", " ", "\u00A0", "\u2009", " a ", "50% {x} $5", "a_b^c & #1", "~\\n\\", "it's" };
    private readonly Random _random;

    internal MathExpressionGenerator(int seed) => _random = new Random(seed);

    internal OfficeMathExpression Next(int depth) {
        OfficeMathExpression expression = depth == 0 || _random.Next(6) == 0 ? Token() : Structure(depth - 1);
        return _random.Next(8) == 0 && expression.Text != "" ? expression.WithColor(_random.Next(2) == 0 ? OfficeColor.Red : OfficeColor.Blue) : expression;
    }

    private OfficeMathExpression Token() => _random.Next(6) switch {
        0 => OfficeMath.Number(Pick(Numbers)),
        1 => OfficeMath.Text(Pick(Texts)),
        2 => OfficeMath.Identifier(Pick("d", "max", "Γ", "α", "∞", "ϕ", "αβ")).WithLayoutHint(OfficeMathLayoutHint.Upright),
        _ => OfficeMath.Identifier(Pick(Identifiers))
    };

    private OfficeMathExpression Structure(int depth) {
        OfficeMathExpression Child() => Next(depth);
        OfficeMathExpression[] Children(int count) => Enumerable.Range(0, count).Select(_ => Child()).ToArray();
        switch (_random.Next(36)) {
            case 0: return OfficeMath.Fraction(Child(), Child());
            case 1: return OfficeMath.SlashedFraction(Child(), Child());
            case 2: return OfficeMath.Radical(Child());
            case 3: return OfficeMath.Radical(Child(), Child());
            case 4: return OfficeMath.Superscript(Child(), Child());
            case 5: return OfficeMath.Subscript(Child(), Child());
            case 6: return OfficeMath.SubSuperscript(Child(), Child(), Child());
            case 7: return OfficeMath.LeftSubSuperscript(Child(), Child(), Child());
            case 8: return OfficeMath.LowerLimit(Child(), Child());
            case 9: return OfficeMath.UpperLimit(Child(), Child());
            case 10: return OfficeMath.Delimited(Child(), Pick("(", "[", "{", "|"), Pick(")", "]", "}", "|", ""));
            case 11: return OfficeMath.DelimiterList("(", ")", Pick(",", "|", ";", ""), Children(_random.Next(2, 4)));
            case 12: return OfficeMath.Function(Pick("sin", "f 1"), Child());
            case 13: return OfficeMath.Matrix(2, 2, Children(4));
            case 14: return OfficeMath.EquationArray(2, 2, Children(4));
            case 15: return OfficeMath.Accent(Child(), Pick("\u0302", "\u20D7", "\u23DE", "\u23DF", "\u2322"))
                .WithLayoutHint(_random.Next(2) == 0 ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.AccentBelow);
            case 16: return OfficeMath.Overbar(Child());
            case 17: return OfficeMath.Underbar(Child());
            case 18: return OfficeMath.Box(Child());
            case 19: return OfficeMath.Phantom(Child());
            case 20: return OfficeMath.Stack(Children(2));
            case 21: return OfficeMath.StretchStack(Children(2));
            case 22: return OfficeMath.Row(Child(), OfficeMath.Operator(Pick(Operators)), Child());
            case 23: return OfficeMath.Fraction(Child(), Child()).WithLayoutHint(OfficeMathLayoutHint.NoBar);
            case 24: return OfficeMath.Matrix(1, 3, Children(3)).WithColumnAlignment(Pick("lcr", "ccc", "lll"));
            case 25: return OfficeMath.Row(Fence("("), Child(), OfficeMath.Superscript(Fence(")"), Child()));
            case 26: return OfficeMath.Superscript(Child(), OfficeMath.Operator(Pick("′", "″", "‴")));
            case 27: return OfficeMath.Row(Child(), Classified(Pick("+", "=", "→", ",", "R", "𝑥", "def", ":=", "%"), Classes[_random.Next(Classes.Length)]), Child());
            case 28: // A color that begins or ends at a sign.
                OfficeColor? Paint() => _random.Next(2) == 0 ? OfficeColor.Red : null;
                return OfficeMath.Row(Child(), OfficeMath.Operator(Pick("+", "=", "−", ",")).WithColor(Paint()), Child().WithColor(Paint()),
                    OfficeMath.Operator(Pick("+", "=", ",")).WithColor(Paint()), Child().WithColor(Paint()));
            case 29: return OfficeMath.UpperLimit(Classified(Pick("=", "→", "R"), OfficeMathLayoutHint.RelationOperator), Child());
            case 30: // A scripted sign is spaced as the sign is.
                return OfficeMath.Row(Child(), OfficeMath.Subscript(Classified(Pick("+", "=", "R", "def", "∑"), Classes[_random.Next(Classes.Length)]), Child()), Child());
            case 31: return OfficeMathForms.Box(Child(), _random.Next(3) == 0, true, _random.Next(2) == 0);
            case 32: return OfficeMathForms.Box(Child(), false, false, true);
            case 33:
                bool Flag() => _random.Next(2) == 0;
                return OfficeMathForms.Phantom(Child(), new OfficeMathPhantomForm(Flag(), Flag(), Flag(), Flag()));
            case 34: // A matrix that has a color of its own inside brackets.
                return OfficeMath.Delimited(OfficeMath.Matrix(1, 2, Children(2)).WithColumnAlignment("cc").WithColor(OfficeColor.Red), "[", Pick("]", ")"));
            default:
                bool lower = _random.Next(2) == 0, upper = _random.Next(2) == 0;
                OfficeMathExpression operation = OfficeMath.Nary(Pick("∑", "∫", "⋃"), Child(), lower ? Child() : null, upper ? Child() : null);
                return lower || upper ? operation.WithLayoutHint(_random.Next(2) == 0 ? OfficeMathLayoutHint.SideLimits : OfficeMathLayoutHint.None) : operation;
        }
    }

    // A class is stated only for a sign that has another one by itself.
    private static OfficeMathExpression Classified(string sign, OfficeMathLayoutHint hint) => OfficeMath.Operator(sign).WithLayoutHint((sign, hint) switch {
        ("+", OfficeMathLayoutHint.BinaryOperator) or ("=" or "→", OfficeMathLayoutHint.RelationOperator) or (",", OfficeMathLayoutHint.SeparatorOperator) => OfficeMathLayoutHint.None,
        _ => hint
    });

    private static OfficeMathExpression Fence(string character) => OfficeMath.Create(OfficeMathKind.Operator, text: character, stretchy: true);

    private string Pick(params string[] values) => values[_random.Next(values.Length)];
}
