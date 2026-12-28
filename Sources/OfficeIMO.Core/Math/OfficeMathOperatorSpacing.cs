namespace OfficeIMO.Drawing;

/// <summary>Shares the bounded MathML operator attribute grammar between import, layout and adapter diagnostics.</summary>
/// <remarks>Negative lengths, units other than em/px/percent, and CSS expressions remain unsupported.</remarks>
internal static class OfficeMathOperatorSpacing {
    /// <summary>Returns a recognized form using the MathML ASCII keyword spelling, or null for the inference default.</summary>
    internal static string? NormalizeForm(string? value) {
        string? form = value?.ToLowerInvariant();
        return form is "prefix" or "infix" or "postfix" ? form : null;
    }

    /// <summary>Retains a finite, nonnegative supported length without changing its authored unit.</summary>
    internal static string? NormalizeLength(string? value) =>
        TryParseLength(value, out _, out _) ? value!.Trim().ToLowerInvariant() : null;

    // The name of each class that a source gives an operator, and the space in em on both sides of it, as in TeX.
    private static readonly (OfficeMathLayoutHint Class, string Name, double Left, double Right)[] Classes = {
        (OfficeMathLayoutHint.Unspaced, "unspaced", 0D, 0D), (OfficeMathLayoutHint.BinaryOperator, "binary", 2D / 9D, 2D / 9D),
        (OfficeMathLayoutHint.RelationOperator, "relation", 5D / 18D, 5D / 18D), (OfficeMathLayoutHint.SeparatorOperator, "separator", 0D, 1D / 6D)
    };

    /// <summary>The name under which markup keeps the class an operator was given, or null when its character decides.</summary>
    internal static string? ClassName(OfficeMathLayoutHint hint) => Classes.FirstOrDefault(entry => entry.Class == hint).Name;

    internal static OfficeMathLayoutHint ReadClass(string? name) =>
        name == null ? OfficeMathLayoutHint.None : Classes.FirstOrDefault(entry => entry.Name == name).Class;

    internal static bool TryGetClassSpace(OfficeMathLayoutHint hint, string form, out double left, out double right) {
        var entry = Classes.FirstOrDefault(candidate => candidate.Class == hint);
        // A binary operator without an operand on both sides is a sign.
        (left, right) = hint == OfficeMathLayoutHint.BinaryOperator && form != "infix" ? (0D, 0D) : (entry.Left, entry.Right);
        return entry.Name != null;
    }

    /// <summary>The space of a class as MathML lengths, or null for an operator without one.</summary>
    internal static (string? Left, string? Right)? ClassLengths(OfficeMathLayoutHint hint, string form) {
        return TryGetClassSpace(hint, form, out double left, out double right) ? (Length(left), Length(right)) : null;

        static string Length(double em) => em == 0D ? "0" : em.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture) + "em";
    }

    /// <summary>What decides the space around an expression: itself, or what carries its limits and scripts.</summary>
    internal static OfficeMathExpression Core(OfficeMathExpression expression) {
        while (KeepsSpace(expression)) expression = expression.Children[0];
        return expression;
    }

    /// <summary>Whether an expression is spaced as its base. Scripts on scripts need braces, which make an ordinary symbol of their base.</summary>
    internal static bool KeepsSpace(OfficeMathExpression expression) =>
        expression.Kind is OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit || HasScripts(expression) && !HasScripts(expression.Children[0]);

    private static bool HasScripts(OfficeMathExpression expression) =>
        expression.Kind is OfficeMathKind.Superscript or OfficeMathKind.Subscript or OfficeMathKind.SubSuperscript;

    /// <summary>The form that the place in a row gives an operator. Spaces and text beside it don't count.</summary>
    internal static string[] RowForms(IReadOnlyList<OfficeMathExpression> children) {
        var forms = new string[children.Count];
        int first = -1, last = -1;
        for (int index = 0; index < forms.Length; index++) {
            forms[index] = "infix";
            if (IsSpaceLike(children[index])) continue;
            if (first < 0) first = index;
            last = index;
        }
        if (first != last) (forms[first], forms[last]) = ("prefix", "postfix");
        return forms;
    }

    private static bool IsSpaceLike(OfficeMathExpression expression) =>
        expression.Kind == OfficeMathKind.Text || expression.Kind is OfficeMathKind.Row or OfficeMathKind.Phantom && expression.Children.All(IsSpaceLike);

    /// <summary>Resolves em against the core token size, percent against one dictionary side, and pixels against the host's scene units.</summary>
    internal static double ResolveLength(string? value, double dictionaryValue, double em, double pixelScale) {
        if (!TryParseLength(value, out double number, out string unit)) return dictionaryValue;
        double resolved = unit switch {
            "em" => number * em,
            "%" => (number / 100D) * dictionaryValue,
            "px" => number * pixelScale,
            _ => 0D
        };
        if (double.IsNaN(resolved) || double.IsInfinity(resolved))
            throw new ArgumentOutOfRangeException(nameof(value), "MathML operator spacing must fit inside finite drawing bounds.");
        return resolved;
    }

    private static bool TryParseLength(string? value, out double number, out string unit) {
        number = 0D;
        unit = string.Empty;
        if (string.IsNullOrWhiteSpace(value)) return false;
        string text = value!.Trim().ToLowerInvariant();
        int suffix = text.EndsWith("em", StringComparison.Ordinal) || text.EndsWith("px", StringComparison.Ordinal) ? 2
            : text.EndsWith("%", StringComparison.Ordinal) ? 1 : 0;
        unit = suffix == 0 ? string.Empty : text.Substring(text.Length - suffix);
        string numeric = suffix == 0 ? text : text.Substring(0, text.Length - suffix);
        return OfficeCssNumber.TryParse(numeric, out number) && number >= 0D
            && (suffix > 0 || number == 0D);
    }

}
