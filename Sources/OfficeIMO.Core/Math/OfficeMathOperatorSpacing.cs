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

    internal static bool TryGetClassSpace(OfficeMathLayoutHint hint, out double left, out double right) {
        var entry = Classes.FirstOrDefault(candidate => candidate.Class == hint);
        (left, right) = (entry.Left, entry.Right);
        return entry.Name != null;
    }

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
