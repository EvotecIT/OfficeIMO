namespace OfficeIMO;

/// <summary>Selects the color notations <see cref="OfficeColor.Parse(string, OfficeColorSyntax)"/> accepts.</summary>
public enum OfficeColorSyntax {
    /// <summary>
    /// Theme roles such as <c>Accent1</c>, named colors, hexadecimal values with or without <c>#</c>
    /// (<c>RGB</c>, <c>RGBA</c>, <c>RRGGBB</c>, <c>RRGGBBAA</c>), and CSS color functions such as <c>rgb()</c>, <c>hsl()</c> or <c>oklch()</c>.
    /// </summary>
    Office = 0,

    /// <summary>
    /// CSS Color Level 4 only: named colors, <c>#</c>-prefixed hexadecimal values and color functions.
    /// Theme roles and hexadecimal values without <c>#</c> are rejected, as a CSS parser requires.
    /// </summary>
    Css = 1,

    /// <summary>
    /// Hexadecimal values only, with or without <c>#</c>: <c>RGB</c>, <c>RGBA</c>, <c>RRGGBB</c> or <c>RRGGBBAA</c>.
    /// Use it when the text must be a literal RGB value, such as an Open XML <c>rgb</c> attribute.
    /// </summary>
    Hex = 2
}
