using System.Xml.Linq;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

/// <summary>What the style of a condition changes, as far as an Excel condition can change it too.</summary>
internal sealed class OdsConditionalLook {
    internal OfficeColor? FillColor { get; init; }
    internal OfficeColor? FontColor { get; init; }
    internal bool? Bold { get; init; }
    internal bool? Italic { get; init; }
    internal bool? Underline { get; init; }
    internal bool? Strike { get; init; }
    internal string? FontName { get; init; }
    internal double? FontSizePoints { get; init; }
    /// <summary>Whether the style states only what an Excel condition cannot change.</summary>
    internal bool IsWithoutMappedLook { get; init; }
}

/// <summary>Reads the styles that conditions name, each one once.</summary>
internal sealed class OdsConditionalLooks {
    private readonly OdsDocument _source;
    private readonly Dictionary<string, OdsConditionalLook?> _looks = new(StringComparer.Ordinal);
    private ILookup<string, OdfStyle>? _byName, _byDisplayName;

    internal OdsConditionalLooks(OdsDocument source) => _source = source;

    /// <summary>Reads what a style changes: its fill and font, also those it takes from its parents. Null when the style cannot be told.</summary>
    internal OdsConditionalLook? Read(string styleName) {
        if (!_looks.TryGetValue(styleName, out OdsConditionalLook? look)) _looks.Add(styleName, look = ReadStyle(styleName));
        return look;
    }

    private OdsConditionalLook? ReadStyle(string styleName) {
        IEnumerable<OdfStyle> Named() => _source.Styles.Named.Where(static style => style.Family == OdfStyleFamily.TableCell);
        _byName ??= Named().ToLookup(static style => style.Name, StringComparer.Ordinal);
        OdfStyle[] applied = _byName[styleName].Take(2).ToArray();
        if (applied.Length == 0) {
            // The conditions of a sheet name the style as the application shows it.
            _byDisplayName ??= Named().ToLookup(static style => (string?)style.Element.Attribute(OdfNamespaces.Style + "display-name") ?? string.Empty, StringComparer.Ordinal);
            applied = styleName.Length == 0 ? applied : _byDisplayName[styleName].Take(2).ToArray();
        }
        if (applied.Length != 1) return null;
        // Every cell already has the default style, so what a style takes from it says nothing about the condition.
        List<OdfStyle> chain = _source.Styles.Resolve(applied[0]).Where((style, index) => index == 0 || style.Name != "Default").ToList();
        T? Read<T>(Func<OdfStyle, T?> read) where T : struct => chain.Select(read).FirstOrDefault(static value => value.HasValue);
        OfficeColor? fill, fontColor;
        try {
            // The nearest style that states a background decides, also when it states none.
            fill = chain.Select(static style => (Stated: style.TryGetBackgroundColor(out OdfColor? color), Color: color)).FirstOrDefault(static item => item.Stated).Color;
            fontColor = Read(static style => style.Color);
        } catch (Exception exception) when (exception is FormatException or ArgumentException) {
            return null;
        }
        bool? bold = Read(static style => style.Bold);
        bool? italic = Read(static style => style.Italic);
        bool? underline = Read(static style => style.Underline);
        bool? strike = Read(static style => style.Strikethrough);
        if (strike == true && (Read(static style => style.UsesNonSolidLineThroughStyle) == true ||
                Read(static style => style.NativeLineThroughType) == OdfTextDecorationType.Double)) strike = null;
        string? fontName = OdfFontFamilySyntax.TryParse(chain.Select(static style => style.FontFamily).FirstOrDefault(static family => family != null),
            out OdfFontFamilySyntax? syntax) && !syntax!.HasFallbacks ? syntax.PrimaryFamily : null;
        double? fontSizePoints = null;
        try {
            if (Read(static style => style.FontSizeValue) is { } fontSize && fontSize.TryToPoints(out double points) && points is >= 1D and <= 409D) fontSizePoints = points;
        } catch (Exception exception) when (exception is FormatException or ArgumentException) {
            // A malformed optional size does not discard other supported conditional styling.
        }
        // A condition whose style changes nothing still counts: the conditions after it do not apply to its cells.
        return new OdsConditionalLook {
            FillColor = fill, FontColor = fontColor, Bold = bold, Italic = italic, Underline = underline, Strike = strike, FontName = fontName, FontSizePoints = fontSizePoints,
            IsWithoutMappedLook = fill == null && fontColor == null && bold == null && italic == null && underline == null && strike == null && fontName == null &&
                fontSizePoints == null && applied[0].Element.Elements().Any(static properties => properties.HasAttributes)
        };
    }
}
