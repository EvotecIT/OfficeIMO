namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Adds a shaded callout title and body, returning its title paragraph.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordParagraph AddCallout(OfficeCalloutKind kind, string title, string body, OfficeTheme? theme = null) {
        ArgumentNullException.ThrowIfNull(title);
        ArgumentNullException.ThrowIfNull(body);
        OfficeColor color = kind switch {
            OfficeCalloutKind.Info => OfficeColor.Accent1,
            OfficeCalloutKind.Success => OfficeColor.Success,
            OfficeCalloutKind.Warning => OfficeColor.Warning,
            OfficeCalloutKind.Danger => OfficeColor.Danger,
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };
        theme ??= OfficeTheme.Default;
        color = color.Resolve(theme);
        // The fill can be light or dark, so the text takes whichever theme color stands out more.
        OfficeColor textColor = OfficeColorContrast.ContrastRatio(theme.Palette.Text, color) >= OfficeColorContrast.ContrastRatio(theme.Palette.Background, color)
            ? theme.Palette.Text : theme.Palette.Background;
        var heading = AddParagraph();
        heading.ParagraphFillColor = color;
        heading.AddFormattedText(title, bold: true).Color = textColor;
        var paragraph = AddParagraph(body);
        paragraph.ParagraphFillColor = color;
        paragraph.Color = textColor;
        return heading;
    }

    /// <summary>Adds a code paragraph using a named monospace paragraph style. The language is a descriptive hint.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordParagraph AddCodeBlock(string code, string? language = null) {
        ArgumentNullException.ThrowIfNull(code);
        const string styleId = "OfficeIMOCodeBlock";
        var font = WordFontResolver.Resolve("monospace") ?? "Consolas";
        if (!Styles.Contains(styleId))
            Styles.AddParagraphStyle(styleId, Styles.FindByName("Code Block") == null ? "Code Block" : null).FontFamily = font;
        return AddParagraph(code).SetStyleId(styleId);
    }
}
