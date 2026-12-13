namespace OfficeIMO.Html;

/// <summary>
/// Shared document shell and theme CSS for OfficeIMO-generated HTML adapters.
/// </summary>
public static class OfficeHtmlDocumentShell {
    private const string BaseBodyClass = "officeimo-html";
    private const string StyleResourceName = "OfficeIMO.Html.Assets.OfficeHtmlDocumentShell.css";
    private static readonly Lazy<string> SharedStyles = new Lazy<string>(LoadSharedStyles, LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>Wraps body content in a complete HTML document, or returns it unchanged when <paramref name="options"/> asks for a fragment.</summary>
    /// <param name="bodyHtml">HTML content of the body.</param>
    /// <param name="options">Document settings. Null writes a complete document with inline default styles.</param>
    /// <param name="style">Built-in stylesheet to write when default styles are on.</param>
    /// <param name="theme">Colors and fonts that replace the stylesheet's own. Null keeps them.</param>
    public static string WrapBody(string bodyHtml, OfficeHtmlDocumentOptions? options = null,
        OfficeVisualThemeKind style = OfficeVisualThemeKind.WordLike, OfficeTheme? theme = null) {
        options ??= new OfficeHtmlDocumentOptions();
        options.Validate();
        if (options.Shell == OfficeHtmlShell.Fragment) return bodyHtml ?? string.Empty;
        string nl = options.NewLine;
        string title = !string.IsNullOrWhiteSpace(options.Title) ? options.Title!
            : !string.IsNullOrWhiteSpace(options.TitleFallback) ? options.TitleFallback!
            : "OfficeIMO HTML";
        var builder = new StringBuilder();
        builder.Append("<!doctype html>").Append(nl);
        builder.Append("<html lang=\"").Append(OfficeHtmlText.EscapeAttribute(options.Language ?? "en")).Append("\">").Append(nl);
        builder.Append("<head>").Append(nl);
        builder.Append("<meta charset=\"utf-8\">").Append(nl);
        builder.Append("<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">").Append(nl);
        builder.Append("<title>").Append(OfficeHtmlText.Escape(title)).Append("</title>").Append(nl);
        string styles = GetStylesheetMarkup(options, () => theme == null ? GetThemeCss(style, nl) : GetThemeCss(theme, nl));
        if (styles.Length > 0) builder.Append(styles).Append(nl);
        builder.Append("</head>").Append(nl);
        builder.Append("<body class=\"").Append(OfficeHtmlText.EscapeAttribute(MergeBodyClasses(BaseBodyClass, options.BodyClass))).Append("\">").Append(nl);
        builder.Append(bodyHtml ?? string.Empty);
        if (!builder.ToString().EndsWith(nl, StringComparison.Ordinal)) {
            builder.Append(nl);
        }

        builder.Append("</body>").Append(nl);
        builder.Append("</html>").Append(nl);
        return builder.ToString();
    }

    /// <summary>
    /// The head markup that delivers a stylesheet: a style element, a link, or nothing. For a stylesheet file the CSS goes to the
    /// file the path save writes.
    /// </summary>
    internal static string GetStylesheetMarkup(OfficeHtmlDocumentOptions options, Func<string> css) {
        switch (options.DefaultStyles) {
            case OfficeHtmlStyleDelivery.Inline:
                return "<style>" + options.NewLine + css() + options.NewLine + "</style>";
            case OfficeHtmlStyleDelivery.Link:
                return LinkMarkup(options.StylesheetHref!);
            case OfficeHtmlStyleDelivery.ExternalFile:
                return LinkMarkup(WriteStylesheetFile(options, css()));
            default:
                return string.Empty;
        }
    }

    /// <summary>Hands <paramref name="css"/> to the path save and returns the address to link.</summary>
    internal static string WriteStylesheetFile(OfficeHtmlDocumentOptions options, string css) {
        OfficeHtmlStylesheetFile file = options.StylesheetFile ?? throw new ArgumentException(
            "A stylesheet file can only be written beside an HTML file saved to a path. Use Inline, None or Link for text and streams.",
            nameof(options));
        file.Content = css;
        return file.Href;
    }

    private static string LinkMarkup(string href) => "<link rel=\"stylesheet\" href=\"" + OfficeHtmlText.EscapeAttribute(href) + "\">";

    /// <summary>
    /// Gets the shared CSS for an OfficeIMO HTML document theme.
    /// </summary>
    public static string GetThemeCss(OfficeVisualThemeKind theme, string newLine = "\n") {
        if (!Enum.IsDefined(typeof(OfficeVisualThemeKind), theme)) throw new ArgumentOutOfRangeException(nameof(theme));
        return GetThemeCss(OfficeHtmlThemePalette.Create(theme), newLine);
    }

    /// <summary>Gets shared shell CSS from a document theme's colors and font choices.</summary>
    public static string GetThemeCss(OfficeTheme theme, string newLine = "\n") {
        ArgumentNullException.ThrowIfNull(theme);
        string nl = string.IsNullOrEmpty(newLine) ? "\n" : newLine;
        return GetThemeCss(OfficeHtmlThemePalette.Create(theme), nl) + nl +
            NormalizeNewLines(OfficeHtmlThemeDefaults.Build(theme, "body.officeimo-html"), nl);
    }

    private static string GetThemeCss(OfficeHtmlThemePalette palette, string newLine) {
        string nl = string.IsNullOrEmpty(newLine) ? "\n" : newLine;
        return ":root{" + GetThemeProperties(palette) + "}" + nl + NormalizeNewLines(SharedStyles.Value, nl);
    }

    /// <summary>Scopes the shared theme tokens to a native-format review panel without duplicating their serialization.</summary>
    internal static string GetThemeProperties(OfficeTheme theme) => GetThemeProperties(OfficeHtmlThemePalette.Create(theme));

    private static string GetThemeProperties(OfficeHtmlThemePalette palette) {
        var builder = new StringBuilder();
        builder.Append("--officeimo-accent:").Append(palette.Accent).Append(';')
            .Append("--officeimo-accent-dark:").Append(palette.AccentDark).Append(';')
            .Append("--officeimo-accent-soft:").Append(palette.AccentSoft).Append(';')
            .Append("--officeimo-page-background:").Append(palette.PageBackground).Append(';')
            .Append("--officeimo-surface:").Append(palette.Surface).Append(';')
            .Append("--officeimo-panel:").Append(palette.Panel).Append(';')
            .Append("--officeimo-border:").Append(palette.Border).Append(';')
            .Append("--officeimo-border-strong:").Append(palette.BorderStrong).Append(';')
            .Append("--officeimo-text:").Append(palette.Text).Append(';')
            .Append("--officeimo-heading:").Append(palette.Heading).Append(';')
            .Append("--officeimo-muted:").Append(palette.Muted).Append(';')
            .Append("--officeimo-table-header:").Append(palette.TableHeader).Append(';')
            .Append("--officeimo-table-header-text:").Append(palette.TableHeaderText).Append(';')
            .Append("--officeimo-table-stripe:").Append(palette.TableStripe).Append(';')
            .Append("--officeimo-code-background:").Append(palette.CodeBackground).Append(';')
            .Append("--officeimo-control-disabled:").Append(palette.ControlDisabled).Append(';')
            .Append("--officeimo-warning:").Append(palette.Warning).Append(';')
            .Append("--officeimo-warning-soft:").Append(palette.WarningSoft).Append(';')
            .Append("--officeimo-font-body:").Append(palette.FontBody).Append(';')
            .Append("--officeimo-font-heading:").Append(palette.FontHeading).Append(';')
            .Append("--officeimo-font-mono:").Append(palette.FontMono).Append(';')
            .Append("--officeimo-color-scheme:").Append(palette.ColorScheme).Append(';')
            .Append("--officeimo-font-size:").Append(palette.FontSize).Append(';');
        return builder.ToString();
    }

    /// <summary>
    /// Combines required adapter classes with caller-supplied classes, removing duplicate tokens
    /// while preserving first-seen order.
    /// </summary>
    public static string MergeBodyClasses(params string?[] classLists) {
        ArgumentNullException.ThrowIfNull(classLists);
        var classes = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (string? classList in classLists) {
            if (string.IsNullOrWhiteSpace(classList)) continue;
            foreach (string token in classList!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                if (seen.Add(token)) classes.Add(token);
            }
        }

        return string.Join(" ", classes);
    }

    private static string LoadSharedStyles() {
        using Stream stream = typeof(OfficeHtmlDocumentShell).Assembly.GetManifestResourceStream(StyleResourceName)
            ?? throw new InvalidOperationException("Embedded Office HTML shell stylesheet is missing.");
        using var reader = new StreamReader(stream, Encoding.UTF8, true);
        return reader.ReadToEnd();
    }

    private static string NormalizeNewLines(string value, string newLine) =>
        value.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", newLine);
}
