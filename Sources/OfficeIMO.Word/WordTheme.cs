using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// The document theme: its colour scheme and its major (headings) and minor (body) fonts. Text, borders and
/// shading that select a theme colour or theme font follow changes made here.
/// </summary>
/// <remarks>
/// Changing the theme also refreshes the literal colour and font values Word stores next to each theme
/// selection, so applications that ignore the theme show the same result.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class WordTheme {
    private const int A = OfficeXmlNamespaces.DrawingML;
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const int R = OfficeXmlNamespaces.Relationships;

    internal static readonly OfficeXmlChildOrder ThemeOrder = WordXml.ChildOrder(A,
        "themeElements", "objectDefaults", "extraClrSchemeLst", "custClrLst", "extLst"
    );
    internal static readonly OfficeXmlChildOrder ElementsOrder = WordXml.ChildOrder(A,
        "clrScheme", "fontScheme", "fmtScheme", "extLst"
    );
    private static readonly OfficeXmlChildOrder ColorOrder = WordXml.ChildOrder(A,
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink", "extLst"
    );
    private static readonly OfficeXmlChildOrder FontSchemeOrder = WordXml.ChildOrder(A, "majorFont", "minorFont", "extLst");
    private static readonly OfficeXmlChildOrder FontOrder = WordXml.ChildOrder(A, "latin", "ea", "cs", "font", "extLst");
    private static readonly OfficeXmlChildOrder SlotOrder = WordXml.ChildOrder(A, "srgbClr", "extLst");

    private readonly WordDocument _document;

    internal WordTheme(WordDocument document) {
        _document = document;
    }

    private OfficeXmlNode Root => ThemePart(WordPackageView.For(_document))?.RootNamed(A, "theme") ?? default;

    internal OfficeXmlNode ColorScheme => Root.Child(A, "themeElements").Child(A, "clrScheme");

    /// <summary>Gets or sets the theme name.</summary>
    public string? Name {
        get => Root.Attribute("name");
        set {
            EnsureThemePart().Root.SetAttribute("name", value);
            _document.MarkThemeEdited();
        }
    }

    /// <summary>Gets a colour of the colour scheme, or <see langword="null"/> when the document has no theme.</summary>
    /// <param name="role">The colour role. Text roles read the dark slots and background roles the light slots.</param>
    public OfficeColor? GetColor(OfficeColorRole role) =>
        OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(ColorScheme, SlotToken(WordTextFormattingMaps.ToWord(role)));

    /// <summary>Sets a colour of the colour scheme.</summary>
    /// <param name="role">The colour role. Text roles set the dark slots and background roles the light slots.</param>
    /// <param name="value">The new colour.</param>
    /// <returns>This theme.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal WordTheme SetColor(OfficeColorRole role, OfficeColor value) {
        string token = SlotToken(WordTextFormattingMaps.ToWord(role));
        OfficeXmlNode scheme = EnsureScheme("clrScheme");
        SetSchemeColor(scheme, token, value);
        RefreshFallbacks();
        return this;
    }

    /// <summary>Updates a palette slot while retaining its extension markup and namespace declarations.</summary>
    internal static void SetSchemeColor(OfficeXmlNode scheme, string token, OfficeColor value) {
        OfficeXmlNode slot = scheme.GetOrAddChild(A, token, ColorOrder);
        for (OfficeXmlNode child = slot.FirstChild; child.Exists;) {
            OfficeXmlNode next = child.NextSibling;
            if (!child.IsExtensionMarkup()) child.Remove();
            child = next;
        }
        slot.AddOrdered(A, "srgbClr", SlotOrder).SetAttribute("val", value.Resolve(OfficeTheme.Default).ToRgbHex());
    }

    /// <summary>Gets or sets the Latin typeface of the major (headings) font.</summary>
    public string? MajorFont {
        get => GetFont(WordThemeFont.Major);
        set => SetFont(WordThemeFont.Major, value);
    }

    /// <summary>Gets or sets the Latin typeface of the minor (body) font.</summary>
    public string? MinorFont {
        get => GetFont(WordThemeFont.Minor);
        set => SetFont(WordThemeFont.Minor, value);
    }

    internal string? GetFont(WordThemeFont role) {
        OfficeXmlNode fonts = Root.Child(A, "themeElements").Child(A, "fontScheme");
        string? typeface = fonts.Child(A, FontCollection(role)).Child(A, "latin").Attribute("typeface");
        return string.IsNullOrEmpty(typeface) ? null : typeface;
    }

    private void SetFont(WordThemeFont role, string? typeface) {
        ArgumentException.ThrowIfNullOrWhiteSpace(typeface);
        OfficeXmlNode fonts = EnsureScheme("fontScheme");
        string key = FontCollection(role);
        OfficeXmlNode collection = fonts.Child(A, key);
        if (collection.IsNone) {
            collection = fonts.AddOrdered(A, key, FontSchemeOrder);
            collection.AddOrdered(A, "ea", FontOrder).SetAttribute("typeface", string.Empty);
            collection.AddOrdered(A, "cs", FontOrder).SetAttribute("typeface", string.Empty);
        }
        OfficeXmlNode latin = collection.GetOrAddChild(A, "latin", FontOrder);
        latin.SetAttribute("typeface", typeface);
        latin.RemoveAttribute("panose");
        RefreshFallbacks();
    }

    private static string FontCollection(WordThemeFont role) =>
        role == WordThemeFont.Major ? "majorFont" : "minorFont";

    /// <summary>Replaces this document's theme with a copy of another document's theme.</summary>
    /// <param name="source">The document or template whose theme to copy. It is not changed; a read-only load is enough.</param>
    /// <exception cref="InvalidOperationException">The source document has no theme.</exception>
    public void Import(WordDocument source) {
        ArgumentNullException.ThrowIfNull(source);
        WordPartView sourcePart = ThemePart(WordPackageView.For(source))
            ?? throw new InvalidOperationException("The source document has no theme.");
        WordPartView targetPart = EnsureThemePart();
        OfficeXmlNode theme = sourcePart.RootNamed(A, "theme");
        if (theme.IsNone) throw new InvalidOperationException("The source document has no theme.");
        OfficeXmlNode copy = theme.Clone();
        // Cloning the entire part also copies opaque extension markup. Preserve its image relationships even
        // though extension elements are invisible to theme lookups.
        var content = new HashSet<OfficeXmlNode>(copy.ContentDescendants(A, "blip"));
        foreach (OfficeXmlNode blip in copy.DescendantElements(A, "blip")) {
            string? id = blip.Attribute(R, "embed");
            if (id != null && sourcePart.PartRelationshipType(id) == WordPackageView.ImageRelationshipType
                && sourcePart.GetPartById(id) is { } image) {
                blip.SetAttribute(R, "embed", _document.CopyThemeImage(targetPart, image));
            } else if (content.Contains(blip)) {
                blip.RemoveAttribute(R, "embed");
            }
        }
        _document.ReplaceThemeRoot(targetPart, copy);
        RefreshFallbacks();
    }

    private WordPartView EnsureThemePart() {
        if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's theme cannot be changed.");
        return _document.EnsureThemePart();
    }

    private OfficeXmlNode EnsureScheme(string name) {
        OfficeXmlNode elements = EnsureThemePart().Root.GetOrAddChild(A, "themeElements", ThemeOrder);
        OfficeXmlNode scheme = elements.Child(A, name);
        if (scheme.IsNone) {
            scheme = elements.AddOrdered(A, name, ElementsOrder);
            scheme.SetAttribute("name", "Custom");
        }
        return scheme;
    }

    private static WordPartView? ThemePart(WordPackageView package) => package.Main?.FirstPart(WordPackageView.ThemeRelationshipType);

    private static string SlotToken(WordThemeColor color) => color switch {
        WordThemeColor.Dark1 or WordThemeColor.Text1 => "dk1",
        WordThemeColor.Light1 or WordThemeColor.Background1 => "lt1",
        WordThemeColor.Dark2 or WordThemeColor.Text2 => "dk2",
        WordThemeColor.Light2 or WordThemeColor.Background2 => "lt2",
        WordThemeColor.Accent1 => "accent1",
        WordThemeColor.Accent2 => "accent2",
        WordThemeColor.Accent3 => "accent3",
        WordThemeColor.Accent4 => "accent4",
        WordThemeColor.Accent5 => "accent5",
        WordThemeColor.Accent6 => "accent6",
        WordThemeColor.Hyperlink => "hlink",
        WordThemeColor.FollowedHyperlink => "folHlink",
        _ => throw new ArgumentOutOfRangeException(nameof(color), color, "Select a colour scheme slot.")
    };

    /// <summary>Updates the literal colours and fonts stored beside theme selections.</summary>
    private void RefreshFallbacks() {
        WordPackageView package = WordPackageView.For(_document);
        if (package.Main is not { } main) return;
        OfficeXmlNode themeElements = ThemePart(package)?.Root.Child(A, "themeElements") ?? default;
        OfficeXmlNode colors = themeElements.Child(A, "clrScheme");
        OfficeXmlNode fonts = themeElements.Child(A, "fontScheme");
        string? major = fonts.Child(A, "majorFont").Child(A, "latin").Attribute("typeface");
        string? minor = fonts.Child(A, "minorFont").Child(A, "latin").Attribute("typeface");

        if (RefreshRoot(_document.GetStyleDefinitionsRoot(), colors, major, minor)) _document.MarkStyleDefinitionsEdited();
        foreach (OfficeXmlNode root in WordStyleCollection.EnumerateContentNodes(main)) {
            RefreshRoot(root, colors, major, minor);
        }
        _document.MarkThemeEdited();
    }

    private static bool RefreshRoot(OfficeXmlNode root, OfficeXmlNode colors, string? major, string? minor) {
        bool changed = false;
        foreach (OfficeXmlNode element in root.DescendantElements(excludeUnknownContent: true)) {
            if (element.NamespaceId != W) continue;
            if (element.LocalName == "rFonts") {
                changed |= RefreshFont(element, "ascii", "asciiTheme", major, minor);
                changed |= RefreshFont(element, "hAnsi", "hAnsiTheme", major, minor);
            } else {
                changed |= RefreshColor(element, colors, "themeColor", "themeTint", "themeShade", element.LocalName == "color" ? "val" : "color");
                changed |= RefreshColor(element, colors, "themeFill", "themeFillTint", "themeFillShade", "fill");
            }
        }
        return changed;
    }

    private static bool RefreshColor(OfficeXmlNode element, OfficeXmlNode colors, string selector, string tint, string shade, string target) {
        string? theme = element.WAttr(selector);
        if (theme == null || OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(colors, theme) is not OfficeColor current) return false;
        string resolved = WordRunFormatting.ApplyWordThemeTransforms(current, element.WAttr(tint), element.WAttr(shade)).ToRgbHex();
        if (element.WAttr(target) == resolved) return false;
        element.SetAttribute(W, target, resolved);
        return true;
    }

    private static bool RefreshFont(OfficeXmlNode fonts, string name, string selector, string? major, string? minor) {
        string? current = fonts.WAttr(name);
        string? token = fonts.WAttr(selector);
        if (current == null || token == null
            || (!token.EndsWith("HAnsi", StringComparison.Ordinal) && !token.EndsWith("Ascii", StringComparison.Ordinal))) return false;
        string? typeface = token.StartsWith("major", StringComparison.Ordinal) ? major : minor;
        if (string.IsNullOrEmpty(typeface) || typeface == current) return false;
        fonts.SetAttribute(W, name, typeface);
        return true;
    }
}
