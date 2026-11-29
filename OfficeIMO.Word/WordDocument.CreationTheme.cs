using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private OfficeTheme? _creationTheme;

    /// <summary>The theme to use when a later operation creates a style.</summary>
    internal OfficeTheme EffectiveCreationTheme => _creationTheme ?? OfficeTheme.Default;

    private static WordDocument ApplyTemplateCreationTheme(WordDocument document, OfficeTheme? theme) {
        if (theme == null) return document;
        try {
            document.ApplyCreationTheme(theme);
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    private void ApplyCreationTheme(OfficeTheme theme) {
        OfficeXmlNode styles = GetStyleDefinitionsRoot(create: true);
        _creationTheme = theme;
        ReplaceCreationTableStyle(styles, theme);
        WordThemeDefaults.ApplyCreationTypography(styles, theme);
        ApplyCreationDefaults(styles, EnsureThemePart().Root, theme, useRoleFormatting: true);
        ResetCreationPageBackground();
        MarkStyleDefinitionsEdited();
        MarkThemeEdited();
    }

    internal static void ApplyCreationDefaults(OfficeXmlNode styles, OfficeXmlNode drawingTheme, OfficeTheme theme, bool useRoleFormatting) {
        const int W = WordXml.W;
        OfficeXmlNode defaults = styles.GetOrPrependChild(W, "docDefaults");
        OfficeXmlNode run = defaults.GetOrPrependChild(W, "rPrDefault").GetOrPrependChild(W, "rPr");
        OfficeXmlNode temporary = run.CreateElement(W, "rPr");
        OfficeXmlNode fonts = useRoleFormatting ? WordThemeDefaults.AddBodyFonts(temporary) : WordThemeDefaults.Add(temporary, "rFonts");
        WordThemeDefaults.SetLiteralFonts(fonts, theme.Fonts.Body.Family);
        WordThemeDefaults.AddSize(temporary, WordThemeDefaults.HalfPoints(theme.TypeScale.Body));
        WordThemeDefaults.Add(temporary, "color", WordThemeDefaults.PageText(theme).ToRgbHex());
        foreach (OfficeXmlNode child in temporary.Children()) WordThemeDefaults.SetVisualChild(run, child, WRPrView.Order);
        if (useRoleFormatting) {
            OfficeXmlNode paragraphRoot = defaults.WChild("pPrDefault");
            if (paragraphRoot.IsNone) paragraphRoot = WordThemeDefaults.Add(defaults, "pPrDefault");
            OfficeXmlNode paragraph = paragraphRoot.GetOrPrependChild(W, "pPr");
            OfficeXmlNode appearance = WordThemeDefaults.CreateBody(styles, theme);
            WordThemeDefaults.SetVisualChild(paragraph, appearance.WChild("pPr").WChild("spacing"), WPPrView.Order);
        }
        ApplyCreationThemePart(drawingTheme, theme);
    }

    private static void ReplaceCreationTableStyle(OfficeXmlNode styles, OfficeTheme theme) {
        const int W = WordXml.W;
        bool found = false;
        for (OfficeXmlNode existing = styles.FirstChild; existing.Exists;) {
            OfficeXmlNode next = existing.NextSibling;
            if (existing.Is(W, "style") && existing.WAttr("styleId") == WordThemeDefaults.TableStyleId) {
                found = true;
                existing.Remove();
            }
            existing = next;
        }
        if (found) styles.InsertOrdered(WordThemeDefaults.CreateTableStyle(styles, theme), StyleDefinitionsOrder);
    }

    private static readonly OfficeXmlChildOrder StyleDefinitionsOrder =
        WordXml.ChildOrder(WordXml.W, "docDefaults", "latentStyles", "style");

    private void ResetCreationPageBackground() {
        OfficeXmlNode background = SettingsDocumentRoot.WChild("background");
        if (background.WAttr("color") == null && background.WAttr("themeColor") == null
            && background.WAttr("themeTint") == null && background.WAttr("themeShade") == null) return;
        background.SetAttribute(WordXml.W, "color", "FFFFFF");
        background.RemoveAttribute(WordXml.W, "themeColor");
        background.RemoveAttribute(WordXml.W, "themeTint");
        background.RemoveAttribute(WordXml.W, "themeShade");
    }
}
