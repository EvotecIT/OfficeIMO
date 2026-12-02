using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    // Theme font references record their own source. Bold has no equivalent reference, so keep the role-level
    // values this operation wrote. A later authored change takes precedence.
    private readonly record struct AppliedThemeBold(bool? Latin, bool? Complex);
    private Dictionary<OfficeXmlNode, AppliedThemeBold>? _appliedThemeBold;

    private Dictionary<OfficeXmlNode, AppliedThemeBold> ResolveAppliedThemeBold() {
        var current = new Dictionary<OfficeXmlNode, AppliedThemeBold>();
        if (_appliedThemeBold == null) return current;
        foreach (var pair in _appliedThemeBold) {
            OfficeXmlNode run = ReadRetainedNode(pair.Key);
            if (run.Exists) current[run] = pair.Value;
        }
        return current;
    }

    private static AppliedThemeBold ApplyThemeRun(OfficeXmlNode paragraph, OfficeXmlNode run, ThemeTextRole role,
        OfficeXmlNode appearance, OfficeXmlNode styles, OfficeXmlNode fontTable, OfficeXmlNode fontScheme, OfficeTheme theme,
        AppliedThemeBold previous) {
        OfficeXmlNode paragraphProperties = paragraph.WChild("pPr");
        OfficeXmlNode direct = run.WChild("rPr");
        OfficeXmlNode[] characterStyles = WordRunFormatting.GetStyleChain(styles, direct.WChild("rStyle").WVal(), "character").ToArray();
        OfficeXmlNode[] paragraphStyles = WordRunFormatting.GetStyleChain(styles, paragraphProperties.WChild("pStyle").WVal(), "paragraph").ToArray();
        OfficeXmlNode[] tableSources = WordRunFormatting.EnumerateTableRunPropertySources(paragraph, styles).ToArray();
        OfficeXmlNode documentDefaults = styles.WChild("docDefaults");
        OfficeXmlNode defaults = documentDefaults.WChild("rPrDefault").WChild("rPr");

        var sources = new List<OfficeXmlNode>();
        if (direct.Exists) sources.Add(direct);
        sources.AddRange(characterStyles.Concat(paragraphStyles).Select(style => style.WChild("rPr")).Where(source => source.Exists));
        sources.AddRange(tableSources);
        if (defaults.Exists) sources.Add(defaults);
        OfficeXmlNode fonts = ResolveThemeSourceFonts(sources);
        OfficeXmlNode[] text = run.ModelChildren("t").ToArray();
        bool plainAscii = text.Length > 0 && text.All(value => value.InnerText.All(character => character <= 0x7F));
        bool scriptOverride = fonts.WAttr("hint") is { } hint && hint != "default" ||
            Enabled(paragraphProperties.WChild("bidi")) || paragraphStyles.Any(style => Enabled(style.WChild("pPr").WChild("bidi"))) ||
            Enabled(documentDefaults.WChild("pPrDefault").WChild("pPr").WChild("bidi")) ||
            sources.Any(source => Enabled(source.WChild("rtl")) || Enabled(source.WChild("cs")));
        bool asciiSpecified = !string.IsNullOrWhiteSpace(fonts.WAttr("ascii")) || !string.IsNullOrEmpty(fonts.WAttr("asciiTheme"));
        // Unused hAnsi, Asian, or complex-script faces do not change the role of ordinary ASCII text.
        IEnumerable<string> fontSlots = plainAscii && !scriptOverride && asciiSpecified ? ThemeFontSlots.Take(1) : ThemeFontSlots;
        bool preserveFont = role == ThemeTextRole.Code || characterStyles.Any(style => FormattingHelper.IsCodeCharacterStyle(style.WAttr("styleId"))) ||
            run.Ancestors().Any(control => control.Is(W, "sdt") && control.WChild("sdtPr").Child(W14, "checkbox").Exists) ||
            HasAuthoredSemanticFont(fonts, fontTable, fontSlots);

        OfficeXmlNode properties = run.GetOrPrependChild(W, "rPr");
        OfficeXmlNode visual = appearance.WChild("rPr");
        if (!run.ModelChildren("sym").Any()) {
            OfficeXmlNode targetFonts;
            if (preserveFont) targetFonts = FreezeThemeFontReferences(fonts, fontScheme);
            else if (role != ThemeTextRole.Table && role != ThemeTextRole.TableHeader && visual.WChild("rFonts") is { Exists: true } roleFonts)
                targetFonts = roleFonts.Clone();
            else targetFonts = WordThemeDefaults.AddBodyFonts(OfficeXmlNode.None.CreateElement(W, "rPr"));
            if (fonts.WAttr("hint") is { } fontHint) targetFonts.SetAttribute(W, "hint", fontHint);
            else targetFonts.RemoveAttribute(W, "hint");
            SetThemeVisualChild(properties, targetFonts);
        }
        SetThemeVisualChild(properties, visual.WChild("sz"));
        SetThemeVisualChild(properties, visual.WChild("szCs"));
        bool link = run.Ancestor(W, "hyperlink").Exists ||
            characterStyles.Any(style => style.WAttr("styleId") is "Hyperlink" or "FollowedHyperlink");
        if (link) {
            OfficeXmlNode color = properties.CreateElement(W, "color");
            color.SetAttribute(W, "val", theme.TextStyle.LinkColor.Resolve(theme).ToRgbHex());
            SetThemeVisualChild(properties, color);
        } else {
            SetThemeVisualChild(properties, visual.WChild("color"));
        }

        return new AppliedThemeBold(
            ApplyThemeRoleBold(properties, visual, "b", previous.Latin, characterStyles, paragraphStyles, tableSources, defaults, role),
            ApplyThemeRoleBold(properties, visual, "bCs", previous.Complex, characterStyles, paragraphStyles, tableSources, defaults, role));

        static bool Enabled(OfficeXmlNode value) => value.OnOff() == true;
    }

    private static bool? ApplyThemeRoleBold(OfficeXmlNode properties, OfficeXmlNode appearance, string name, bool? previous,
        OfficeXmlNode[] characterStyles, OfficeXmlNode[] paragraphStyles, OfficeXmlNode[] tableSources,
        OfficeXmlNode defaults, ThemeTextRole role) {
        OfficeXmlNode direct = properties.WChild(name);
        bool owned = previous.HasValue && direct.Exists && direct.OnOff() == previous.Value;
        if (direct.Exists && !owned) return null;
        if (owned) direct.RemoveKeepingLeadingMarkup();
        bool heading = role >= ThemeTextRole.Heading1 && role <= ThemeTextRole.Heading9 || role == ThemeTextRole.Title;
        IEnumerable<OfficeXmlNode> authoredCharacters = characterStyles.Where(style => !heading || !IsThemeHeadingCharacter(style.WAttr("styleId")));
        IEnumerable<OfficeXmlNode> authoredParagraphs = paragraphStyles.Where(style => !heading || BuiltInThemeStyleId(style) is not { } builtIn ||
            builtIn != "Title" && !WordThemeDefaults.TryHeadingLevel(builtIn, out _));
        bool tableRole = role == ThemeTextRole.Table || role == ThemeTextRole.TableHeader;
        bool hasAuthoredReset = authoredParagraphs.Any(style => Read(style.WChild("rPr")).HasValue) ||
            tableSources.Any(source => (!tableRole || source.Ancestor(W, "style").WAttr("styleId") != WordThemeDefaults.TableStyleId) && Read(source).HasValue);
        bool? character = ResolveCharacterToggle(characterStyles.Select(style => style.WChild("rPr")));
        bool enabled = Read(defaults) == true;
        if (enabled || hasAuthoredReset || ResolveCharacterToggle(authoredCharacters.Select(style => style.WChild("rPr"))) == true) {
            // The nearest paragraph or table declaration sets bold. Character style declarations toggle it.
            bool? table = tableSources.Select(Read).FirstOrDefault(value => value.HasValue);
            bool? paragraph = paragraphStyles.Select(style => Read(style.WChild("rPr"))).FirstOrDefault(value => value.HasValue);
            if (table.HasValue) enabled = table.Value;
            if (paragraph.HasValue) enabled = paragraph.Value;
            if (character == true) enabled = !enabled;
            OfficeXmlNode value = properties.CreateElement(W, name);
            value.SetAttribute(W, "val", enabled ? "true" : "false");
            SetThemeVisualChild(properties, value);
            return null;
        }
        OfficeXmlNode visual = appearance.WChild(name);
        if (visual.IsNone) return null;
        SetThemeVisualChild(properties, visual);
        return visual.OnOff();

        bool? Read(OfficeXmlNode source) => source.WChild(name).OnOff();

        bool? ResolveCharacterToggle(IEnumerable<OfficeXmlNode> sources) {
            bool? result = null;
            foreach (OfficeXmlNode source in sources) {
                if (Read(source) is not bool declared) continue;
                result ??= false;
                if (declared) result = !result.Value;
            }
            return result;
        }
    }

    private static bool IsThemeHeadingCharacter(string? id) => id != null && id.EndsWith("Char", StringComparison.Ordinal) &&
        WordThemeDefaults.TryHeadingLevel(id.Substring(0, id.Length - 4), out _);

    private static readonly string[] ThemeFontSlots = { "ascii", "hAnsi", "eastAsia", "cs" };

    private static string ThemeFontSelector(string slot) => slot == "cs" ? "cstheme" : slot + "Theme";

    private static OfficeXmlNode ResolveThemeSourceFonts(IEnumerable<OfficeXmlNode> sources) {
        OfficeXmlNode[] fonts = sources.Select(source => source.WChild("rFonts")).Where(font => font.Exists).ToArray();
        OfficeXmlNode resolved = OfficeXmlNode.None.CreateElement(W, "rFonts");
        string? hint = fonts.Select(font => font.WAttr("hint")).FirstOrDefault(value => value != null);
        if (hint != null) resolved.SetAttribute(W, "hint", hint);
        foreach (string slot in ThemeFontSlots) {
            string selector = ThemeFontSelector(slot);
            foreach (OfficeXmlNode source in fonts) {
                string? literal = source.WAttr(slot);
                string? theme = source.WAttr(selector);
                if (string.IsNullOrEmpty(literal) && string.IsNullOrEmpty(theme)) continue;
                if (!string.IsNullOrEmpty(literal)) resolved.SetAttribute(W, slot, literal!);
                if (!string.IsNullOrEmpty(theme)) resolved.SetAttribute(W, selector, theme!);
                break;
            }
        }
        return resolved;
    }

    private static bool HasAuthoredSemanticFont(OfficeXmlNode fonts, OfficeXmlNode fontTable, IEnumerable<string> slots) {
        foreach (string slot in slots) {
            if (!string.IsNullOrEmpty(fonts.WAttr(ThemeFontSelector(slot)))) continue;
            string? family = fonts.WAttr(slot);
            if (string.IsNullOrWhiteSpace(family)) continue;
            if (OfficeDocumentFontSubstitutions.PreservesSemanticFont(family!)) return true;
            OfficeXmlNode declared = fontTable.ModelChildren("font")
                .FirstOrDefault(font => string.Equals(font.WAttr("name"), family, StringComparison.OrdinalIgnoreCase));
            if (declared.WChild("pitch").WVal() == "fixed" || declared.WChild("charset").WVal() == "02") return true;
        }
        return false;
    }

    private static OfficeXmlNode FreezeThemeFontReferences(OfficeXmlNode fonts, OfficeXmlNode scheme) {
        OfficeXmlNode frozen = fonts.Clone();
        foreach (string slot in ThemeFontSlots) {
            string selector = ThemeFontSelector(slot);
            string? value = fonts.WAttr(selector);
            OfficeXmlNode collection = value?.StartsWith("major", StringComparison.Ordinal) == true ? scheme.Child(A, "majorFont") :
                value?.StartsWith("minor", StringComparison.Ordinal) == true ? scheme.Child(A, "minorFont") : default;
            string script = slot == "eastAsia" ? "ea" : slot == "cs" ? "cs" : "latin";
            string? family = collection.Child(A, script).Attribute("typeface");
            if (string.IsNullOrWhiteSpace(family)) family = collection.Child(A, "latin").Attribute("typeface");
            if (string.IsNullOrWhiteSpace(family)) continue;
            frozen.RemoveAttribute(W, selector);
            frozen.SetAttribute(W, slot, family!);
        }
        string? fallback = frozen.WAttr("ascii") ?? frozen.WAttr("hAnsi");
        if (!string.IsNullOrWhiteSpace(fallback)) {
            foreach (string slot in ThemeFontSlots) {
                if (string.IsNullOrEmpty(frozen.WAttr(slot)) && string.IsNullOrEmpty(frozen.WAttr(ThemeFontSelector(slot))))
                    frozen.SetAttribute(W, slot, fallback!);
            }
        }
        return frozen;
    }
}
