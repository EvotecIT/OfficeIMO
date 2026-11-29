using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordThemeDefaults {
    private static readonly OfficeXmlChildOrder StylePropertyOrder = WordXml.ChildOrder(W,
        "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden", "unhideWhenUsed",
        "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid",
        "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr");

    internal static OfficeXmlNode AddBodyFonts(OfficeXmlNode run) {
        OfficeXmlNode fonts = AddThemeFonts(run, major: false);
        fonts.SetAttribute(W, "asciiTheme", "minorAscii");
        return fonts;
    }

    internal static OfficeXmlNode CreateBody(OfficeXmlNode context, OfficeTheme theme) {
        OfficeXmlNode style = context.CreateElement(W, "style");
        AddSpacing(Add(style, "pPr"), Twips(theme.Spacing.ParagraphBefore.ToPoints()), Twips(theme.Spacing.ParagraphAfter.ToPoints()),
            Math.Round(theme.TextStyle.LineSpacing * 240D, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture));
        OfficeXmlNode run = Add(style, "rPr");
        AddBodyFonts(run);
        Add(run, "color", PageText(theme).ToRgbHex());
        AddSize(run, HalfPoints(theme.TypeScale.Body));
        return style;
    }

    /// <summary>Creates the table text defaults consumed by the Markdown importer's existing Word style API.</summary>
    internal static Style CreateTableTextStyle(OfficeTheme theme, bool header) =>
        (Style)CreateTableTextStyle(OfficeXmlNode.FromSdk(new Styles()), theme, header).SdkElement!;

    /// <summary>Projects a table text default onto an authored run in the Markdown importer.</summary>
    internal static void SetVisualChild(OpenXmlCompositeElement target, OpenXmlElement value) =>
        SetVisualChild(OfficeXmlNode.FromSdk(target), OfficeXmlNode.FromSdk(value), WRPrView.Order);

    /// <summary>Creates table body or header typography for existing content.</summary>
    internal static OfficeXmlNode CreateTableTextStyle(OfficeXmlNode context, OfficeTheme theme, bool header) {
        OfficeXmlNode table = CreateTableStyle(context, theme);
        OfficeXmlNode run = table.WChild("rPr");
        run.WChild("rFonts").Remove();
        OfficeXmlNode replacement = context.CreateElement(W, "rFonts");
        OfficeXmlNode fonts = run.InsertBefore(replacement, run.FirstChild);
        fonts.SetAttribute(W, "asciiTheme", "minorAscii");
        fonts.SetAttribute(W, "hAnsiTheme", "minorHAnsi");
        fonts.SetAttribute(W, "eastAsiaTheme", "minorEastAsia");
        fonts.SetAttribute(W, "cstheme", "minorBidi");
        if (header) {
            foreach (OfficeXmlNode region in table.Children(W, "tblStylePr")) {
                if (region.WAttr("type") != "firstRow") continue;
                foreach (OfficeXmlNode visual in region.WChild("rPr").Children()) SetVisualChild(run, visual, WRPrView.Order);
                break;
            }
        }
        return table;
    }

    /// <summary>Updates role definitions while preserving identity, inheritance and default flags.</summary>
    internal static void ApplyCreationTypography(OfficeXmlNode styles, OfficeTheme theme) {
        foreach (OfficeXmlNode existing in styles.Children(W, "style")) {
            string? type = existing.WAttr("type");
            string? id = existing.WAttr("styleId");
            if (type == "paragraph") {
                id = WordBuiltInStyleNames.Classify(id, existing.WChild("name").WVal(), type) ?? id;
            }

            OfficeXmlNode appearance = default;
            if (id == "Normal" || type == "paragraph" && WordXml.ParseOnOff(existing.WAttr("default")) == true) {
                appearance = CreateBody(styles, theme);
            } else if (id == "Title") {
                appearance = CreateTitle(styles, theme);
            } else if (id == "Subtitle") {
                appearance = CreateSubtitle(styles, theme);
            } else if (TryHeadingLevel(id, out int level)) {
                appearance = CreateHeading(styles, level, theme);
            } else if (id != null && id.EndsWith("Char", StringComparison.Ordinal) && TryHeadingLevel(id.Substring(0, id.Length - 4), out level)) {
                appearance = CreateHeadingCharacter(styles, level, theme);
            }
            if (appearance.IsNone) continue;

            OfficeXmlNode run = existing.GetOrAddChild(W, "rPr", StylePropertyOrder);
            foreach (OfficeXmlNode child in appearance.WChild("rPr").Children()) SetVisualChild(run, child, WRPrView.Order);
            OfficeXmlNode spacing = appearance.WChild("pPr").WChild("spacing");
            if (spacing.Exists) SetVisualChild(existing.GetOrAddChild(W, "pPr", StylePropertyOrder), spacing, WPPrView.Order);
        }
    }

    internal static bool TryHeadingLevel(string? id, out int level) {
        level = 0;
        if (id is not { Length: 8 } || !id.StartsWith("Heading", StringComparison.Ordinal) || id[7] < '1' || id[7] > '9') return false;
        level = id[7] - '0';
        return true;
    }

    internal static void SetVisualChild(OfficeXmlNode target, OfficeXmlNode value, OfficeXmlChildOrder order) {
        target.RemoveChildren(value.NamespaceId, value.LocalName);
        target.InsertOrdered(value.Clone(), order);
    }
}
