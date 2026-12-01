using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private static readonly OfficeXmlChildOrder ThemeBorderOrder = WordXml.ChildOrder(W,
        "top", "left", "bottom", "right", "between", "bar");

    private static void ApplyThemeParagraph(OfficeXmlNode paragraph, ThemeTextRole role, OfficeXmlNode appearance, OfficeTheme theme) {
        OfficeXmlNode properties = paragraph.GetOrPrependChild(W, "pPr");
        SetThemeVisualChild(properties, appearance.WChild("pPr").WChild("spacing"));
        if (role == ThemeTextRole.Code) {
            SetThemeShading(properties, WPPrView.Order,
                (theme.IsDark ? OfficeTheme.Modern.Surfaces.Surface : theme.Surfaces.Surface).Resolve(theme).ToRgbHex());
        }
        if (role == ThemeTextRole.Title || role == ThemeTextRole.Footer) {
            OfficeThemeRule rule = role == ThemeTextRole.Title ? theme.TextStyle.TitleRule : theme.Footer.Rule;
            OfficeXmlNode borders = properties.WChild("pBdr");
            if (borders.IsNone) borders = WordXmlEdits.ReplaceChildPreservingMarkup(properties, "pBdr", WPPrView.Order);
            OfficeXmlNode border = WordXmlEdits.ReplaceChildPreservingMarkup(borders, role == ThemeTextRole.Title ? "bottom" : "top",
                ThemeBorderOrder, rule.IsVisible ? "single" : "nil");
            border.SetAttribute(W, "color", rule.Color.Resolve(theme).ToRgbHex());
            border.SetAttribute(W, "sz", WordThemeDefaults.EighthPoints(rule.Width.ToPoints()).ToString(CultureInfo.InvariantCulture));
        }
    }
}
