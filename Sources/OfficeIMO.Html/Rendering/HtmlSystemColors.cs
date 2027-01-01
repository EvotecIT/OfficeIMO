using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// CSS system colors in the light scheme that pages are printed in. Office writes windowtext for every line
/// of the tables it exports, and CSS Color 4 maps such older names to the current ones.
/// </summary>
internal static class HtmlSystemColors {
    private static readonly OfficeColor Black = OfficeColor.Black, White = OfficeColor.White;
    private static readonly OfficeColor Gray = OfficeColor.FromRgb(128, 128, 128), Face = OfficeColor.FromRgb(239, 239, 239);

    private static readonly Dictionary<string, OfficeColor> Colors = new(StringComparer.OrdinalIgnoreCase) {
        ["AccentColor"] = OfficeColor.FromRgb(0, 117, 255),
        ["AccentColorText"] = White,
        ["ActiveText"] = OfficeColor.FromRgb(255, 0, 0),
        ["ButtonBorder"] = Black,
        ["ButtonFace"] = Face,
        ["ButtonText"] = Black,
        ["Canvas"] = White,
        ["CanvasText"] = Black,
        ["Field"] = White,
        ["FieldText"] = Black,
        ["GrayText"] = Gray,
        ["Highlight"] = OfficeColor.FromRgb(179, 215, 255),
        ["HighlightText"] = Black,
        ["LinkText"] = OfficeColor.FromRgb(0, 0, 238),
        ["Mark"] = OfficeColor.FromRgb(255, 255, 0),
        ["MarkText"] = Black,
        ["SelectedItem"] = OfficeColor.FromRgb(179, 215, 255),
        ["SelectedItemText"] = Black,
        ["VisitedText"] = OfficeColor.FromRgb(85, 26, 139),
        // Names that CSS Color 4 deprecates and maps to the ones above.
        ["ActiveBorder"] = Black,
        ["ActiveCaption"] = White,
        ["AppWorkspace"] = White,
        ["Background"] = White,
        ["ButtonHighlight"] = Face,
        ["ButtonShadow"] = Face,
        ["CaptionText"] = Black,
        ["InactiveBorder"] = Black,
        ["InactiveCaption"] = White,
        ["InactiveCaptionText"] = Gray,
        ["InfoBackground"] = White,
        ["InfoText"] = Black,
        ["Menu"] = White,
        ["MenuText"] = Black,
        ["Scrollbar"] = White,
        ["ThreeDDarkShadow"] = Black,
        ["ThreeDFace"] = Face,
        ["ThreeDHighlight"] = Black,
        ["ThreeDLightShadow"] = Black,
        ["ThreeDShadow"] = Black,
        ["Window"] = White,
        ["WindowFrame"] = Black,
        ["WindowText"] = Black
    };

    internal static bool TryGet(string name, out OfficeColor color) => Colors.TryGetValue(name, out color);
}
