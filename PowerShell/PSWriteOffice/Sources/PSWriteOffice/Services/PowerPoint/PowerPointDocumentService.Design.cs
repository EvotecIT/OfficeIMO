using OfficeIMO.PowerPoint;

namespace PSWriteOffice.Services.PowerPoint;

public static partial class PowerPointDocumentService {
    /// <summary>Translates PowerShell design choices to the native brief while retaining the document theme.</summary>
    internal static PowerPointDeckDesign CreateDesign(PowerPointDocument document, PowerPointCreativeDirectionPack style,
        string? purpose, PowerPointAutoLayoutStrategy? strategy, string? seed) {
        var theme = document.GetTheme();
        var brief = PowerPointDesignBrief.FromBrand(theme.Palette.Accent1, seed ?? "document", purpose);
        if (style == PowerPointCreativeDirectionPack.Auto && purpose == null) brief.AddDirection(PowerPointDesignDirection.Structured);
        if (style != PowerPointCreativeDirectionPack.Auto) brief.CreativeDirectionPack(style);
        if (strategy.HasValue) brief.LayoutStrategy(strategy.Value);
        brief.Fonts(theme.Fonts.Heading.Family, theme.Fonts.Body.Family);
        var design = brief.CreateDesign();
        // The brief selects composition intent. Theme remains the user's palette and typeface choice.
        design.Theme.AccentColor = theme.Palette.Accent1;
        design.Theme.Accent2Color = theme.Palette.Accent2;
        design.Theme.Accent3Color = theme.Palette.Accent3;
        return design;
    }
}
