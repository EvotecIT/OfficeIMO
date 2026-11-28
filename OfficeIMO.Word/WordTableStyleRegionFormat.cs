using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>A region of a table that a table style can format separately.</summary>
public enum WordTableStyleRegion {
    /// <summary>Every cell of the table.</summary>
    WholeTable,
    /// <summary>The header row. Tables show it when their first-row look is on.</summary>
    FirstRow,
    /// <summary>The total row. Tables show it when their last-row look is on.</summary>
    LastRow,
    /// <summary>The first column.</summary>
    FirstColumn,
    /// <summary>The last column.</summary>
    LastColumn,
    /// <summary>Odd rows when rows are banded.</summary>
    BandedRows,
    /// <summary>Odd columns when columns are banded.</summary>
    BandedColumns
}

/// <summary>The text and cell formatting a table style applies to one <see cref="WordTableStyleRegion"/>.</summary>
/// <remarks>As on <see cref="WordStyle"/>, <see langword="null"/> inherits and assigning it removes the declaration.</remarks>
public sealed class WordTableStyleRegionFormat {
    private readonly WordStyle _style;

    internal WordTableStyleRegionFormat(WordStyle style, WordTableStyleRegion region) {
        _style = style;
        Region = region;
    }

    /// <summary>Gets the region this format applies to.</summary>
    public WordTableStyleRegion Region { get; }

    private static readonly OfficeXmlChildOrder StyleOrder = new(
        new[] { W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W, W },
        new[] { "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden",
            "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid",
            "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr" },
        new[] { 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21 });
    private static readonly OfficeXmlChildOrder RegionOrder = new(
        new[] { W, W, W, W, W }, new[] { "pPr", "rPr", "tblPr", "trPr", "tcPr" }, new[] { 0, 1, 2, 3, 4 });

    private OfficeXmlNode StyleNode => OfficeXmlNode.FromSdk(_style.Element);

    /// <summary>Gets or sets bold text.</summary>
    public bool? Bold {
        get => RunNode.WChild("b").OnOff();
        set => SetEmphasis("b", "bCs", value);
    }

    /// <summary>Gets or sets italic text.</summary>
    public bool? Italic {
        get => RunNode.WChild("i").OnOff();
        set => SetEmphasis("i", "iCs", value);
    }

    /// <summary>Gets or sets the text colour.</summary>
    public OfficeColor? Color {
        get {
            OfficeXmlNode color = RunNode.WChild("color");
            return Helpers.ParseNativeColor(ResolveTheme(color, "themeColor", "themeTint", "themeShade") ?? color.WVal());
        }
        set {
            _style.EnsureEditable();
            OfficeXmlNode run = EnsureProperties("rPr");
            RemoveChildren(run, "color");
            if (value.HasValue) WordXmlEdits.ReplaceChild(run, "color", WRPrView.Order, value.Value.ToRgbHex());
            Prune();
        }
    }

    /// <summary>Gets or sets the cell background colour.</summary>
    public OfficeColor? FillColor {
        get {
            OfficeXmlNode shading = CellNode.WChild("shd");
            if (shading.IsNone) return null;
            string pattern = shading.WVal() ?? "clear";
            if (pattern.Equals("nil", StringComparison.OrdinalIgnoreCase)) return null;
            OfficeColor? background = Helpers.ParseNativeColor(ResolveTheme(shading, "themeFill", "themeFillTint", "themeFillShade"))
                ?? Helpers.ParseNativeColor(shading.WAttr("fill"));
            if (pattern.Equals("clear", StringComparison.OrdinalIgnoreCase)) return background;
            OfficeColor foreground = Helpers.ParseNativeColor(ResolveTheme(shading, "themeColor", "themeTint", "themeShade"))
                ?? Helpers.ParseNativeColor(shading.WAttr("color")) ?? OfficeColor.Black;
            return WordRunFormatting.ResolvePatternedShadingColor(pattern, foreground, background ?? OfficeColor.White);
        }
        set {
            _style.EnsureEditable();
            OfficeXmlNode cell = EnsureProperties("tcPr");
            RemoveChildren(cell, "shd");
            if (value.HasValue) {
                OfficeXmlNode shading = WordXmlEdits.ReplaceChild(cell, "shd", WTcPrView.Order, "clear");
                shading.SetAttribute(W, "color", "auto");
                shading.SetAttribute(W, "fill", value.Value.ToRgbHex());
            }
            Prune();
        }
    }

    private string? OverrideType => Region switch {
        WordTableStyleRegion.WholeTable => null,
        WordTableStyleRegion.FirstRow => "firstRow",
        WordTableStyleRegion.LastRow => "lastRow",
        WordTableStyleRegion.FirstColumn => "firstCol",
        WordTableStyleRegion.LastColumn => "lastCol",
        WordTableStyleRegion.BandedRows => "band1Horz",
        WordTableStyleRegion.BandedColumns => "band1Vert",
        _ => throw new ArgumentOutOfRangeException(nameof(Region))
    };

    private OfficeXmlNode FindRegion() {
        string? type = OverrideType;
        return type == null ? default : StyleNode.WElements("tblStylePr").FirstOrDefault(region => region.WAttr("type") == type);
    }

    private OfficeXmlNode RunNode => (OverrideType == null ? StyleNode : FindRegion()).WChild("rPr");
    private OfficeXmlNode CellNode => (OverrideType == null ? StyleNode : FindRegion()).WChild("tcPr");

    private OfficeXmlNode EnsureProperties(string name) {
        OfficeXmlNode style = StyleNode;
        string? type = OverrideType;
        if (type == null) return style.GetOrAddChild(W, name, StyleOrder);

        OfficeXmlNode region = FindRegion();
        if (region.IsNone) {
            region = WordTableXml.AppendContent(style, "tblStylePr");
            region.SetAttribute(W, "type", type);
        }
        return region.GetOrAddChild(W, name, RegionOrder);
    }

    private string? ResolveTheme(OfficeXmlNode element, string selector, string tint, string shade) {
        string? theme = element.WAttr(selector);
        return theme == null ? null :
            WordRunFormatting.ResolveThemeColorHex(theme, element.WAttr(tint), element.WAttr(shade), _style.Document);
    }

    private void SetEmphasis(string name, string complexName, bool? value) {
        _style.EnsureEditable();
        OfficeXmlNode run = EnsureProperties("rPr");
        RemoveChildren(run, name);
        RemoveChildren(run, complexName);
        if (value.HasValue) {
            string? token = value.Value ? null : "false";
            WordXmlEdits.ReplaceChild(run, name, WRPrView.Order).SetAttribute(W, "val", token);
            WordXmlEdits.ReplaceChild(run, complexName, WRPrView.Order).SetAttribute(W, "val", token);
        }
        Prune();
    }

    private static void RemoveChildren(OfficeXmlNode parent, string name) {
        foreach (OfficeXmlNode child in parent.WElements(name).ToArray()) child.Remove();
    }

    private void Prune() {
        OfficeXmlNode run = RunNode;
        if (run.Exists && run.FirstChild.IsNone) run.Remove();
        OfficeXmlNode cell = CellNode;
        if (cell.Exists && cell.FirstChild.IsNone) cell.Remove();
        OfficeXmlNode region = FindRegion();
        if (region.Exists && region.FirstChild.IsNone) region.Remove();
    }
}
