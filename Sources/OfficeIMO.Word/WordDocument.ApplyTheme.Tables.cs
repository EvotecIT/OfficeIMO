using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Uses declared headers or an active first-row region in the existing table style.</summary>
    internal static bool IsThemeHeaderCell(OfficeXmlNode cell, OfficeXmlNode styles) {
        OfficeXmlNode row = cell.Ancestor(W, "tr");
        OfficeXmlNode table = row.Ancestor(W, "tbl");
        if (row.IsNone || table.IsNone) return false;
        if (WordTableRow.ReadOnOff(row.WChild("trPr").WChild("tblHeader"))) return true;
        if (WordTableXml.Rows(table).FirstOrDefault() != row || !WordTable.HasFirstRowFormatting(table)) return false;
        // Native first-row look defaults select style regions; they do not declare a header by themselves.
        string? styleId = table.WChild("tblPr").WChild("tblStyle").WVal();
        return WordRunFormatting.GetStyleChain(styles, styleId, "table")
            .Any(style => style.ModelChildren("tblStylePr").Any(region => region.WAttr("type") == "firstRow"));
    }

    private static void ApplyThemeTable(OfficeXmlNode table, OfficeXmlNode styles, OfficeTheme theme) {
        OfficeXmlNode context = OfficeXmlNode.None.CreateElement(W, "styles");
        OfficeXmlNode appearance = WordThemeDefaults.CreateTableStyle(context, theme);
        OfficeXmlNode tableVisuals = appearance.WChild("tblPr");
        OfficeXmlNode properties = table.GetOrPrependChild(W, "tblPr");
        SetThemeVisualChild(properties, tableVisuals.WChild("tblBorders"));
        OfficeXmlNode padding = tableVisuals.WChild("tblCellMar");
        SetThemeVisualChild(properties, padding);
        SetThemeShading(properties, WTblPrView.Order, "FFFFFF");
        OfficeXmlNode header = appearance.ModelChildren("tblStylePr").Single(region => region.WAttr("type") == "firstRow");
        int bodyIndex = 0;
        foreach (OfficeXmlNode row in WordTableXml.Rows(table)) {
            OfficeXmlNode[] cells = WordTableXml.Cells(row).ToArray();
            bool isHeader = cells.Length > 0 && IsThemeHeaderCell(cells[0], styles);
            string fill = isHeader ? theme.TableStyle.HeaderFill.Resolve(theme).ToRgbHex() :
                theme.TableStyle.Banding && bodyIndex % 2 == 1
                    ? (theme.IsDark ? OfficeTheme.Modern.TableStyle.BandFill : theme.TableStyle.BandFill).Resolve(theme).ToRgbHex() : "FFFFFF";
            foreach (OfficeXmlNode cell in cells) {
                OfficeXmlNode cellProperties = cell.GetOrPrependChild(W, "tcPr");
                SetThemeShading(cellProperties, WTcPrView.Order, fill);
                cellProperties.WChild("tcBorders").RemoveKeepingLeadingMarkup();
                if (isHeader) WordThemeDefaults.SetVisualChild(cellProperties, header.WChild("tcPr").WChild("tcBorders"), WTcPrView.Order);

                OfficeXmlNode margins = WordXmlEdits.ReplaceChildPreservingMarkup(cellProperties, "tcMar", WTcPrView.Order);
                foreach (string side in new[] { "top", "left", "bottom", "right" }) {
                    OfficeXmlNode margin = margins.Append(margins.CreateElement(W, side));
                    if (padding.WChild(side).WAttr("w") is { } width) margin.SetAttribute(W, "w", width);
                    margin.SetAttribute(W, "type", "dxa");
                }
            }
            if (!isHeader) bodyIndex++;
        }
    }
}
