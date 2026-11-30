using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Uses declared headers or an active first-row region in the existing table style.</summary>
    internal static bool IsThemeHeaderCell(TableCell cell) {
        TableRow? row = cell.Ancestors<TableRow>().FirstOrDefault();
        Table? table = row?.Ancestors<Table>().FirstOrDefault();
        if (row == null || table == null) return false;
        TableHeader? declared = row.TableRowProperties?.GetFirstChild<TableHeader>();
        if (declared != null && WordTableRow.ReadOnOff(OfficeXmlNode.FromSdk(declared))) return true;
        OfficeXmlNode tableNode = OfficeXmlNode.FromSdk(table);
        object? firstRow = WordTableXml.Rows(tableNode).FirstOrDefault(static node => node.SdkElement is TableRow).SdkElement;
        if (!ReferenceEquals(firstRow, row) || !WordTable.HasFirstRowFormatting(tableNode)) return false;
        // Native first-row look defaults select style regions; they do not declare a header by themselves.
        OpenXmlPartRootElement? root = table.Ancestors<OpenXmlPartRootElement>().LastOrDefault();
        Styles? styles = (root?.OpenXmlPart?.OpenXmlPackage as WordprocessingDocument)?.MainDocumentPart?.StyleDefinitionsPart?.Styles;
        string? styleId = table.GetFirstChild<TableProperties>()?.TableStyle?.Val?.Value;
        return WordStyleCatalog.ForLoaded(styles).EnumerateChain(styleId, StyleValues.Table)
            .Any(style => style.Elements<TableStyleProperties>().Any(part => part.Type?.Value == TableStyleOverrideValues.FirstRow));
    }

    private static void ApplyThemeTable(Table table, OfficeTheme theme) {
        OfficeXmlNode context = OfficeXmlNode.FromSdk(new Styles());
        var appearance = (Style)WordThemeDefaults.CreateTableStyle(context, theme).SdkElement!;
        StyleTableProperties tableVisuals = appearance.StyleTableProperties!;
        TableProperties properties = table.GetFirstChild<TableProperties>() ?? table.PrependChild(new TableProperties());
        SetThemeVisualChild(properties, tableVisuals.TableBorders!);
        TableCellMarginDefault padding = tableVisuals.TableCellMarginDefault!;
        SetThemeVisualChild(properties, padding);
        properties.Shading = new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = "FFFFFF" };
        TableStyleProperties header = appearance.Elements<TableStyleProperties>().Single(part => part.Type?.Value == TableStyleOverrideValues.FirstRow);
        int bodyIndex = 0;
        foreach (OfficeXmlNode row in WordTableXml.Rows(OfficeXmlNode.FromSdk(table))) {
            if (row.SdkElement is not TableRow) continue;
            TableCell[] cells = WordTableXml.Cells(row).Select(static node => node.SdkElement).OfType<TableCell>().ToArray();
            bool isHeader = cells.Length > 0 && IsThemeHeaderCell(cells[0]);
            string fill = isHeader ? theme.TableStyle.HeaderFill.Resolve(theme).ToRgbHex() :
                theme.TableStyle.Banding && bodyIndex % 2 == 1
                    ? (theme.IsDark ? OfficeTheme.Modern.TableStyle.BandFill : theme.TableStyle.BandFill).Resolve(theme).ToRgbHex() : "FFFFFF";
            foreach (TableCell cell in cells) {
                TableCellProperties cellProperties = cell.TableCellProperties ??= new TableCellProperties();
                cellProperties.Shading = new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = fill };
                cellProperties.TableCellBorders?.Remove();
                if (isHeader)
                    cellProperties.TableCellBorders = (TableCellBorders)header.TableStyleConditionalFormattingTableCellProperties!.TableCellBorders!.CloneNode(true);
                cellProperties.TableCellMargin = new TableCellMargin(
                    padding.TopMargin!.CloneNode(true),
                    new LeftMargin { Width = padding.GetFirstChild<TableCellLeftMargin>()!.Width!.Value.ToString(CultureInfo.InvariantCulture), Type = TableWidthUnitValues.Dxa },
                    padding.BottomMargin!.CloneNode(true),
                    new RightMargin { Width = padding.GetFirstChild<TableCellRightMargin>()!.Width!.Value.ToString(CultureInfo.InvariantCulture), Type = TableWidthUnitValues.Dxa });
            }
            if (!isHeader) bodyIndex++;
        }
    }
}
