using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    /// <summary>
    /// Words the chart renderer does not draw: data labels with text of their own, the label of the display units and
    /// text boxes placed inside the chart.
    /// </summary>
    internal IReadOnlyList<string> GetUndrawnWords() {
        var words = new List<string>();
        if (_chartEx != null) return words;
        ExcelPartRef part = ChartPart;
        foreach (OfficeXmlNode node in ExcelDrawingMarkup.Descendants(part.Root)) {
            if (node.NamespaceId != C || node.LocalName is not ("dLbl" or "dispUnitsLbl") || node.Child(C, "delete").BooleanAttribute("val") == true) continue;
            OfficeXmlNode text = node.Child(C, "tx");
            Add(words, ExcelSheet.ReadParagraphs(text));
            // A label can also show a cell, whose text the chart keeps a copy of.
            foreach (OfficeXmlNode point in ExcelDrawingMarkup.Descendants(text.Child(C, "strRef").Child(C, "strCache"))) {
                if (point.Is(C, "pt")) Add(words, point.Child(C, "v").InnerText);
            }
        }
        Add(words, ExcelSheet.ReadParagraphs(part.GetPartById(part.Root.Child(C, "userShapes").Attribute(OfficeXmlNamespaces.Relationships, "id")).Root));
        return words;
    }

    /// <summary>The axis titles and trendline names, which text exports without a drawn chart have to spell out.</summary>
    internal IReadOnlyList<string> GetAxisAndTrendlineWords() {
        var words = new List<string>();
        foreach (OfficeXmlNode node in ExcelDrawingMarkup.Descendants(ChartPart.Root)) {
            if (node.Is(C, "trendline")) Add(words, node.Child(C, "name").InnerText);
            else if (node.Is(C, "title") && node.Parent.LocalName is "valAx" or "catAx" or "dateAx" or "serAx") Add(words, ExcelSheet.ReadParagraphs(node));
        }
        return words;
    }

    /// <summary>
    /// Series names and categories stored only in the chart, or taken from another workbook, which no worksheet cell shows.
    /// </summary>
    internal IReadOnlyList<string> GetWordsStoredInChart() {
        var words = new List<string>();
        foreach (OfficeXmlNode node in ExcelDrawingMarkup.Descendants(ChartPart.Root)) {
            if (node.Is(C, "tx") && node.Parent.Is(C, "ser")) Add(words, node.Child(C, "v").InnerText);
            else if (node.Is(C, "pt") && (node.Parent.Is(C, "strLit") || node.Parent.Is(C, "strCache")
                && !node.Parent.Parent.Parent.Parent.Is(C, "dLbl")
                && node.Parent.Parent.Child(C, "f").InnerText?.IndexOf('[') >= 0)) Add(words, node.Child(C, "v").InnerText);
        }
        return words;
    }

    /// <summary>
    /// Everything a chart says, by what it is, for a chart sheet, which has no cells that show it. Returns null when the chart
    /// has no series and so only stands in for a chart that could not be read.
    /// </summary>
    internal IReadOnlyList<(string Label, string Text)>? GetChartSheetWords() {
        OfficeXmlNode root = ChartPart.Root;
        if (!ExcelDrawingMarkup.Descendants(root).Any(static node => node.Is(C, "ser"))) return null;
        OfficeOpenXmlChartWords words = OfficeOpenXmlChartWords.Read(root);
        var other = GetAxisAndTrendlineWords().Concat(GetUndrawnWords()).Where(word => !words.AxisTitles.Contains(word)).Distinct(StringComparer.Ordinal);
        return new (string Label, string Text)[] {
            ("Chart", words.Title ?? string.Empty), ("Axis titles", string.Join("; ", words.AxisTitles)), ("Series", string.Join("; ", words.Series)),
            ("Categories", string.Join("; ", words.Categories)), ("Chart text", string.Join("; ", other))
        }.Where(static line => !string.IsNullOrWhiteSpace(line.Text)).ToArray();
    }

    private static void Add(List<string> words, string? text) {
        if (!string.IsNullOrWhiteSpace(text)) words.Add(text!);
    }
}
