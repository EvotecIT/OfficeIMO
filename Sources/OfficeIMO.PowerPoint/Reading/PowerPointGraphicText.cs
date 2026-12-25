using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

/// <summary>The words a chart or SmartArt diagram shows, read from its part for text outputs.</summary>
internal sealed class PowerPointGraphicText {
    internal string? Title { get; private set; }
    internal IReadOnlyList<string> AxisTitles { get; private set; } = Array.Empty<string>();
    internal IReadOnlyList<string> Series { get; private set; } = Array.Empty<string>();
    internal IReadOnlyList<string> Categories { get; private set; } = Array.Empty<string>();
    /// <summary>The texts of a SmartArt diagram's nodes, in reading order.</summary>
    internal IReadOnlyList<string> Nodes { get; private set; } = Array.Empty<string>();

    /// <summary>Whether the graphic's part is missing or damaged, so its words are not known.</summary>
    internal bool IsUnreadable { get; private set; }

    /// <summary>Everything above on one line each; empty when the graphic shows no words.</summary>
    internal IEnumerable<string> Lines => (Title == null ? Array.Empty<string>() : new[] { Title })
        .Concat(AxisTitles).Concat(Series).Concat(Categories).Concat(Nodes);

    /// <summary>The words of a loaded chart or SmartArt shape, or null for another shape.</summary>
    internal static PowerPointGraphicText? Read(PowerPointShape shape) => Read(() => shape switch {
        PowerPointChart chart => FromChart(chart.ChartSpaceNode),
        PowerPointSmartArt smartArt => FromNodes(smartArt.GetNodeTexts()),
        _ => null
    });

    /// <summary>A missing or damaged part gives an unreadable graphic, so one bad chart does not fail the whole
    /// presentation; going over a limit does, like in the other parts.</summary>
    internal static PowerPointGraphicText? Read(Func<PowerPointGraphicText?> source) {
        try {
            return source();
        } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException or EndOfStreamException
                                                or FormatException or InvalidOperationException
                                            && exception is not OfficeLimitExceededException and not ObjectDisposedException
                                            && !PowerPointSlideReader.IsPartSizeLimit(exception)) {
            return new PowerPointGraphicText { IsUnreadable = true };
        }
    }

    internal static PowerPointGraphicText FromDiagram(XDocument data) => FromNodes(PowerPointSmartArt.ReadNodeTexts(data));

    private static PowerPointGraphicText FromNodes(IEnumerable<string> nodes) => new() { Nodes = OfficeOpenXmlChartWords.Distinct(nodes, keepRepeated: true) };

    internal static PowerPointGraphicText FromChart(OfficeXmlNode chartSpace) {
        OfficeOpenXmlChartWords words = OfficeOpenXmlChartWords.Read(chartSpace);
        return new PowerPointGraphicText {
            Title = words.Title, AxisTitles = words.AxisTitles, Series = words.Series, Categories = words.Categories
        };
    }
}
