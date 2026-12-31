using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>The words a chart or SmartArt diagram in a paragraph shows, for text outputs.</summary>
internal sealed class WordGraphicText {
    /// <summary>"chart" or "SmartArt", as reports name it.</summary>
    internal string Kind { get; private set; } = "chart";

    /// <summary>The chart itself, or null for a SmartArt diagram or a chart whose part is missing or damaged.</summary>
    internal WordChart? Source { get; private set; }

    /// <summary>The words of a chart, or null for a SmartArt diagram or a chart whose part is missing or damaged.</summary>
    internal OfficeOpenXmlChartWords? Chart { get; private set; }

    /// <summary>The texts of a SmartArt diagram's nodes, in reading order.</summary>
    internal IReadOnlyList<string> Nodes { get; private set; } = Array.Empty<string>();

    /// <summary>The axis titles, series and categories of a chart, one line each, or the nodes of a SmartArt diagram.</summary>
    internal IEnumerable<string> Lines => Chart is not { } chart ? Nodes : new[] {
        ("Axis titles", chart.AxisTitles), ("Series", chart.Series), ("Categories", chart.Categories)
    }.Where(group => group.Item2.Count > 0).Select(group => group.Item1 + ": " + string.Join("; ", group.Item2));

    /// <summary>Whether the paragraph shows a chart or SmartArt diagram.</summary>
    /// <param name="paragraph">The paragraph to look in.</param>
    /// <param name="textBoxes">Whether the paragraphs of its text boxes count too.</param>
    internal static bool IsIn(WordParagraph paragraph, bool textBoxes = false) => ShownDrawings(paragraph, textBoxes).Any();

    /// <summary>The charts and diagrams a paragraph shows, in document order, also inside groups and canvases. Those in the
    /// paragraphs of its text boxes are left out unless asked for. A graphic whose part is missing or damaged is listed
    /// without words.</summary>
    internal static IReadOnlyList<WordGraphicText> Read(WordParagraph paragraph, bool textBoxes = false) {
        var graphics = new List<WordGraphicText>();
        foreach (OfficeXmlNode drawing in ShownDrawings(paragraph, textBoxes)) {
            if (GraphicUri(drawing) == WordSmartArt.DiagramGraphicDataUri)
                Add("SmartArt", () => new WordGraphicText {
                    Kind = "SmartArt",
                    Nodes = OfficeOpenXmlChartWords.Distinct(new WordSmartArt(paragraph._document, paragraph, drawing).ReadShownTexts(), keepRepeated: true)
                });
            else
                Add("chart", () => {
                    var chart = new WordChart(paragraph._document, paragraph, drawing);
                    return new WordGraphicText { Source = chart, Chart = OfficeOpenXmlChartWords.Read(chart.WordsRoot) };
                });
        }
        return graphics;

        void Add(string kind, Func<WordGraphicText> read) {
            try {
                graphics.Add(read());
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException or EndOfStreamException
                                                    or FormatException or InvalidOperationException
                                                && exception is not OfficeLimitExceededException and not ObjectDisposedException) {
                graphics.Add(new WordGraphicText { Kind = kind });
            }
        }
    }

    private static string? GraphicUri(OfficeXmlNode drawing) => WordSmartArt.GraphicDataNode(drawing).Attribute("uri");

    // Word doesn't show a drawing between a field's begin and separate marks.
    private static IEnumerable<OfficeXmlNode> ShownDrawings(WordParagraph paragraph, bool textBoxes) =>
        Drawings(paragraph.Node().Elements(), textBoxes).Where(drawing => IsShown(paragraph.Node(), drawing));

    // A drawing in a text box is in a run of its own paragraph and in one of each paragraph around the box.
    private static bool IsShown(OfficeXmlNode paragraph, OfficeXmlNode drawing) {
        OfficeXmlNode run = default;
        for (OfficeXmlNode parent = drawing.Parent; parent.Exists; parent = parent.Parent) {
            if (parent.IsW("r")) run = parent;
            if (!parent.IsW("p")) continue;
            if (!WordComplexFieldRunVisibility.BeforeRun(parent, run).GetVisibleRun(run, out var shown).Exists ||
                shown?.Any(child => drawing.IsInside(child)) == false) return false;
            if (parent == paragraph) return true;
            run = default;
        }
        return false;
    }

    // The drawings and the graphic frames of groups and canvases that show a chart or diagram. Follows the branch Word shows
    // of each compatibility block, and leaves out deleted content.
    private static IEnumerable<OfficeXmlNode> Drawings(IEnumerable<OfficeXmlNode> content, bool textBoxes) {
        foreach (OfficeXmlNode element in content) {
            if (!WordXml.IsWordStoryMarkup(element) && !WordXml.IsLockedCanvas(element)) continue;
            if (element.LocalName == "extLst" || element.IsW("del") || element.IsW("moveFrom") || element.IsW("p") && !textBoxes) continue;
            // Chart data written into the drawing itself refers to no chart, and Word shows nothing for it.
            if ((element.IsW("drawing") || element.LocalName == "graphicFrame") &&
                (GraphicUri(element) is WordSmartArt.DiagramGraphicDataUri or OfficeOpenXmlChartExWriter.Namespace || WordChart.IsChartFrame(element))) {
                yield return element;
                continue;
            }
            OfficeXmlNode parent = element.Is(WordXml.Mc, "AlternateContent") ? WordAlternateContentResolver.SelectChartBranch(element) : element;
            if (parent.IsNone) continue;
            foreach (OfficeXmlNode drawing in Drawings(parent.Elements(), textBoxes)) yield return drawing;
        }
    }
}

public partial class WordChart {
    /// <summary>The root of the chart part this drawing shows, classic or Office 2016, or none.</summary>
    internal OfficeXmlNode WordsRoot => ChartExPart?.Root ?? ChartSpaceNode;
}

public partial class WordSmartArt {
    /// <summary>The text of every node and assistant, each node followed by the nodes below it.</summary>
    internal IEnumerable<string> ReadShownTexts() {
        XDocument data = LoadDiagramXDocument(GetDiagramDataPart());
        XNamespace dgm = DiagramGraphicDataUri;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        List<XElement> points = data.Descendants(dgm + "pt").Where(point => (string?)point.Attribute("type") is null or "node" or "asst").ToList();
        ILookup<string?, string?> children = data.Descendants(dgm + "cxn")
            .Where(connection => (string?)connection.Attribute("type") is null or "parOf")
            // Nodes with a damaged position keep their words and come last.
            .OrderBy(connection => long.TryParse((string?)connection.Attribute("srcOrd"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long order) ? order : long.MaxValue)
            .ToLookup(connection => (string?)connection.Attribute("srcId"), connection => (string?)connection.Attribute("destId"));
        var order = new Dictionary<string, int>(StringComparer.Ordinal);
        var pending = new Stack<string?>(data.Descendants(dgm + "pt").Where(point => (string?)point.Attribute("type") == "doc")
            .Select(point => (string?)point.Attribute("modelId")));
        while (pending.Count > 0) {
            if (pending.Pop() is not { } id || order.ContainsKey(id)) continue;
            order.Add(id, order.Count);
            foreach (string? child in children[id].Reverse()) pending.Push(child);
        }
        return points
            .OrderBy(point => (string?)point.Attribute("modelId") is { } id && order.TryGetValue(id, out int position) ? position : int.MaxValue)
            .Select(point => string.Join(" ", (point.Element(dgm + "t") ?? point.Element(dgm + "txBody"))?.Elements(a + "p")
                .Select(paragraph => string.Concat(paragraph.Elements().Select(item =>
                    item.Name == a + "br" ? " " : item.Name == a + "r" || item.Name == a + "fld" ? (string?)item.Element(a + "t") : null)))
                ?? Array.Empty<string>()));
    }
}
