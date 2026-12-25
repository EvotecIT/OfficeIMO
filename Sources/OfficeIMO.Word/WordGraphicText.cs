using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>The words a chart or SmartArt diagram in a paragraph shows, for text outputs.</summary>
internal sealed class WordGraphicText {
    /// <summary>"chart" or "SmartArt", as reports name it.</summary>
    internal string Kind { get; private set; } = "chart";

    /// <summary>The words of a chart, or null for a SmartArt diagram or a chart whose part is missing or damaged.</summary>
    internal OfficeOpenXmlChartWords? Chart { get; private set; }

    /// <summary>The texts of a SmartArt diagram's nodes, in reading order.</summary>
    internal IReadOnlyList<string> Nodes { get; private set; } = Array.Empty<string>();

    /// <summary>Whether the paragraph holds a chart or SmartArt diagram.</summary>
    internal static bool IsIn(WordParagraph paragraph) => paragraph.Node().Descendants(WordXml.W, "drawing").Any(drawing =>
        WordSmartArt.GraphicDataNode(drawing).Attribute("uri")
            is "http://schemas.openxmlformats.org/drawingml/2006/chart" or OfficeOpenXmlChartExWriter.Namespace or WordSmartArt.DiagramGraphicDataUri);

    /// <summary>The charts, then the diagrams, of a paragraph itself, without those of its text boxes. A graphic whose
    /// part is missing or damaged is listed without words.</summary>
    internal static IReadOnlyList<WordGraphicText> Read(WordParagraph paragraph) {
        OfficeXmlNode node = paragraph.Node();
        var graphics = new List<WordGraphicText>();
        var charts = new List<WordChart>();
        paragraph._document.CollectChartNodes(node.Elements(), charts, includeChartEx: true);
        foreach (WordChart chart in charts) {
            if (chart.DrawingElement.Ancestor(WordXml.W, "p") == node)
                Add("chart", () => new WordGraphicText { Chart = OfficeOpenXmlChartWords.Read(chart.WordsRoot) });
        }
        foreach (OfficeXmlNode drawing in node.Descendants(WordXml.W, "drawing")) {
            if (WordSmartArt.GraphicDataNode(drawing).Attribute("uri") == WordSmartArt.DiagramGraphicDataUri
                && drawing.Ancestor(WordXml.W, "p") == node
                && !drawing.Ancestors().Any(ancestor => ancestor.Is(WordXml.Mc, "Fallback") || ancestor.IsW("del") || ancestor.IsW("moveFrom")))
                Add("SmartArt", () => new WordGraphicText {
                    Kind = "SmartArt",
                    Nodes = OfficeOpenXmlChartWords.Distinct(new WordSmartArt(paragraph._document, paragraph, drawing).ReadShownTexts(), keepRepeated: true)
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
            .OrderBy(connection => (long?)connection.Attribute("srcOrd") ?? long.MaxValue)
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
