using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>
    /// Gets every chart that appears in the document: the body first, then the headers and footers each section
    /// defines, then footnotes and endnotes.
    /// </summary>
    /// <remarks>
    /// <see cref="Charts"/> keeps listing only the body, like <see cref="Images"/> and <see cref="Tables"/>.
    /// A header or footer shared by several sections is listed once.
    /// </remarks>
    public IReadOnlyList<WordChart> AllCharts {
        get {
            var charts = new List<WordChart>(Charts);
            var visited = new HashSet<OfficeXmlNode>();
            using (UseBodySectionSnapshot()) {
                foreach (WordSection section in Sections) {
                    WordHeaderFooter?[] stories = {
                        section.Headers.Default, section.Headers.First, section.Headers.Even,
                        section.Footers.Default, section.Footers.First, section.Footers.Even
                    };
                    foreach (WordHeaderFooter? story in stories) {
                        OfficeXmlNode root = story?.StoryRoot ?? default;
                        if (root.Exists && visited.Add(root)) CollectChartNodes(root.Elements(), charts, includeChartEx: true);
                    }
                }
            }

            foreach (OfficeXmlNode notes in new[] { this.FootnotesNode(), this.EndnotesNode() }) {
                foreach (OfficeXmlNode note in notes.Elements().Where(note => note.NamespaceId == WordXml.W &&
                             note.LocalName is "footnote" or "endnote" && WordNoteResolver.IsOrdinary(note))) {
                    CollectChartNodes(note.Elements(), charts, includeChartEx: true);
                }
            }
            return charts.AsReadOnly();
        }
    }

    /// <summary>
    /// Lists every chart drawing in the given content in document order, at any depth: inside tables, content controls,
    /// hyperlinks, fields, custom XML and tracked insertions. Deleted and moved-from content is skipped, and
    /// only the branch the Word reader selects from each markup-compatibility block is read.
    /// </summary>
    /// <remarks>Office 2016 (ChartEx) charts are listed too; they take new data, a name and alternative text.</remarks>
    internal List<WordChart> CollectCharts(IEnumerable<OfficeXmlNode> content) {
        var charts = new List<WordChart>();
        CollectChartNodes(content, charts, includeChartEx: true);
        return charts;
    }

    internal void CollectChartNodes(IEnumerable<OfficeXmlNode> content, List<WordChart> charts, bool includeChartEx = false) {
        foreach (OfficeXmlNode element in content) {
            // Markup outside the known Word story namespaces is opaque, so nothing below it is a chart.
            if (!WordXml.IsWordStoryMarkup(element)) continue;
            if (element.Is(WordXml.W, "del") || element.Is(WordXml.W, "moveFrom")) continue;
            if (element.Is(WordXml.Mc, "AlternateContent")) {
                OfficeXmlNode branch = includeChartEx
                    ? WordAlternateContentResolver.SelectChartBranch(element)
                    : WordAlternateContentResolver.SelectBranch(element);
                if (!branch.IsNone) CollectChartNodes(branch.Elements(), charts, includeChartEx);
                continue;
            }
            if (element.Is(WordXml.W, "drawing") &&
                (WordParagraph.DrawingNodeOwnsChart(element) || includeChartEx && WordChart.IsChartExDrawing(element))) {
                OfficeXmlNode run = element.Ancestor(WordXml.W, "r");
                OfficeXmlNode paragraph = run.Ancestor(WordXml.W, "p");
                if (!run.IsNone && !paragraph.IsNone) {
                    charts.Add(new WordChart(this, WordParagraph.Wrap(this, paragraph, run), element));
                }
                continue;
            }
            CollectChartNodes(element.Elements(), charts, includeChartEx);
        }
    }
}
