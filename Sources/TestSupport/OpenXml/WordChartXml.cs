#if OFFICEIMO_WORD_ENGINE_ALIAS
extern alias WordEngine;
using OfficeXmlNode = WordEngine::OfficeIMO.OpenXml.Internal.OfficeXmlNode;
using OfficeXmlAttribute = WordEngine::OfficeIMO.OpenXml.Internal.OfficeXmlAttribute;
#endif
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.TestSupport.OpenXml;

/// <summary>Reads and edits a chart's markup in tests without moving the document onto the Open XML SDK.</summary>
internal static class WordChartXml {
    /// <summary>
    /// The chart's <c>c:chartSpace</c> as the SDK types parse it: a detached copy of the markup while the document is on
    /// OfficeIMO's own package, the live element once it is on the SDK. Edits to a copy do not reach the document; use
    /// <see cref="Edit"/> for those.
    /// </summary>
    internal static C.ChartSpace Read(WordChart chart) {
        OfficeXmlNode space = chart.ChartSpaceRoot;
        Assert.True(space.Exists, "The chart has no chart space.");
        return WordNodeXml.Read<C.ChartSpace>(space);
    }

    /// <summary>The chart's part, for its relationships and the parts it holds (embedded workbook, user shapes).</summary>
    internal static WordPartView Part(WordDocument document, WordChart chart) =>
        WordPackageView.For(document).OwnedPart(chart.ChartPartName ?? throw new InvalidOperationException("The chart has no part."));

    /// <summary>
    /// Changes the chart's markup through the SDK types, as an imported chart would carry it, and writes the result back
    /// to the chart part. The chart's <c>c:chart</c> element keeps its identity, so the chart object stays usable.
    /// </summary>
    internal static void Edit(WordDocument document, WordChart chart, Action<C.ChartSpace> edit) {
        OfficeXmlNode space = chart.ChartSpaceRoot;
        Assert.True(space.Exists, "The chart has no chart space.");
        C.ChartSpace copy = new(Encoding.UTF8.GetString(space.OuterXml()));
        edit(copy);

        OfficeXmlTree tree = space.Tree!;
        byte[] markup = Encoding.UTF8.GetBytes(copy.OuterXml);
        OfficeXmlTree parsed = OfficeXmlTree.Parse(markup, markup.Length, tree.Namespaces);
        var edited = new OfficeXmlNode(parsed, parsed.Root);

        CopyAttributes(edited, space);
        OfficeXmlNode chartNode = space.Child(OfficeXmlNamespaces.Chart, "chart");
        OfficeXmlNode editedChart = edited.Child(OfficeXmlNamespaces.Chart, "chart");
        if (chartNode.Exists && editedChart.Exists) {
            CopyAttributes(editedChart, chartNode);
            ReplaceChildren(chartNode, editedChart);
            foreach (OfficeXmlNode child in space.Elements().ToList()) {
                if (child != chartNode) child.Remove();
            }
            bool before = true;
            foreach (OfficeXmlNode child in edited.Elements().ToList()) {
                if (child.Is(OfficeXmlNamespaces.Chart, "chart")) { before = false; continue; }
                if (before) space.InsertBefore(child, chartNode); else space.Append(child);
            }
        } else {
            ReplaceChildren(space, edited);
        }
        document._ownedModel?.MarkChanged();
    }

    private static void ReplaceChildren(OfficeXmlNode target, OfficeXmlNode source) {
        while (target.FirstChild is { Exists: true } child) child.Remove();
        if (source.Elements().Any()) {
            foreach (OfficeXmlNode child in source.Elements().ToList()) target.Append(child);
        } else {
            string text = source.InnerText;
            if (text.Length != 0) target.SetInnerText(text);
        }
    }

    private static void CopyAttributes(OfficeXmlNode source, OfficeXmlNode target) {
        OfficeXmlTree tree = target.Tree!;
        foreach (OfficeXmlAttribute attribute in target.Attributes()) {
            target.RemoveAttribute(Namespace(tree, attribute.NamespaceUri), attribute.LocalName);
        }
        foreach (OfficeXmlAttribute attribute in source.Attributes()) {
            target.SetAttribute(Namespace(tree, attribute.NamespaceUri), attribute.LocalName, attribute.Value);
        }
    }

    private static int Namespace(OfficeXmlTree tree, string uri) =>
        uri.Length == 0 ? OfficeXmlNamespaces.None : tree.Namespaces.GetId(uri, out _);
}
