using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointSmartArt {
    /// <summary>Stages a text-only update to a current producer cache, preserving its shape geometry and text style.</summary>
    private bool TryPrepareCachedNodeTextEdit(XDocument data, XElement sourceBody, string text,
        out PowerPointPartRef part, out XDocument? drawing) {
        drawing = null;
        string? sourceId = (string?)sourceBody.Parent?.Attribute("modelId");
        if (!TryFindCachedDrawingPart(data, out part)) return false;
        var root = ReadValidatedCachedDrawing(part);
        byte[] markup = root.OuterXml();
        OfficeXmlTree cached = root.Tree ?? OfficeSmartArtDrawing.Parse(markup);
        int tree = OfficeSmartArtDrawing.FindShapeTree(cached);
        if (tree == OfficeXmlTree.NoNode || string.IsNullOrEmpty(sourceId) ||
            !OfficeSmartArtDrawing.MatchesDiagramText(data, cached, tree, out Dictionary<string, string> associations)) return false;

        XNamespace dsp = PersistedDiagramNamespace;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XDocument candidate;
        using (var stream = new MemoryStream(markup, writable: false)) {
            candidate = PowerPointXmlReader.LoadPackagePartXml(stream, LoadOptions.PreserveWhitespace);
        }
        // The model reads the drawing element alone, so a declaration in the part's bytes doesn't carry over.
        candidate.Declaration = null;
        int updated = 0;
        foreach (XElement shape in candidate.Descendants(dsp + "sp")) {
            string? id = (string?)shape.Attribute("modelId");
            if (id != null && associations.TryGetValue(id, out string? semantic)) id = semantic;
            if (!string.Equals(id, sourceId, StringComparison.OrdinalIgnoreCase)) continue;
            XElement? body = shape.Element(dsp + "txBody");
            XElement? paragraph = body?.Element(a + "p");
            if (body == null || paragraph == null) return false;
            // SetNodeText replaces the node's paragraph content. Retain the producer's
            // paragraph and first-run style when projecting that plain text into its cache.
            var replacement = new XElement(a + "p");
            if (paragraph.Element(a + "pPr") is XElement properties) replacement.Add(new XElement(properties));
            var run = new XElement(a + "r");
            if (paragraph.Elements(a + "r").FirstOrDefault()?.Element(a + "rPr") is XElement runStyle)
                run.Add(new XElement(runStyle));
            run.Add(new XElement(a + "t", text));
            replacement.Add(run);
            if (paragraph.Element(a + "endParaRPr") is XElement endStyle) replacement.Add(new XElement(endStyle));
            body.Elements(a + "p").Remove();
            body.Add(replacement);
            updated++;
        }
        if (updated == 0) return false;
        if (TryGetOfficeDiagramSnapshot(out OfficeDiagramSnapshot snapshot)
            && PowerPointSlide.ToSmartArtType(snapshot.Kind) is var type && PowerPointSlide.HasPositionedNodes(type)
            && candidate.Root?.Element(dsp + "spTree") is XElement shapes) {
            PowerPointSlide.SetPositionedTextSize(type, shapes, snapshot.Style!.FontFamily, Width.ToEmus(), Height.ToEmus());
        }
        drawing = candidate;
        return true;
    }
}
