using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Word;

// Contains internal helper methods for WordDocument.
public partial class WordDocument {
    private void SaveNumbering() {
        var numbering = GetNumbering();
        if (numbering == null || HasCanonicalNumberingOrder(numbering)) {
            return;
        }

        // it seems the order of numbering instance/abstractnums in numbering matters...

        var listAbstractNum = numbering.ChildElements.OfType<AbstractNum>().ToArray();
        var listNumberingInstance = numbering.ChildElements.OfType<NumberingInstance>().ToArray();
        var listNumberPictures = numbering.ChildElements.OfType<NumberingPictureBullet>().ToArray();

        numbering.RemoveAllChildren();

        foreach (var pictureBullet in listNumberPictures) {
            numbering.Append(pictureBullet);
        }

        foreach (var abstractNum in listAbstractNum) {
            numbering.Append(abstractNum);
        }

        foreach (var numberingInstance in listNumberingInstance) {
            numbering.Append(numberingInstance);
        }
    }

    private static bool HasCanonicalNumberingOrder(Numbering numbering) {
        int previousGroup = 0;
        foreach (OpenXmlElement child in numbering.ChildElements) {
            int currentGroup = child switch {
                NumberingPictureBullet => 0,
                AbstractNum => 1,
                NumberingInstance => 2,
                _ => -1
            };
            if (currentGroup < previousGroup) {
                return false;
            }
            previousGroup = currentGroup;
        }
        return true;
    }

    private Numbering? GetNumbering() {
        return _wordprocessingDocument?.MainDocumentPart?.NumberingDefinitionsPart?.Numbering;
    }

    private static int CombineIdenticalRuns(OfficeXmlNode paragraph) {
        List<OfficeXmlNode> runs = paragraph.ModelChildren("r").ToList();
        OfficeXmlNode[] texts = runs.Select(run => {
            if (HasInlineAnnotations(run)) return default;
            OfficeXmlNode[] content = run.Elements().Where(child => !child.Is(W, "rPr")).ToArray();
            return content.Length == 1 && content[0].Is(W, "t") && content[0].IsModelElement() ? content[0] : default;
        }).ToArray();

        // Each run that can join its predecessor extends a chain. The first run receives the joined text once.
        var canonicalProperties = new XElement?[runs.Count];
        var runsToRemove = new List<OfficeXmlNode>();
        var mergedText = new StringBuilder();
        int index = 0;
        while (index < runs.Count) {
            int chainEnd = index;
            while (chainEnd + 1 < runs.Count && texts[chainEnd].Exists && texts[chainEnd + 1].Exists &&
                AreRunPropertiesEqual(runs, canonicalProperties, chainEnd, chainEnd + 1)) {
                chainEnd++;
            }

            if (chainEnd > index) {
                OfficeXmlNode first = texts[index];
                mergedText.Clear().Append(first.InnerText);
                for (int next = index + 1; next <= chainEnd; next++) {
                    mergedText.Append(texts[next].InnerText);
                    runsToRemove.Add(runs[next]);
                }
                first.SetInnerText(mergedText.ToString());
                if (first.Attribute(Xml, "space") == null) first.SetAttribute(Xml, "space", "preserve");
            }

            index = chainEnd + 1;
        }

        foreach (OfficeXmlNode run in runsToRemove) run.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
        return runsToRemove.Count;
    }

    private static int CleanupParagraph(OfficeXmlNode paragraph, WordDocumentCleanupOptions options) {
        int count = 0;
        bool removeEmptyRuns = options.HasFlag(WordDocumentCleanupOptions.RemoveEmptyRuns);
        bool removeRedundantProperties = options.HasFlag(WordDocumentCleanupOptions.RemoveRedundantRunProperties);
        if (removeEmptyRuns || removeRedundantProperties) {
            foreach (OfficeXmlNode run in paragraph.ModelChildren("r").ToArray()) {
                if (removeEmptyRuns && run.Elements().All(child => child.Is(W, "rPr")) && !HasInlineAnnotations(run)) {
                    run.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                    count++;
                    continue;
                }

                OfficeXmlNode properties = run.WChild("rPr");
                if (removeRedundantProperties && properties.Exists && properties.FirstChild.IsNone && !HasInlineAnnotations(properties)) {
                    properties.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                    count++;
                }
            }
        }

        if (options.HasFlag(WordDocumentCleanupOptions.RemoveEmptyParagraphs) &&
            paragraph.Elements().All(child => child.Is(W, "pPr")) && !HasInlineAnnotations(paragraph)) {
            paragraph.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            return count + 1;
        }

        if (options.HasFlag(WordDocumentCleanupOptions.MergeIdenticalRuns)) count += CombineIdenticalRuns(paragraph);
        return count;
    }

    private static bool AreRunPropertiesEqual(List<OfficeXmlNode> runs, XElement?[] canonicalProperties, int left, int right) {
        OfficeXmlNode first = runs[left].WChild("rPr");
        OfficeXmlNode second = runs[right].WChild("rPr");
        if (first.IsNone || second.IsNone) return first == second;

        byte[] leftXml = first.OuterXml();
        byte[] rightXml = second.OuterXml();
        if (leftXml.SequenceEqual(rightXml)) return true;

        // Each run is compared with both neighbours, so canonicalize it only once.
        XElement x1 = canonicalProperties[left] ??= Canonicalize(XElement.Parse(Encoding.UTF8.GetString(leftXml)));
        XElement x2 = canonicalProperties[right] ??= Canonicalize(XElement.Parse(Encoding.UTF8.GetString(rightXml)));
        return XNode.DeepEquals(x1, x2);
    }

    private static XElement Canonicalize(XElement element) {
        return new XElement(element.Name,
            element.Attributes()
                .OrderBy(a => a.Name.NamespaceName)
                .ThenBy(a => a.Name.LocalName),
            element.Elements()
                .Select(Canonicalize)
                .OrderBy(e => e.Name.NamespaceName)
                .ThenBy(e => e.Name.LocalName));
    }
}
