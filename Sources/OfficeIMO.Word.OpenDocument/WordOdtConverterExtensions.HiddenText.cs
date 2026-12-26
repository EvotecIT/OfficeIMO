using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenDocument;

/// <summary>Text that an ODT hides stays in the Word document as hidden text.</summary>
public static partial class WordOdtConverterExtensions {
    private static bool IsInHiddenSection(XElement element, XElement? within = null) => OdtDocument.SourceOf(element).Ancestors()
        .TakeWhile(ancestor => within == null || ancestor != OdtDocument.SourceOf(within))
        .Any(section => section.Name == OdfNamespaces.Text + "section" && (string?)section.Attribute(OdfNamespaces.Text + "display") switch {
            "none" => true,
            "condition" => IsHiddenNow(section, unstated: false),
            _ => false
        });

    /// <summary>Whether conditional text was hidden when it was last evaluated. An unstated result counts as hidden.</summary>
    private static bool IsHiddenText(XElement? element) => element?.Name == OdfNamespaces.Text + "hidden-text" && IsHiddenNow(element!, unstated: true);

    private static bool HasHiddenParagraphField(XElement paragraph) => paragraph.Descendants(OdfNamespaces.Text + "hidden-paragraph")
        .Any(field => field.Ancestors().First(OdfTextTraversal.IsParagraph) == paragraph && IsHiddenNow(field, unstated: false));

    private static bool IsHiddenNow(XElement element, bool unstated) =>
        OdfBoolean.ReadCompatible((string?)element.Attribute(OdfNamespaces.Text + "is-hidden"), unstated);

    private static void HideContentAfter(OfficeXmlNode paragraph, OfficeXmlNode previous, bool forRendering) {
        var added = new List<OfficeXmlNode>();
        for (OfficeXmlNode node = previous.Exists ? previous.NextSibling : paragraph.Children().First(); node.Exists; node = node.NextSibling)
            added.Add(node);
        foreach (OfficeXmlNode node in added) {
            // Page output draws an equation without looking at its hidden mark.
            if (forRendering && (node.Is(WordXml.M, "oMath") || node.Is(WordXml.M, "oMathPara"))) node.Remove();
            else HideContent(node);
        }
    }

    private static void HideContent(OfficeXmlNode node) {
        HideNode(node);
        foreach (OfficeXmlNode run in node.Descendants(WordXml.W, "r")) HideNode(run);
        foreach (OfficeXmlNode run in node.Descendants(WordXml.M, "r")) HideNode(run);
        foreach (OfficeXmlNode row in node.Descendants(WordXml.W, "tr")) HideNode(row);
    }

    private static void HideNode(OfficeXmlNode node) {
        if (node.IsW("tr")) {
            WordXmlEdits.ReplaceChild(node.GetOrPrependChild(WordXml.W, "trPr"), "hidden", new OfficeXmlChildOrder([WordXml.W], ["hidden"]));
        } else if (node.IsW("r") || node.Is(WordXml.M, "r")) {
            OfficeXmlNode properties = node.WChild("rPr");
            if (properties.IsNone) {
                OfficeXmlNode first = node.Children().First();
                properties = node.InsertBefore(node.CreateElement(WordXml.W, "rPr"), first.Is(WordXml.M, "rPr") ? first.NextSibling : first);
            }
            WordXmlEdits.ReplaceChild(properties, "vanish", WRPrView.Order);
        }
    }

    /// <summary>Hides a paragraph mark that would leave an empty line where all text is hidden.</summary>
    private static void HideEmptyParagraphMark(WordParagraph paragraph, bool always) {
        OfficeXmlNode node = paragraph.Node();
        if (!always && node.Children().ToList().Any(child => !child.IsW("pPr") && !IsHiddenRun(child))) return;
        OfficeXmlNode mark = node.GetOrPrependChild(WordXml.W, "pPr").GetOrAddChild(WordXml.W, "rPr", WPPrView.Order);
        WordXmlEdits.ReplaceChild(mark, "vanish", WRPrView.Order);

        static bool IsHiddenRun(OfficeXmlNode child) => child.IsW("r") && (child.WChild("rPr").WChild("vanish").Exists ||
            child.Children().ToList().All(part => part.IsW("rPr")));
    }
}
