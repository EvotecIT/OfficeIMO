using System.Text;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

internal static class WordTemplateStories {
    private static readonly string[] RunningStories = {
        WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType
    };

    internal static IEnumerable<OfficeXmlNode> Roots(WordDocument document) =>
        Stories(document).Select(story => story.Root);

    internal static IEnumerable<(OfficeXmlNode Root, WordPartView Part)> Stories(WordDocument document) {
        if (WordPackageView.For(document).Main is not { } main) yield break;
        OfficeXmlNode body = main.Root.WChild("body");
        if (body.Exists) yield return (body, main);
        foreach (string relationship in RunningStories) {
            foreach (WordPartView part in main.Parts(relationship)) {
                if (part.Root.Exists) yield return (part.Root, part);
            }
        }
        if (main.FirstPart(WordPackageView.FootnotesRelationshipType) is { } footnotes && footnotes.Root.Exists)
            yield return (footnotes.Root, footnotes);
        if (main.FirstPart(WordPackageView.EndnotesRelationshipType) is { } endnotes && endnotes.Root.Exists)
            yield return (endnotes.Root, endnotes);
    }

    internal static IEnumerable<OfficeXmlNode> EditRoots(WordDocument document) =>
        EditStories(document).Select(story => story.Root);

    internal static IEnumerable<(OfficeXmlNode Root, WordPartView Part)> EditStories(WordDocument document) {
        foreach (var story in Stories(document)) {
            var tree = story.Root.Tree;
            int version = tree?.Version ?? 0;
            try {
                yield return story;
            } finally {
                if (tree != null && tree.Version != version) document._ownedModel?.MarkChanged();
            }
        }
    }

    internal static OfficeXmlNode CreateStagingContainer(OfficeXmlNode context) =>
        context.CreateElement(W, "sdt").CreateElement(W, "sdtContent");

    internal static string MarkerText(OfficeXmlNode paragraph) {
        var text = new StringBuilder();
        foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
            if (node.FirstChild.IsNone) text.Append(node.InnerText);
        }
        return text.ToString();
    }

    internal static IEnumerable<OfficeXmlNode> Containers(OfficeXmlNode container) {
        foreach (OfficeXmlNode child in container.Children()) {
            if (child.Is(W, "p") || child.Is(W, "r") || child.LocalName == "extLst") continue;
            OfficeXmlNode content = child.Is(Mc, "AlternateContent") ? WordAlternateContentResolver.SelectBranch(child) : child;
            if (content.FirstChild.Exists) yield return content;
        }
    }
}
