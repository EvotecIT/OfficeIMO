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
        var visited = new HashSet<string>(StringComparer.Ordinal);
        foreach (string relationship in RunningStories) {
            foreach (WordPartView part in main.Parts(relationship)) {
                if (visited.Add(part.PartName) && part.Root.Exists) yield return (part.Root, part);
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

    internal static void ClearSelectedChildren(OfficeXmlNode container, string? keep = null) {
        var pending = new Stack<OfficeXmlNode>();
        pending.Push(container);
        while (pending.Count > 0) {
            for (OfficeXmlNode child = pending.Pop().FirstChild; child.Exists;) {
                OfficeXmlNode next = child.NextSibling;
                if (child.Is(Mc, "AlternateContent")) {
                    pending.Push(WordAlternateContentResolver.SelectBranch(child));
                } else if (child.LocalName != "extLst" && (keep == null || !child.Is(W, keep))) {
                    child.Remove();
                }
                child = next;
            }
        }
    }

    internal static IEnumerable<OfficeXmlNode> WalkContainers(OfficeXmlNode root, bool includeParagraphContent = false) {
        var pending = new Stack<OfficeXmlNode>();
        pending.Push(root);
        while (pending.Count > 0) {
            OfficeXmlNode container = pending.Pop();
            yield return container;
            for (OfficeXmlNode child = container.LastChild; child.Exists; child = child.PreviousSibling) {
                bool paragraph = child.Is(W, "p");
                if (child.LocalName == "extLst" || !includeParagraphContent && (paragraph || child.Is(W, "r"))) continue;
                OfficeXmlNode content = child.Is(Mc, "AlternateContent") ? WordAlternateContentResolver.SelectBranch(child) : child;
                if (content.FirstChild.Exists) pending.Push(content);
            }
        }
    }
}
