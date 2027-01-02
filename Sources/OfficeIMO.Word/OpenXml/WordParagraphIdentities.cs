using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Gives new paragraphs a <c>w14:paraId</c> in documents opened with them, and a copied paragraph an id
/// of its own. Comments keep their own identifiers, which their replies refer to.
/// </summary>
internal static class WordParagraphIdentities {
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const int NoNode = OfficeXmlTree.NoNode;
    /// <summary>Word reads identifiers above zero and below this value.</summary>
    private const uint Limit = 0x80000000;
    private static readonly string[] Stories = {
        OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "header",
        OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "footer",
        OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "footnotes",
        OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "endnotes"
    };

    internal static void Complete(WordPackageModel model) {
        if (model.IsNewDocument || model.RevisionIdentifiersRemoved || !model.IsChanged) return;
        // Only stories already read can have changed.
        var stories = new List<OfficeXmlTree> { model.Document };
        foreach (string part in WordOwnedSave.RelatedParts(model, Stories)) {
            if (model.Package.GetParsedXml(part) is { } story) stories.Add(story);
        }
        if (!stories.Any(static story => story.IsChanged && story.IsParsed)) return;

        var used = new HashSet<uint>();
        var missing = new List<(OfficeXmlTree Story, int Paragraph)>();
        foreach (OfficeXmlTree story in stories) {
            int first = missing.Count;
            bool identified = Collect(story, used, missing);
            // The body decides: notes created with the document carry identifiers of their own.
            if (story == model.Document && !identified) return;
            // A story without identifiers was not written by a program that keeps them, and stays that way.
            if (!identified || !story.IsParsed || !story.IsChanged) missing.RemoveRange(first, missing.Count - first);
        }
        foreach ((OfficeXmlTree story, int paragraph) in missing) {
            story.SetAttribute(paragraph, WordXml.W14, "paraId", NextId(story, paragraph, used).ToString("X8", CultureInfo.InvariantCulture), "w14");
        }
    }

    private static bool Collect(OfficeXmlTree story, HashSet<uint> used, List<(OfficeXmlTree, int)> missing) {
        bool identified = false;
        int node = story.Root;
        while (node != NoNode) {
            bool descend = story.KindOf(node) == OfficeXmlTreeNodeKind.Element;
            if (descend && story.NamespaceOf(node) == OfficeXmlNamespaces.MarkupCompatibility && story.LocalNameOf(node) == "Fallback") {
                // The fallback repeats the paragraphs of the choice beside it under the same identifiers.
                descend = false;
            } else if (descend && story.IsElement(node, W, "p")) {
                string? value = ParagraphId(story, node);
                if (value != null) identified = true;
                if (value == null || uint.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint id) && !used.Add(id)) missing.Add((story, node));
            }
            int next = descend ? story.FirstChildOf(node) : NoNode;
            while (next == NoNode && node != NoNode && node != story.Root) {
                next = story.NextSiblingOf(node);
                if (next == NoNode) node = story.ParentOf(node);
            }
            node = next;
        }
        return identified;
    }

    internal static string? ParagraphId(OfficeXmlTree story, int paragraph) =>
        story.GetAttribute(paragraph, story.Namespaces.GetId(WordXml.W14), "paraId");

    /// <summary>
    /// The identifier follows the paragraph's text and the identifier before it, so saving the same edit twice writes the
    /// same file, while two people adding different paragraphs to copies of a document get different identifiers.
    /// </summary>
    private static uint NextId(OfficeXmlTree story, int paragraph, HashSet<uint> used) {
        uint hash = 2166136261;
        void Add(string? text) {
            foreach (char character in text ?? string.Empty) hash = unchecked((hash ^ character) * 16777619);
            hash = unchecked((hash ^ 0xFFFF) * 16777619);
        }
        void AddText(int parent) {
            for (int child = story.FirstChildOf(parent); child != NoNode; child = story.NextSiblingOf(child)) {
                if (story.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                if (story.IsElement(child, W, "t") || story.IsElement(child, W, "instrText")) Add(story.GetInnerText(child));
                else AddText(child);
            }
        }
        AddText(paragraph);
        int previous = story.PreviousSiblingOf(paragraph);
        if (previous != NoNode && story.KindOf(previous) == OfficeXmlTreeNodeKind.Element) {
            Add(ParagraphId(story, previous));
        }
        uint id = hash % Limit;
        while (id == 0 || !used.Add(id)) id = (id + 1) % Limit;
        return id;
    }
}
