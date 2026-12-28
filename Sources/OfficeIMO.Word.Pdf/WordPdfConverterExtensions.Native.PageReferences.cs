using System.Text.RegularExpressions;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static readonly Regex NativePageFieldCode = new("^\\s*PAGEREF\\s+(?:\"(?<name>[^\"]*)\"|(?<name>[^\\s\"\\\\]+))(?:\\s*\\\\(?:h|\\*\\s*\\w+))*\\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>A PAGEREF field of the body with the bookmark it names and the text of its result.</summary>
    private readonly record struct NativePageReference(OfficeXmlNode Bookmark, string Code, OfficeXmlNode Result);

    /// <summary>
    /// Reads the page references whose number is brought up to date while the pages are laid out, as Word does, and gives each number a
    /// run of its own. The number replaces the whole result, however many pieces it has. A field without a bookmark, without a drawn
    /// result or with a switch that asks for something else keeps what it stores, as does one whose text was moved away.
    /// </summary>
    private static List<NativePageReference> ReadNativePageReferences(WordDocument document, CancellationToken cancellationToken) {
        var references = new List<NativePageReference>();
        Dictionary<string, OfficeXmlNode>? bookmarks = null;
        // The fields that show a number, and those that were in the result it replaced.
        var replaced = new HashSet<NativeField>();
        foreach (NativeField field in ReadNativeFields(document.BodyNode(), cancellationToken)) {
            if (field.Parent != null && replaced.Contains(field.Parent)) {
                replaced.Add(field);
                continue;
            }
            string code = field.Code.ToString();
            if (!field.IsShown || !field.InResult || NativePageFieldCode.Match(code) is not { Success: true } match || !TryMapNativePageNumberFieldStyle(code, out _)) continue;
            bookmarks ??= ReadNativeBookmarks(document.BodyNode());
            if (!bookmarks.TryGetValue(match.Groups["name"].Value, out OfficeXmlNode target)) continue;
            OfficeXmlNode result = JoinNativeFieldResult(document, field);
            if (result.IsNone) continue;
            replaced.Add(field);
            references.Add(new NativePageReference(target, code, result));
        }
        return references;
    }

    private static Dictionary<string, OfficeXmlNode> ReadNativeBookmarks(OfficeXmlNode root) {
        var bookmarks = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
        var stories = new Queue<OfficeXmlNode>();
        stories.Enqueue(root);
        while (stories.Count > 0) {
            foreach (OfficeXmlNode node in EnumerateNativeStoryContent(stories.Dequeue(), removed: true)) {
                if (node.IsW("txbxContent")) stories.Enqueue(node);
                else if (node.IsW("bookmarkStart") && node.WAttr("name") is { Length: > 0 } name && !bookmarks.ContainsKey(name)) bookmarks.Add(name, node);
            }
        }
        return bookmarks;
    }

    /// <summary>
    /// Puts the text of a field's result in its first drawn text element, in a run of its own, and takes the rest out, fields and
    /// pictures included. Returns that element, or none when the result draws no text.
    /// </summary>
    private static OfficeXmlNode JoinNativeFieldResult(WordDocument document, NativeField field) {
        List<OfficeXmlNode> content = field.EnumerateResult().Where(node => IsRunContent(node) && !node.IsW("rPr") && !node.Ancestors().Any(IsNativeRemovedContent)).ToList();
        List<OfficeXmlNode> drawn = content.Where(node => node.IsW("t") && node.Ancestor(WordXml.W, "ruby").IsNone && WordXml.VisibleText(node).Length > 0 && !IsNativeHiddenRunContent(document, node)).ToList();
        if (drawn.Count == 0) return default;
        OfficeXmlNode result = drawn[0];
        // A text in an alternative goes to the run itself.
        while (!result.Parent.IsW("r")) {
            OfficeXmlNode alternative = result.Parent;
            result.Remove();
            alternative.Parent.InsertBefore(result, alternative);
        }
        if (content.Count > 1) {
            result.SetInnerText(string.Concat(drawn.Select(text => WordXml.VisibleText(text))));
            result.SetAttribute(WordXml.Xml, "space", "preserve");
            foreach (OfficeXmlNode node in content)
                if (node != result) node.Remove();
        }
        SeparateNativeRunText(result);
        return result;

        static bool IsRunContent(OfficeXmlNode node) {
            OfficeXmlNode parent = node.Parent;
            while (parent.NamespaceId == WordXml.Mc) parent = parent.Parent;
            return parent.IsW("r");
        }
    }

    /// <summary>Moves what stands before and after a text in its run to runs of the same formatting, so the text has the run for itself.</summary>
    private static void SeparateNativeRunText(OfficeXmlNode text) {
        OfficeXmlNode run = text.Parent;
        List<OfficeXmlNode> content = run.Elements().Where(child => !child.IsW("rPr")).ToList();
        int position = content.IndexOf(text);
        if (position > 0) run.Parent.InsertBefore(CreateRun(content.Take(position)), run);
        if (position < content.Count - 1) run.InsertAfterSelf(CreateRun(content.Skip(position + 1)));

        OfficeXmlNode CreateRun(IEnumerable<OfficeXmlNode> children) {
            OfficeXmlNode sibling = run.CreateElement(WordXml.W, "r");
            if (run.WChild("rPr") is { Exists: true } properties) sibling.Append(properties.Clone());
            foreach (OfficeXmlNode child in children) {
                child.Remove();
                sibling.Append(child);
            }
            return sibling;
        }
    }
}
