using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static readonly Regex NativePageFieldCode = new("^\\s*PAGEREF\\s+(?:\"(?<name>[^\"]*)\"|(?<name>[^\\s\"\\\\]+))(?:\\s*\\\\(?:h|\\*\\s*\\w+))*\\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>A PAGEREF field of the body with the bookmark it names and the text of its result.</summary>
    private readonly record struct NativePageReference(OfficeXmlNode Bookmark, string Code, OfficeXmlNode Result);

    /// <summary>
    /// Reads the page references whose number is brought up to date while the pages are laid out, as Word does, and gives each number a
    /// run of its own. A field without a bookmark, with a switch that asks for something else or with a result in several pieces keeps
    /// what it stores, as does one whose text was moved away.
    /// </summary>
    private static List<NativePageReference> ReadNativePageReferences(WordDocument document, CancellationToken cancellationToken) {
        var fields = new List<(string Bookmark, string Code, OfficeXmlNode Result)>();
        var bookmarks = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
        // The fields that enclose the current text, with their code and the texts of their result.
        var open = new Stack<(StringBuilder Code, List<OfficeXmlNode> Result, bool Separated)>();
        foreach (OfficeXmlNode node in document.BodyNode().DescendantElements()) {
            if (node.IsW("p")) {
                cancellationToken.ThrowIfCancellationRequested();
                open.Clear();
            } else if (node.IsW("bookmarkStart")) {
                if (node.WAttr("name") is { Length: > 0 } name && !bookmarks.ContainsKey(name)) bookmarks.Add(name, node);
            } else if (node.IsW("fldSimple")) {
                Add(node.WAttr("instr") ?? string.Empty, node.WElements("r").SelectMany(run => run.WElements("t")).ToList());
            } else if (node.IsW("instrText") && open.Count > 0 && !open.Peek().Separated) {
                open.Peek().Code.Append(node.InnerText);
            } else if (node.IsW("t") && open.Count > 0 && open.Peek().Separated) {
                open.Peek().Result.Add(node);
            } else if (node.IsW("fldChar")) {
                string? type = node.WAttr("fldCharType");
                if (type == "begin") open.Push((new StringBuilder(), new List<OfficeXmlNode>(), false));
                else if (open.Count > 0) {
                    (StringBuilder code, List<OfficeXmlNode> result, _) = open.Pop();
                    if (type == "separate") open.Push((code, result, true));
                    else Add(code.ToString(), result);
                }
            }
        }
        var references = new List<NativePageReference>();
        foreach ((string bookmark, string code, OfficeXmlNode result) in fields) {
            if (!bookmarks.TryGetValue(bookmark, out OfficeXmlNode target)) continue;
            SeparateNativeRunText(result);
            references.Add(new NativePageReference(target, code, result));
        }
        return references;

        void Add(string code, List<OfficeXmlNode> result) {
            if (result.Count == 1 && result[0].Parent.IsW("r") && result[0].Ancestor(WordXml.W, "moveFrom").IsNone &&
                NativePageFieldCode.Match(code) is { Success: true } match && TryMapNativePageNumberFieldStyle(code, out _) && WordXml.VisibleText(result[0]).Length > 0)
                fields.Add((match.Groups["name"].Value, code, result[0]));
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
