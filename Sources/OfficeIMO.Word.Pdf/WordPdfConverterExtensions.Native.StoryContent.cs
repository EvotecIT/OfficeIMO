using System.Text;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static bool IsNativeRemovedContent(OfficeXmlNode node) => node.IsW("del") || node.IsW("moveFrom");

    /// <summary>
    /// The elements of one story in document order, as Word reads them: of alternatives the selected one, and not the text of boxes
    /// anchored in the story, which is a story of its own. What a tracked change removed counts where the markup shows it, unless
    /// <paramref name="removed"/> says otherwise.
    /// </summary>
    private static IEnumerable<OfficeXmlNode> EnumerateNativeStoryContent(OfficeXmlNode story, bool? removed = null) {
        bool entersRemoved = removed ?? ShowsNativeRevisionMarkup;
        for (OfficeXmlNode node = NextNativeStoryElement(story, story, entersRemoved); node.Exists; node = NextNativeStoryElement(node, story, entersRemoved))
            yield return node;
    }

    /// <summary>The element after another one in the content of a story, or none at its end.</summary>
    private static OfficeXmlNode NextNativeStoryElement(OfficeXmlNode element, OfficeXmlNode story, bool removed, bool skipContent = false) {
        skipContent |= element != story && (element.IsW("txbxContent") || !removed && IsNativeRemovedContent(element));
        OfficeXmlNode next = skipContent ? default : element.FirstChild;
        while (true) {
            if (next.IsNone) {
                // The siblings of the selected alternative are not shown.
                while (element != story && (element.Is(WordXml.Mc, "Choice") || element.Is(WordXml.Mc, "Fallback") || element.NextSibling.IsNone)) {
                    element = element.Parent;
                    if (element.IsNone) return default;
                }
                if (element == story) return default;
                next = element.NextSibling;
            }
            element = next;
            if (element.Is(WordXml.Mc, "AlternateContent")) next = WordConverterNodes.SelectAlternateContentBranch(element).FirstChild;
            else if (element.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(element)) next = default;
            else return element;
        }
    }

    private static bool HasNativeFieldMark(OfficeXmlNode element) => EnumerateNativeStoryContent(element).Any(node => node.IsW("fldChar"));

    /// <summary>
    /// The content of an element that marks the runs in it without changing what they show, for example with a direction, of the
    /// selected alternative, or of a tracked change that is shown. None for other elements.
    /// </summary>
    private static OfficeXmlNode GetNativeInlineContainer(OfficeXmlNode element) =>
        element.IsW("customXml") || element.IsW("smartTag") || element.IsW("bdo") || element.IsW("dir") ? element
            : element.Is(WordXml.Mc, "AlternateContent") ? WordConverterNodes.SelectAlternateContentBranch(element)
            : GetNativeVisibleRevisionContainer(element);

    /// <summary>A field with the code it holds itself.</summary>
    private sealed class NativeField {
        internal NativeField(OfficeXmlNode story, NativeField? parent, OfficeXmlNode start) {
            Story = story;
            Parent = parent;
            IsLocked = parent is { IsLocked: true } || WordFieldInventory.ReadFlag(start, "fldLock");
            IsShown = parent == null || parent.IsShown && parent.InResult;
        }

        internal OfficeXmlNode Story { get; }
        /// <summary>The field this one stands in.</summary>
        internal NativeField? Parent { get; }
        /// <summary>Whether this field or one around it keeps its result.</summary>
        internal bool IsLocked { get; }
        /// <summary>Whether no other field holds this one in its code.</summary>
        internal bool IsShown { get; }
        /// <summary>The code, with a sign that no name contains in place of each field in it.</summary>
        internal StringBuilder Code { get; } = new();
        internal bool InResult => ResultStart.Exists;
        /// <summary>The mark that begins the result, or the element of a simple field.</summary>
        internal OfficeXmlNode ResultStart { get; set; }
        /// <summary>The mark or element after the result; none at the end of the story.</summary>
        internal OfficeXmlNode ResultEnd { get; set; }
        internal bool IsClosed { get; set; }

        /// <summary>The elements of the result in document order, those of the fields in it included.</summary>
        internal IEnumerable<OfficeXmlNode> EnumerateResult() {
            for (OfficeXmlNode node = NextNativeStoryElement(ResultStart, Story, ShowsNativeRevisionMarkup); node.Exists && node != ResultEnd;
                 node = NextNativeStoryElement(node, Story, ShowsNativeRevisionMarkup)) yield return node;
        }
    }

    private const char NativeNestedFieldSign = '\uFFFC';

    /// <summary>
    /// The fields of a story and of the text boxes in it, each before the ones it holds. Every story has fields of its own, and
    /// a field without an end is none.
    /// </summary>
    private static List<NativeField> ReadNativeFields(OfficeXmlNode root, CancellationToken cancellationToken) {
        bool removed = ShowsNativeRevisionMarkup;
        var fields = new List<NativeField>();
        var stories = new Queue<OfficeXmlNode>();
        stories.Enqueue(root);
        while (stories.Count > 0) {
            OfficeXmlNode story = stories.Dequeue();
            var open = new Stack<NativeField>();
            // The open simple fields, which end with their element whatever marks it holds.
            var simple = new Stack<NativeField>();
            foreach (OfficeXmlNode node in EnumerateNativeStoryContent(story, removed)) {
                while (simple.Count > 0 && simple.Peek().ResultEnd == node) CloseSimple();
                if (node.IsW("p")) cancellationToken.ThrowIfCancellationRequested();
                else if (node.IsW("txbxContent")) stories.Enqueue(node);
                else if (node.IsW("fldSimple")) {
                    NativeField field = Begin(node);
                    field.Code.Append(node.WAttr("instr"));
                    field.ResultStart = node;
                    field.ResultEnd = NextNativeStoryElement(node, story, removed, skipContent: true);
                    simple.Push(field);
                } else if (node.IsW("instrText") || node.IsW("delInstrText")) {
                    if (open.Count > 0 && !open.Peek().InResult) open.Peek().Code.Append(node.InnerText);
                } else if (node.IsW("fldChar")) {
                    string? type = node.WAttr("fldCharType");
                    if (type == "begin") Begin(node);
                    else if (open.Count == 0 || simple.Count > 0 && simple.Peek() == open.Peek()) continue;
                    else if (type == "separate" && !open.Peek().InResult) open.Peek().ResultStart = node;
                    else if (type == "end") {
                        NativeField field = open.Pop();
                        field.ResultEnd = node;
                        field.IsClosed = true;
                    }
                }
            }
            while (simple.Count > 0) CloseSimple();

            NativeField Begin(OfficeXmlNode start) {
                NativeField? parent = open.Count > 0 ? open.Peek() : null;
                if (parent is { InResult: false }) parent.Code.Append(NativeNestedFieldSign);
                var field = new NativeField(story, parent, start);
                open.Push(field);
                fields.Add(field);
                return field;
            }

            void CloseSimple() {
                NativeField field = simple.Pop();
                while (open.Pop() != field) { }
                field.IsClosed = true;
            }
        }
        fields.RemoveAll(field => !field.IsClosed);
        return fields;
    }
}
