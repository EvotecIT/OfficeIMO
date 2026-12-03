using System.Globalization;

namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    private static readonly HashSet<string> KoboTextBlocks = new(StringComparer.Ordinal) {
        "address", "blockquote", "dd", "div", "dt", "figcaption", "h1", "h2", "h3", "h4", "h5", "h6", "li", "p", "pre", "td", "th"
    };

    private static bool ApplyKoboLocations(XDocument document, string path, CancellationToken token) {
        XElement body = document.Root?.Element(Html + "body") ?? throw new InvalidDataException("EPUB XHTML has no body: " + path);
        HashSet<string> ids = EpubContentIdentifiers.Collect(document.Root!, path, true, token);
        XElement? existingColumns = body.Elements(Html + "div").SingleOrDefault(element => (string?)element.Attribute("id") == "book-columns");
        XElement? existingInner = existingColumns?.Elements(Html + "div").SingleOrDefault(element => (string?)element.Attribute("id") == "book-inner");
        if (existingInner == null && (ids.Contains("book-columns") || ids.Contains("book-inner")))
            throw new InvalidDataException("Existing XHTML identifiers conflict with the Kobo pagination wrappers: " + path);
        XElement content = existingInner ?? body;
        var remaining = new Stack<(XNode Node, XElement Block)>();
        if (content.FirstNode is { } first) remaining.Push((first, content));
        int paragraph = 0, segmentIndex = 0, inspected = 0, added = 0;
        XElement? previousBlock = null;
        while (remaining.Count != 0) {
            token.ThrowIfCancellationRequested();
            if (++inspected > MaximumContentValidationNodes)
                throw new InvalidDataException("Kobo markup exceeds the XHTML node limit: " + path);
            var (node, block) = remaining.Pop();
            if (node.NextNode is { } next) remaining.Push((next, block));
            if (node is XElement element) {
                if (element.Name.Namespace != Html || HasToken((string?)element.Attribute("class"), "koboSpan") ||
                    element.Name.LocalName is "script" or "style" or "textarea" or "select" or "title" or "rt" or "rp") continue;
                if (element.Name.LocalName is "img" or "picture") {
                    node.ReplaceWith(Location(block, element));
                } else if (element.FirstNode is { } child) {
                    remaining.Push((child, KoboTextBlocks.Contains(element.Name.LocalName) ? element : block));
                }
            } else if (node is XText text && !string.IsNullOrWhiteSpace(text.Value)) {
                text.ReplaceWith(KoboSentences(text.Value, token).Select(sentence => Location(block, sentence)).ToArray());
            }
        }
        if (existingInner != null) return added != 0;
        XNode[] contents = body.Nodes().ToArray();
        body.RemoveNodes();
        body.Add(new XElement(Html + "div", new XAttribute("id", "book-columns"),
            new XElement(Html + "div", new XAttribute("id", "book-inner"), contents)));
        return true;

        XElement Location(XElement block, object payload) {
            if (++added > MaximumContentValidationNodes)
                throw new InvalidDataException("Kobo markup exceeds the XHTML reading-location limit: " + path);
            if (block != previousBlock) {
                paragraph++;
                segmentIndex = 0;
                previousBlock = block;
            }
            string id;
            do {
                id = "kobo." + paragraph.ToString(CultureInfo.InvariantCulture) + "." +
                    (++segmentIndex).ToString(CultureInfo.InvariantCulture);
            } while (!ids.Add(id));
            return new XElement(Html + "span", new XAttribute("class", "koboSpan"), new XAttribute("id", id), payload);
        }
    }

    private static IEnumerable<string> KoboSentences(string text, CancellationToken token) {
        int start = 0;
        for (int index = 0; index < text.Length; index++) {
            if ((index & 4095) == 0) token.ThrowIfCancellationRequested();
            bool cjk = text[index] is '。' or '！' or '？';
            if (!cjk && (text[index] is not ('.' or '!' or '?') || index + 1 == text.Length ||
                !char.IsWhiteSpace(text[index + 1]))) continue;
            int end = index + 1;
            while (end < text.Length && char.IsWhiteSpace(text[end])) {
                if ((end & 4095) == 0) token.ThrowIfCancellationRequested();
                end++;
            }
            yield return text.Substring(start, end - start);
            start = end;
            index = end - 1;
        }
        if (start < text.Length) yield return text.Substring(start);
    }
}
