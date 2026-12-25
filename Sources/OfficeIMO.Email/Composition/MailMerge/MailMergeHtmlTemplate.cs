using System.Net;
using System.Text.RegularExpressions;

namespace OfficeIMO.Email;

/// <summary>
/// Reads merge fields from an HTML body without changing any other markup. Fields are found in the text a reader sees, so
/// one that an editor split across inline tags, or wrote with character references, still works.
/// </summary>
internal sealed class MailMergeHtmlTemplate {
    private static readonly HashSet<string> VoidElements = Names("area base basefont bgsound br col embed frame hr img input link meta param source track wbr");
    private static readonly HashSet<string> InlineElements = Names("a abbr acronym b bdi bdo big cite code data del dfn em font i ins kbd label mark nobr q s samp small span strike strong sub sup time tt u var wbr");
    private static readonly HashSet<string> ContentElements = Names("audio button canvas embed hr iframe img input meter object progress select svg textarea video");
    private static readonly HashSet<string> ParagraphClosers = Names("address article aside blockquote center details dir div dl fieldset figure footer form h1 h2 h3 h4 h5 h6 header hr main menu nav ol p pre section table ul");
    private static readonly HashSet<string> UrlAttributes = Names("action background cite codebase data dynsrc formaction href icon longdesc lowsrc manifest poster src xlink:href");
    private static readonly HashSet<string> UrlListAttributes = Names("ping srcset");
    // Their attributes choose what runs, or change the address of a link later.
    private static readonly HashSet<string> CodeElements = Names("animate applet embed object param script set");
    // Editors and webmail clients escape the braces when a field is typed into a link address.
    private static readonly Regex EscapedField = new Regex(@"(?:%7B|\{){2}(?<text>[^{}\r\n]{1,1000}?)(?:%7D|\}){2}",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private readonly string _html;
    private readonly MailMergeTemplateFindings _findings;
    private readonly MailMergeTreeBuilder _builder;
    private readonly List<Element> _elements = new List<Element>();
    private readonly List<int> _open = new List<int>();
    private readonly List<TextToken> _segment = new List<TextToken>();
    private readonly List<TextToken> _text = new List<TextToken>();
    private readonly List<int> _contentTags = new List<int>();
    private readonly HashSet<int> _looseBrackets = new HashSet<int>();
    private int[] _content = Array.Empty<int>();
    private int[] _markers = Array.Empty<int>();

    private MailMergeHtmlTemplate(string html, MailMergeTemplateFindings findings) {
        _html = html;
        _findings = findings;
        _builder = new MailMergeTreeBuilder(html, EmailMailMergePart.HtmlBody, findings);
    }

    /// <summary>Returns the nodes of an HTML body, or null when it has no fields.</summary>
    internal static IReadOnlyList<MailMergeNode>? Parse(string? html, MailMergeTemplateFindings findings) {
        if (string.IsNullOrEmpty(html)) return null;
        var template = new MailMergeHtmlTemplate(html!, findings);
        template.Scan();
        if (!template._builder.HasContent) return null;
        // A "<" that is only text could start a tag together with the value after it.
        foreach (int position in template._looseBrackets) template._builder.Replace(position, position + 1, new MailMergeLiteral("&lt;"));
        template.IndexContent();
        return template._builder.Build(template.ResolveRange);
    }

    private void Scan() {
        int position = 0;
        while (position < _html.Length) {
            int tag = FindMarkup(position);
            if (tag > position) {
                var token = new TextToken(position, tag, Current);
                _segment.Add(token);
                _text.Add(token);
                position = tag;
            }
            if (position < _html.Length) position = ReadMarkup(position);
        }
        FlushSegment();
        foreach (int index in _open) _elements[index].End = _html.Length;
    }

    private int Current => _open.Count == 0 ? -1 : _open[_open.Count - 1];

    private int FindMarkup(int position) {
        while (true) {
            int found = _html.IndexOf('<', position);
            if (found < 0 || found + 1 >= _html.Length) return _html.Length;
            char next = _html[found + 1];
            if (IsAsciiLetter(next) || next is '!' or '?' || next == '/' && found + 2 < _html.Length && IsAsciiLetter(_html[found + 2])) return found;
            _looseBrackets.Add(found);
            position = found + 1;
        }
    }

    private int ReadMarkup(int start) {
        char next = _html[start + 1];
        if (next is '!' or '?') return ReadDeclaration(start);
        bool closing = next == '/';
        int nameStart = start + (closing ? 2 : 1);
        int nameEnd = nameStart;
        while (nameEnd < _html.Length && !IsHtmlSpace(_html[nameEnd]) && _html[nameEnd] is not ('/' or '>')) nameEnd++;
        string name = _html.Substring(nameStart, nameEnd - nameStart).ToLowerInvariant();
        List<HtmlAttribute>? attributes = null;
        int end = ReadAttributes(nameEnd, ref attributes, out bool selfClosing);

        bool inline = InlineElements.Contains(name) || name.IndexOf(':') > 0 && !name.StartsWith("v:", StringComparison.Ordinal);
        if (!inline) FlushSegment();
        if (closing) {
            CloseElement(name, start, end);
            return end;
        }

        CloseImplied(name, start);
        if (ContentElements.Contains(name) || name.StartsWith("v:", StringComparison.Ordinal)) _contentTags.Add(start);
        ReadTagFields(name, start, nameEnd, end, attributes);
        if (VoidElements.Contains(name) || selfClosing && name.IndexOf(':') > 0) return end;
        if (name is "script" or "style" or "title" or "textarea" or "xmp") return ReadRawElement(name, end);
        _elements.Add(new Element(name, start, Current));
        _open.Add(_elements.Count - 1);
        return end;
    }

    /// <summary>Skips comments and declarations. The content of Outlook conditional comments is read like other markup.</summary>
    private int ReadDeclaration(int start) {
        int end;
        if (!StartsWith(start, "<!--")) {
            end = _html.IndexOf('>', start);
            return end < 0 ? _html.Length : end + 1;
        }
        if (StartsWith(start, "<!--[if")) {
            end = _html.IndexOf("]>", start, StringComparison.Ordinal);
            return end < 0 ? _html.Length : end + 2;
        }
        if (StartsWith(start, "<!-->")) return start + 5;
        if (StartsWith(start, "<!--->")) return start + 6;
        end = _html.IndexOf("-->", start + 4, StringComparison.Ordinal);
        int next = end < 0 ? _html.Length : end + 3;
        if (end < 0) return next;
        // Markers in comments are safe from editors that move loose text out of tables.
        string text = _html.Substring(start + 4, end - start - 4).Trim();
        if (text.StartsWith("{{", StringComparison.Ordinal) && text.IndexOf("}}", StringComparison.Ordinal) == text.Length - 2 &&
            MailMergeMarker.Parse(text.Substring(2, text.Length - 4)) is { IsBlock: true } marker) {
            FlushSegment();
            _builder.Add(new MailMergeOccurrence(marker, marker.Source, start, next) { Element = Current });
        }
        return next;
    }

    private int ReadAttributes(int position, ref List<HtmlAttribute>? attributes, out bool selfClosing) {
        selfClosing = false;
        while (position < _html.Length) {
            char character = _html[position];
            if (character == '>') return position + 1;
            if (IsHtmlSpace(character) || character == '/') {
                selfClosing = character == '/' && position + 1 < _html.Length && _html[position + 1] == '>';
                position++;
                continue;
            }
            int nameStart = position++;
            while (position < _html.Length && !IsHtmlSpace(_html[position]) && _html[position] is not ('=' or '>' or '/')) position++;
            int nameEnd = position;
            while (position < _html.Length && IsHtmlSpace(_html[position])) position++;
            if (position >= _html.Length || _html[position] != '=') {
                position = nameEnd;
                continue;
            }
            position++;
            while (position < _html.Length && IsHtmlSpace(_html[position])) position++;
            if (position >= _html.Length) break;
            int valueStart = position;
            int textStart, textEnd;
            if (_html[position] is '"' or '\'') {
                int close = _html.IndexOf(_html[position], position + 1);
                if (close < 0) return _html.Length;
                textStart = position + 1;
                textEnd = close;
                position = close + 1;
            } else {
                textStart = position;
                while (position < _html.Length && !IsHtmlSpace(_html[position]) && _html[position] != '>') position++;
                textEnd = position;
            }
            (attributes ??= new List<HtmlAttribute>()).Add(new HtmlAttribute(nameStart, nameEnd, valueStart, position, textStart, textEnd));
        }
        return _html.Length;
    }

    private void ReadTagFields(string element, int start, int nameEnd, int end, List<HtmlAttribute>? attributes) {
        int outside = nameEnd;
        if (attributes != null) {
            foreach (HtmlAttribute attribute in attributes) {
                CheckOutside(outside, attribute.ValueStart);
                outside = attribute.ValueEnd;
                ReadAttribute(element, start, end, attribute);
            }
        }
        CheckOutside(outside, end);

        void CheckOutside(int from, int to) {
            int found = from < to ? _html.IndexOf("{{", from, to - from, StringComparison.Ordinal) : -1;
            if (found >= 0) {
                string text = _html.Substring(found, Math.Min(to - found, 60));
                _findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedLocation, EmailMailMergePart.HtmlBody, text,
                    "'" + text + "' is inside the <" + element + "> tag but not in an attribute value.");
            }
        }
    }

    private void ReadAttribute(string element, int start, int end, HtmlAttribute attribute) {
        int length = attribute.TextEnd - attribute.TextStart;
        if (length < 4 || _html.IndexOfAny(new[] { '{', '%', '&' }, attribute.TextStart, length) < 0) return;
        string name = _html.Substring(attribute.NameStart, attribute.NameEnd - attribute.NameStart).ToLowerInvariant();
        string value = WebUtility.HtmlDecode(_html.Substring(attribute.TextStart, length));
        bool isList = UrlListAttributes.Contains(name);
        bool isUrl = isList || UrlAttributes.Contains(name);
        if (isUrl && value.IndexOf('%') >= 0) {
            value = EscapedField.Replace(value, match => {
                string text = Uri.UnescapeDataString(match.Groups["text"].Value);
                return MailMergeMarker.Parse(text) == null ? match.Value : "{{" + text + "}}";
            });
        }
        IReadOnlyList<MailMergeNode>? nodes = MailMergeTextTemplate.Parse(value, EmailMailMergePart.HtmlBody, _findings);
        if (nodes == null) return;
        bool refresh = element == "meta" && name == "content" && _html.IndexOf("refresh", start, end - start, StringComparison.OrdinalIgnoreCase) >= 0;
        if (refresh || CodeElements.Contains(element) || name.StartsWith("on", StringComparison.Ordinal) || name == "srcdoc" || isUrl && MailMergeUrl.HasUnsafeScheme(value, allowImageData: false)) {
            _findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedLocation, EmailMailMergePart.HtmlBody, name,
                "The '" + name + "' attribute of <" + element + "> can run code, so it cannot hold merge fields.");
            return;
        }
        MailMergeContext context = isList ? MailMergeContext.UrlList : isUrl ? MailMergeContext.Url : name == "style" ? MailMergeContext.Css : MailMergeContext.HtmlPlain;
        _builder.Replace(attribute.ValueStart, attribute.ValueEnd, new MailMergeEmbedded(nodes, context, quoted: true));
    }

    private int ReadRawElement(string name, int start) {
        int end = start;
        while (true) {
            end = _html.IndexOf("</", end, StringComparison.Ordinal);
            if (end < 0) return _html.Length;
            int after = end + 2 + name.Length;
            if (string.Compare(_html, end + 2, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) == 0 &&
                (after >= _html.Length || IsHtmlSpace(_html[after]) || _html[after] is '>' or '/')) break;
            end += 2;
        }
        int next = _html.IndexOf('>', end);
        next = next < 0 ? _html.Length : next + 1;
        string text = _html.Substring(start, end - start);
        bool encoded = name is "title" or "textarea";
        if (encoded) text = WebUtility.HtmlDecode(text);
        if (!string.IsNullOrWhiteSpace(text)) _contentTags.Add(start);
        if (text.IndexOf("{{", StringComparison.Ordinal) < 0) return next;
        if (name is "script" or "xmp") {
            if (!MailMergeMarkerSpan.Find(text).Any(span => span.Marker != null)) return next;
            _findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedLocation, EmailMailMergePart.HtmlBody, name,
                "A <" + name + "> element cannot hold merge fields.");
            return next;
        }
        IReadOnlyList<MailMergeNode>? nodes = MailMergeTextTemplate.Parse(text, EmailMailMergePart.HtmlBody, _findings);
        if (nodes != null) _builder.Replace(start, end, new MailMergeEmbedded(nodes, encoded ? MailMergeContext.HtmlPlain : MailMergeContext.Css, quoted: false));
        return next;
    }

    // ----- Elements -----

    private void CloseImplied(string name, int position) {
        switch (name) {
            case "li": CloseOpen(position, open => open == "li", open => open is "ul" or "ol" or "menu" or "dir"); break;
            case "dt" or "dd": CloseOpen(position, open => open is "dt" or "dd", open => open == "dl"); break;
            case "option": CloseOpen(position, open => open == "option", open => open == "select"); break;
            case "td" or "th": CloseOpen(position, open => open is "td" or "th", open => open is "tr" or "table"); break;
            case "tr": CloseOpen(position, open => open == "tr", open => open == "table"); break;
            case "tbody" or "thead" or "tfoot": CloseOpen(position, open => open is "tbody" or "thead" or "tfoot", open => open == "table"); break;
            default:
                if (ParagraphClosers.Contains(name)) CloseOpen(position, open => open == "p", IsCellBoundary);
                break;
        }
    }

    private void CloseOpen(int position, Func<string, bool> matches, Func<string, bool> isBoundary) {
        for (int index = _open.Count - 1; index >= 0; index--) {
            string name = _elements[_open[index]].Name;
            if (matches(name)) {
                Pop(index, position, position);
                return;
            }
            if (isBoundary(name)) return;
        }
    }

    private void CloseElement(string name, int start, int end) {
        bool tablePart = name is "table" or "tbody" or "thead" or "tfoot" or "tr" or "td" or "th" or "caption" or "body" or "html";
        for (int index = _open.Count - 1; index >= 0; index--) {
            string open = _elements[_open[index]].Name;
            if (open == name) {
                Pop(index, start, end);
                return;
            }
            if (tablePart ? open == "table" && name is not ("body" or "html") : IsCellBoundary(open)) return;
        }
    }

    private void Pop(int index, int impliedEnd, int end) {
        for (int inner = _open.Count - 1; inner > index; inner--) _elements[_open[inner]].End = impliedEnd;
        _elements[_open[index]].End = end;
        _open.RemoveRange(index, _open.Count - index);
    }

    private static bool IsCellBoundary(string name) => name is "td" or "th" or "table" or "caption" or "button";

    // ----- Fields in text -----

    /// <summary>Finds markers in the text collected since the last block element, which reads as one line of text.</summary>
    private void FlushSegment() {
        if (_segment.Count == 0) return;
        if (_segment.Any(token => _html.IndexOfAny(new[] { '{', '&' }, token.Start, token.End - token.Start) >= 0)) ReadSegment();
        _segment.Clear();
    }

    private void ReadSegment() {
        var text = new StringBuilder();
        var map = new List<(int Token, int Start, int End)>();
        for (int index = 0; index < _segment.Count; index++) {
            foreach ((string decoded, int start, int end) in Characters(_segment[index])) {
                foreach (char character in decoded) {
                    text.Append(character);
                    map.Add((index, start, end));
                }
            }
        }
        foreach (MailMergeMarkerSpan span in MailMergeMarkerSpan.Find(text.ToString())) {
            int firstToken = map[span.Start].Token;
            int position = span.Start;
            while (position + 1 < span.End && map[position + 1].Token == firstToken) position++;
            var occurrence = new MailMergeOccurrence(span.Marker, span.Text, map[span.Start].Start, map[position].End) {
                Element = _segment[firstToken].Element,
                LastEnd = map[span.End - 1].End
            };
            _builder.Add(occurrence);
            if (span.Marker == null) continue;
            for (int index = span.Start; index < span.End; index++) _looseBrackets.Remove(map[index].Start);
            // Only the text of a split field goes. The tags inside it stay, so the markup stays balanced.
            for (position++; position < span.End; position++) _builder.Delete(map[position].Start, map[position].End);
        }
    }

    private IEnumerable<(string Text, int Start, int End)> Characters(TextToken token) {
        for (int position = token.Start; position < token.End;) {
            int end = position + 1;
            if (_html[position] == '&') {
                int semicolon = _html.IndexOf(';', position, Math.Min(token.End - position, 32));
                if (semicolon > 0) {
                    string source = _html.Substring(position, semicolon + 1 - position);
                    string decoded = WebUtility.HtmlDecode(source.Equals("&lcub;", StringComparison.Ordinal) || source.Equals("&lbrace;", StringComparison.Ordinal) ? "{"
                        : source.Equals("&rcub;", StringComparison.Ordinal) || source.Equals("&rbrace;", StringComparison.Ordinal) ? "}" : source);
                    if (decoded != source) {
                        yield return (decoded, position, semicolon + 1);
                        position = semicolon + 1;
                        continue;
                    }
                }
            }
            yield return (_html[position].ToString(), position, end);
            position = end;
        }
    }

    // ----- Sections -----

    /// <summary>Records where visible content is, so a paragraph or row that holds only a marker can go with it.</summary>
    private void IndexContent() {
        _markers = _builder.Markers.Select(marker => marker.Start).ToArray();
        if (_markers.Length == 0) return;
        var content = new List<int>(_contentTags);
        int marker = 0;
        foreach (TextToken token in _text) {
            bool found = false;
            foreach ((string text, int start, int end) in Characters(token)) {
                while (marker < _builder.Markers.Count && _builder.Markers[marker].LastEnd <= start) {
                    marker++;
                    found = false;
                }
                if (marker < _builder.Markers.Count && _builder.Markers[marker].Start <= start) continue;
                // One position for each run of content is enough.
                if (found || string.IsNullOrWhiteSpace(text) || text is "\u200B" or "\uFEFF") continue;
                content.Add(start);
                found = true;
            }
        }
        content.Sort();
        _content = content.ToArray();
    }

    private MailMergeBlockRange? ResolveRange(MailMergeOccurrence start, MailMergeOccurrence end) {
        MarkerRange opening = Absorb(start);
        MarkerRange closing = Absorb(end);
        if (opening.Element == closing.Element)
            return new MailMergeBlockRange(opening.Start, opening.End, closing.Start, closing.End);

        int ancestor = FindCommonAncestor(opening.Element, closing.Element);
        int outerStart = opening.Start, innerStart = opening.End, innerEnd = closing.Start, outerEnd = closing.End;
        if (ancestor >= 0 && _elements[ancestor].Name == "tr") {
            // A section from one cell to another repeats the row.
            outerStart = innerStart = _elements[ancestor].Start;
            innerEnd = outerEnd = _elements[ancestor].End;
        } else {
            if (opening.Element != ancestor) outerStart = innerStart = _elements[FindChild(ancestor, opening.Element)].Start;
            if (closing.Element != ancestor) innerEnd = outerEnd = _elements[FindChild(ancestor, closing.Element)].End;
        }
        // Whole elements are repeated or removed, so they may hold nothing outside the section.
        if (outerStart < opening.Start && Count(_content, outerStart, opening.Start) > 0 ||
            outerEnd > closing.End && Count(_content, closing.End, outerEnd) > 0) return null;
        return new MailMergeBlockRange(outerStart, innerStart, innerEnd, outerEnd);
    }

    /// <summary>Widens a marker to the outermost element that holds nothing else, such as its own paragraph or table row.</summary>
    private MarkerRange Absorb(MailMergeOccurrence marker) {
        var range = new MarkerRange(marker.Start, marker.LastEnd, marker.Element);
        for (int index = marker.Element; index >= 0; index = _elements[index].Parent) {
            Element element = _elements[index];
            if (element.Name is "html" or "body" || Count(_content, element.Start, element.End) > 0 ||
                Count(_markers, element.Start, element.End) > 1) break;
            // Removing a single cell would shift the others, so only a whole row goes.
            if (element.Name is not ("td" or "th")) range = new MarkerRange(element.Start, element.End, element.Parent);
        }
        return range;
    }

    private int FindCommonAncestor(int left, int right) {
        var ancestors = new HashSet<int>();
        for (int index = left; index >= 0; index = _elements[index].Parent) ancestors.Add(index);
        for (int index = right; index >= 0; index = _elements[index].Parent) {
            if (ancestors.Contains(index)) return index;
        }
        return -1;
    }

    private int FindChild(int ancestor, int element) {
        while (_elements[element].Parent != ancestor) element = _elements[element].Parent;
        return element;
    }

    private static int Count(int[] positions, int start, int end) => LowerBound(positions, end) - LowerBound(positions, start);

    private static int LowerBound(int[] positions, int value) {
        int found = Array.BinarySearch(positions, value);
        if (found < 0) return ~found;
        while (found > 0 && positions[found - 1] == value) found--;
        return found;
    }

    private bool StartsWith(int position, string value) =>
        string.Compare(_html, position, value, 0, value.Length, StringComparison.OrdinalIgnoreCase) == 0;

    private static bool IsAsciiLetter(char value) => value is >= 'a' and <= 'z' or >= 'A' and <= 'Z';
    private static bool IsHtmlSpace(char value) => value is ' ' or '\t' or '\r' or '\n' or '\f';
    private static HashSet<string> Names(string names) => new HashSet<string>(names.Split(' '), StringComparer.Ordinal);

    private sealed class Element {
        internal Element(string name, int start, int parent) {
            Name = name;
            Start = start;
            Parent = parent;
        }
        internal string Name { get; }
        internal int Start { get; }
        internal int End { get; set; }
        internal int Parent { get; }
    }

    private readonly struct TextToken {
        internal TextToken(int start, int end, int element) {
            Start = start;
            End = end;
            Element = element;
        }
        internal int Start { get; }
        internal int End { get; }
        internal int Element { get; }
    }

    private readonly struct MarkerRange {
        internal MarkerRange(int start, int end, int element) {
            Start = start;
            End = end;
            Element = element;
        }
        internal int Start { get; }
        internal int End { get; }
        internal int Element { get; }
    }

    private readonly struct HtmlAttribute {
        internal HtmlAttribute(int nameStart, int nameEnd, int valueStart, int valueEnd, int textStart, int textEnd) {
            NameStart = nameStart;
            NameEnd = nameEnd;
            ValueStart = valueStart;
            ValueEnd = valueEnd;
            TextStart = textStart;
            TextEnd = textEnd;
        }
        internal int NameStart { get; }
        internal int NameEnd { get; }
        internal int ValueStart { get; }
        internal int ValueEnd { get; }
        internal int TextStart { get; }
        internal int TextEnd { get; }
    }
}
