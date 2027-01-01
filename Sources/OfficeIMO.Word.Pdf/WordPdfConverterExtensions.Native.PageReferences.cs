using System.Text.RegularExpressions;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>A field of the body whose text depends on a page: that of the bookmark it names, or its own where it names none.</summary>
    /// <param name="Bookmark">The bookmark, or none.</param>
    /// <param name="Result">The text element that shows the result, in a run of its own.</param>
    /// <param name="Format">The text for a page, or null to keep what is there.</param>
    /// <param name="ComparesPages">Whether the text depends on the page of the field too.</param>
    private readonly record struct NativePageReference(OfficeXmlNode Bookmark, OfficeXmlNode Result, Func<PdfCore.PdfPageNumberContext, string?> Format, bool ComparesPages);

    /// <summary>
    /// Brings the fields of the body that Word calculates for the page up to date, and returns those that the layout goes on with. A
    /// field whose result is not certain keeps what it stores, which the report says.
    /// </summary>
    private static List<NativePageReference> RefreshNativeFields(WordDocument document, WordPdfExportOptions options, CancellationToken cancellationToken) {
        var kept = new List<WordFieldUpdater.KeptField>(WordFieldUpdater.UpdatePrintedFields(document, cancellationToken));
        List<NativePageReference> references = ReadNativePageReferences(document, kept, cancellationToken);
        foreach (var reasons in kept.Where(field => !IsNativeHiddenRunContent(document, field.Field)).GroupBy(field => field.Reason)) {
            WordFieldUpdater.KeptField first = reasons.First();
            int count = reasons.Count();
            options.Report.Add(new PdfCore.PdfConversionWarning("OfficeIMO.Word.Pdf", OfficeDiagnosticCodes.NativeFieldResultUnavailable, "body",
                (count == 1 ? "The field " + first.Code.Trim() + " shows its" : count.ToString(System.Globalization.CultureInfo.InvariantCulture) + " fields, the first of them " + first.Code.Trim() + ", show their") +
                " stored result. Reason: " + reasons.Key.TrimEnd('.') + ".", OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None));
        }
        return references;
    }

    /// <summary>
    /// Reads the fields whose text is brought up to date while the pages are laid out, as Word does, and gives each text a run of its
    /// own. It replaces the whole result, however many pieces that has. A field without a bookmark, without a drawn result or with a
    /// switch that asks for something else keeps what it stores, as does one whose text was moved away.
    /// </summary>
    private static List<NativePageReference> ReadNativePageReferences(WordDocument document, List<WordFieldUpdater.KeptField> kept, CancellationToken cancellationToken) {
        var references = new List<NativePageReference>();
        Dictionary<string, OfficeXmlNode>? bookmarks = null;
        List<NativeField> fields = ReadNativeFields(document.BodyNode(), cancellationToken);
        var positions = new NativeFieldPositions(document);
        // The fields that show a number, and those that were in the result it replaced.
        var replaced = new HashSet<NativeField>();
        foreach (NativeField field in fields) {
            if (field.Parent != null && replaced.Contains(field.Parent)) {
                replaced.Add(field);
                continue;
            }
            string code = field.Code.ToString();
            if (!field.IsShown || !field.InResult || field.IsLocked || code.IndexOf(NativeNestedFieldSign) >= 0) continue;
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(code);
            bool comparesPlaces = HasSwitch(parsed, 'p');
            if (parsed.FieldType is not (WordFieldType.Page or WordFieldType.NumPages or WordFieldType.SectionPages or WordFieldType.PageRef) &&
                !(parsed.FieldType == WordFieldType.Ref && comparesPlaces)) continue;
            OfficeXmlNode run = field.EnumerateResult().FirstOrDefault(node => node.IsW("t")).Ancestor(WordXml.W, "r");
            // A result without text is reported on its own.
            if (run.IsNone) continue;
            string? reason = Read(out OfficeXmlNode bookmark, out Func<PdfCore.PdfPageNumberContext, string?>? format, out string? text);
            if (reason == null) {
                OfficeXmlNode result = JoinNativeFieldResult(document, field);
                if (result.IsNone) continue;
                replaced.Add(field);
                if (text != null) result.SetInnerText(text);
                else references.Add(new NativePageReference(bookmark, result, format!, comparesPlaces));
            } else kept.Add(new WordFieldUpdater.KeptField(run, code, reason));

            string? Read(out OfficeXmlNode target, out Func<PdfCore.PdfPageNumberContext, string?>? show, out string? fixedText) {
                target = default;
                show = null;
                fixedText = null;
                if (parsed.Diagnostics.Count > 0) return string.Join(" ", parsed.Diagnostics);
                if (field.Parent is { } parent && NativeReplacedResultCode.IsMatch(parent.Code.ToString())) return "it stands in the result of another field";
                bool namesBookmark = parsed.FieldType is WordFieldType.PageRef or WordFieldType.Ref;
                if (parsed.Instructions.Count != (namesBookmark ? 1 : 0) ||
                    parsed.Switches.Any(part => !namesBookmark || !part.Equals("\\h", StringComparison.OrdinalIgnoreCase) && !part.Equals("\\p", StringComparison.OrdinalIgnoreCase)))
                    return "it has a switch or a name that is not known";
                if (namesBookmark) {
                    bookmarks ??= ReadNativeBookmarks(document.BodyNode());
                    if (!bookmarks.TryGetValue(parsed.Instructions[0].Trim('"'), out target)) return "its bookmark does not exist";
                }
                bool english = WordFieldUpdater.IsEnglishText(document, run);
                // Word writes these words in the language of its own menus.
                if (comparesPlaces && !english) return "its text is in another language";
                bool? below = comparesPlaces ? positions.IsBelow(target, field.ResultStart) : null;
                if (comparesPlaces && below == null) return "it or its bookmark is in a text box";
                string place = below == true ? "below" : "above";
                if (parsed.FieldType == WordFieldType.Ref) {
                    return WordFieldUpdater.TryApplyReferenceTextFormat(parsed.FormatSwitches, place, out fixedText, out _) ? null : "its text format is not known";
                }
                if (parsed.FieldType == WordFieldType.SectionPages && !positions.HasPagesOfItsOwn(field.ResultStart)) return "its section shares a page with another one";
                Func<int, PdfCore.PdfPageNumberStyle?, string?> write;
                if (string.IsNullOrWhiteSpace(parsed.NumericPictureSwitch) && TryMapNativePageNumberFieldStyle(code, out PdfCore.PdfPageNumberStyle? style) &&
                    style is not (PdfCore.PdfPageNumberStyle.LowerLetter or PdfCore.PdfPageNumberStyle.UpperLetter))
                    write = (number, pageStyle) => (style ?? pageStyle) is not { } shown || number > MaximumNativeRomanPage &&
                        shown is PdfCore.PdfPageNumberStyle.LowerRoman or PdfCore.PdfPageNumberStyle.UpperRoman ? null : PdfCore.PdfPageNumberFormatter.Format(number, shown);
                else if (WordFieldUpdater.FormatPrintedPageNumber(parsed, 1, english) != null)
                    write = (number, _) => WordFieldUpdater.FormatPrintedPageNumber(parsed, number, english);
                else return "its number format is not known for the language of the text";
                show = parsed.FieldType switch {
                    WordFieldType.NumPages => page => write(page.DocumentPages, PdfCore.PdfPageNumberStyle.Arabic),
                    WordFieldType.SectionPages => page => write(page.SectionPages, PdfCore.PdfPageNumberStyle.Arabic),
                    _ when comparesPlaces => page => page.HoldsField ? place : write(page.Number, page.Style) is { } number ? "on page " + number : null,
                    _ => page => write(page.Number, page.Style)
                };
                return null;
            }
        }
        return references;

        static bool HasSwitch(WordFieldInventory.ParsedFieldInstruction parsed, char letter) =>
            parsed.Switches.Any(part => part.Length == 2 && char.ToLowerInvariant(part[1]) == letter);
    }

    // Larger Roman numbers are long rows of the same letter.
    private const int MaximumNativeRomanPage = 32767;

    private static readonly Regex NativeReplacedResultCode = new("^\\s*(?:IF|REF|SEQ|SECTION|SECTIONPAGES|PAGE|NUMPAGES|PAGEREF)\\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>Where things stand in the body of a document, read on first use.</summary>
    private sealed class NativeFieldPositions(WordDocument document) {
        private Dictionary<OfficeXmlNode, int>? _order;
        private Dictionary<OfficeXmlNode, int>? _sections;
        private readonly List<bool> _sharesPage = new();

        /// <summary>Whether a bookmark stands after a field, or null when one of them is not in the text of the body itself.</summary>
        internal bool? IsBelow(OfficeXmlNode bookmark, OfficeXmlNode field) {
            if (_order == null) {
                _order = new Dictionary<OfficeXmlNode, int>();
                foreach (OfficeXmlNode node in EnumerateNativeStoryContent(document.BodyNode(), removed: true))
                    if (node.IsW("bookmarkStart") || node.IsW("fldChar") || node.IsW("fldSimple")) _order[node] = _order.Count;
            }
            return _order.TryGetValue(bookmark, out int start) && _order.TryGetValue(field, out int place) ? start > place : null;
        }

        /// <summary>Whether the section of a field begins and ends with a page.</summary>
        internal bool HasPagesOfItsOwn(OfficeXmlNode field) {
            OfficeXmlNode body = document.BodyNode();
            if (_sections == null) {
                _sections = new Dictionary<OfficeXmlNode, int>();
                foreach (OfficeXmlNode block in body.Elements()) {
                    _sections[block] = _sharesPage.Count;
                    List<OfficeXmlNode> ends = block.IsW("sectPr") ? new List<OfficeXmlNode> { block } : block.DescendantElements().Where(node => node.IsW("sectPr")).ToList();
                    foreach (OfficeXmlNode end in ends)
                        _sharesPage.Add(ends.Count > 1 || end != block && end.Parent.Parent != block || end.WChild("type").WAttr("val") is "continuous" or "nextColumn");
                }
            }
            OfficeXmlNode outer = field;
            while (outer.Exists && outer.Parent != body) outer = outer.Parent;
            // A section ends where the next one begins, and the first one begins the document.
            return _sections.TryGetValue(outer, out int section) && (section == 0 || !Shares(section)) && !Shares(section + 1);

            bool Shares(int index) => index < _sharesPage.Count && _sharesPage[index];
        }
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

    private sealed partial class NativeStyleReferences {
        /// <summary>The text of a field that the layout keeps current, with the marks of the pages it depends on.</summary>
        private PdfCore.PdfPageNumberText CreatePageNumber(WordDocument document, NativePageReference field, CancellationToken cancellationToken) {
            int own = field.Bookmark.IsNone || field.ComparesPages ? MarkField(field.Result.Parent) : -1;
            return new PdfCore.PdfPageNumberText(field.Bookmark.IsNone ? own : 2 * GetBookmarkMark(document, field.Bookmark, cancellationToken),
                field.ComparesPages ? own : -1, field.Format, WordXml.VisibleText(field.Result));
        }

        private int MarkField(OfficeXmlNode run) {
            int mark = _texts.Count;
            _texts.Add((string.Empty, Array.Empty<TextPart>(), mark));
            AddMark(run, GetMark(mark) + NativeReviewMarkup.BalloonStartSuffix);
            return 2 * mark;
        }
    }
}
