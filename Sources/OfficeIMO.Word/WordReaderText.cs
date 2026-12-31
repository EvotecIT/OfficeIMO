using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// The text of a paragraph as the Reader returns it. <see cref="WordParagraph.Text"/> is what an edit replaces, so it leaves
/// out what the text setter keeps beside the text. This adds those parts: the state of check boxes, the choice of drop-down form fields, the characters of
/// <c>w:sym</c> symbols and the words of grouped shapes, with each text box and each of its paragraphs on lines of their own.
/// </summary>
/// <remarks><see cref="WordStreamedBodyText"/> reads the same text without the model.</remarks>
internal sealed class WordReaderText {
    internal const char CheckedBox = '\u2612';
    internal const char UncheckedBox = '\u2610';
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const int MaximumDepth = 256;
    private readonly StringBuilder _text = new();
    // Where the text of each run starts, in order; it goes up to the start of the next one.
    private readonly List<(WordRunInfo? Run, int Start)> _runs = new();
    private int _boxEnd = -1;
    // The open fields of the current paragraph: where the stored result starts of a check box or drop-down and how much text shows
    // its choice before that, or -1 for another field.
    private List<(int Start, int Choice, int BoxEnd)> _fields = new();

    internal int Length => _text.Length;

    /// <summary>Starts the text of the next run.</summary>
    internal void StartRun() => _runs.Add((null, _text.Length));

    /// <summary>Whether the run that was started last has added text.</summary>
    internal bool RunHasText => _text.Length > _runs[_runs.Count - 1].Start;

    /// <summary>Names the run that was started last. <see cref="Complete"/> gives it its text.</summary>
    internal WordRunInfo SetRun(WordRunInfo run) {
        _runs[_runs.Count - 1] = (run, _runs[_runs.Count - 1].Start);
        return run;
    }

    internal void RemoveSince(int start) => Cut(start, _boxEnd > start ? -1 : _boxEnd);

    // Drops the text after a position. Runs that started later start there now, so what follows belongs to the last one.
    private void Cut(int length, int boxEnd) {
        _boxEnd = boxEnd;
        if (length >= _text.Length) return;
        _text.Length = length;
        for (int index = _runs.Count - 1; index >= 0 && _runs[index].Start > length; index--) _runs[index] = (_runs[index].Run, length);
    }

    /// <summary>Returns the text of the paragraph and gives each run its part, once the whole paragraph was read.</summary>
    internal string Complete() {
        CloseFields();
        // Nothing follows the paragraph's last text box, so its closing line break goes.
        if (_boxEnd == _text.Length && _text[_boxEnd - 1] == '\n') RemoveSince(_boxEnd - 1);
        for (int index = 0; index < _runs.Count; index++) {
            (WordRunInfo? run, int start) = _runs[index];
            int end = index + 1 < _runs.Count ? _runs[index + 1].Start : _text.Length;
            if (run != null) run.Text = _text.ToString(start, end - start);
        }
        return _text.ToString();
    }

    /// <summary>Adds what a run shows, given the fields that are open before it.</summary>
    internal void AppendRun(OfficeXmlNode run, WordComplexFieldRunVisibility.FieldState? fields) {
        bool hidden = WordParagraph.IsHiddenCommentReferenceRun(run);
        var visibility = new WordComplexFieldRunVisibility(fields);
        foreach (OfficeXmlNode child in run.SelectedChildren()) {
            if (child.Is(W, "fldChar")) {
                AppendFieldMark(child, !hidden && visibility.IsVisible);
                visibility.Observe(child);
            } else if (!hidden && visibility.IsVisible && !child.Is(W, "rPr")) {
                Append(child);
            }
        }
    }

    // A check box shows its state and a drop-down its choice. The result the field stores goes when the field ends in the same paragraph.
    private void AppendFieldMark(OfficeXmlNode mark, bool visible) {
        switch (mark.WAttr("fldCharType")) {
            case "begin":
                string? shown = visible ? ReadLegacyFormField(mark) : null;
                _text.Append(shown);
                _fields.Add((shown != null ? _text.Length : -1, shown?.Length ?? 0, _boxEnd));
                break;
            case "end" when _fields.Count > 0:
                (int start, _, int boxEnd) = _fields[_fields.Count - 1];
                _fields.RemoveAt(_fields.Count - 1);
                if (start >= 0) Cut(start, boxEnd);
                break;
        }
    }

    // A field that ends in a later paragraph keeps its stored result, so its choice must not stand beside it.
    private void CloseFields() {
        for (int index = _fields.Count - 1; index >= 0; index--) {
            (int start, int choice, _) = _fields[index];
            if (start < 0 || start >= _text.Length) continue;
            (int from, int count) = FindRepeatedChoice(_text.ToString(start - choice, _text.Length - start + choice), choice);
            if (count == 0) continue;
            from += start - choice;
            _text.Remove(from, count);
            if (_boxEnd >= from + count) _boxEnd -= count;
            for (int run = _runs.Count - 1; run >= 0 && _runs[run].Start > from; run--) _runs[run] = (_runs[run].Run, Math.Max(from, _runs[run].Start - count));
        }
        _fields.Clear();
    }

    /// <summary>
    /// Finds what to remove from the choice of a form field and the stored result behind it. The state of a check box replaces the
    /// box that Word stored; a stored drop-down entry replaces the choice.
    /// </summary>
    internal static (int Start, int Length) FindRepeatedChoice(string text, int choice) =>
        string.IsNullOrWhiteSpace(text.Substring(choice)) ? default
            : text[0] is not (CheckedBox or UncheckedBox) ? (0, choice)
            : text[choice] is CheckedBox or UncheckedBox ? (choice, 1) : default;

    internal void Append(string text) => _text.Append(text);

    internal void Append(OfficeXmlNode element) => Append(element, 0);

    private void Append(OfficeXmlNode element, int depth) {
        if (WordXml.IsLockedCanvas(element)) {
            AppendLockedCanvas(element, depth);
            return;
        }
        if (element.IsNone || element.LocalName == "extLst" || !element.IsModelElement() || !WordXml.IsWordStoryMarkup(element)) return;
        if (depth >= MaximumDepth) throw new InvalidDataException("Word inline text exceeds the supported depth.");
        if (element.NamespaceId == OfficeXmlNamespaces.Math) {
            WordParagraph.AppendVisibleText(_text, element);
            return;
        }
        if (element.NamespaceId == W) {
            switch (element.LocalName) {
                case "t": case "tab": case "ptab": case "cr": case "br": case "noBreakHyphen": case "softHyphen":
                case "commentReference": case "instrText": case "del": case "moveFrom":
                case "r" when WordParagraph.IsHiddenCommentReferenceRun(element):
                    WordParagraph.AppendVisibleText(_text, element);
                    return;
                case "fldChar":
                    AppendFieldMark(element, visible: true);
                    return;
                case "sym":
                    _text.Append(OfficeSymbolFontEncoding.GetSymbolText(element.WAttr("font"), element.WAttr("char")));
                    return;
                case "sdt" when ReadCheckBox(element) is bool control:
                    _text.Append(control ? CheckedBox : UncheckedBox);
                    return;
                case "p":
                    BreakLine();
                    List<(int Start, int Choice, int BoxEnd)> outerFields = _fields;
                    _fields = new List<(int Start, int Choice, int BoxEnd)>();
                    AppendChildren(element, depth);
                    CloseFields();
                    _fields = outerFields;
                    return;
                case "txbxContent":
                    int start = _text.Length;
                    BreakLine();
                    int content = _text.Length;
                    AppendChildren(element, depth);
                    if (_text.Length == content) {
                        _text.Length = start;
                    } else {
                        BreakLine();
                        _boxEnd = _text.Length;
                    }
                    return;
            }
        }
        AppendChildren(element.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")
            ? WordAlternateContentResolver.SelectBranch(element) : element, depth);
    }

    private void AppendChildren(OfficeXmlNode element, int depth) {
        for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling) Append(child, depth + 1);
    }

    // The shapes of a locked canvas hold DrawingML text, each paragraph on a line of its own like the text of a text box.
    private void AppendLockedCanvas(OfficeXmlNode canvas, int depth) {
        int start = _text.Length;
        BreakLine();
        int content = _text.Length;
        AppendShapeText(canvas, depth);
        if (_text.Length == content) {
            _text.Length = start;
        } else {
            BreakLine();
            _boxEnd = _text.Length;
        }
    }

    private void AppendShapeText(OfficeXmlNode parent, int depth) {
        if (depth >= MaximumDepth) throw new InvalidDataException("Word inline text exceeds the supported depth.");
        foreach (OfficeXmlNode node in WordAlternateContentResolver.EnumerateEffectiveChildren(parent)) {
            if (node.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(node)) continue;
            if (node.Is(WordXml.A, "t")) {
                _text.Append(node.InnerText);
                continue;
            }
            if (node.Is(WordXml.A, "p")) BreakLine();
            else if (node.Is(WordXml.A, "br")) _text.Append('\n');
            AppendShapeText(node, depth + 1);
        }
    }

    private void BreakLine() {
        if (_text.Length > 0 && _text[_text.Length - 1] != '\n') _text.Append('\n');
    }

    /// <summary>Whether a check box content control is ticked, or null for another control.</summary>
    private static bool? ReadCheckBox(OfficeXmlNode control) {
        OfficeXmlNode box = control.WChild("sdtPr").Elements(WordXml.W14, "checkbox").FirstOrDefault();
        if (box.IsNone) return null;
        OfficeXmlNode state = box.Elements(WordXml.W14, "checked").FirstOrDefault();
        return state.Exists && IsTicked(state.Attr(WordXml.W14, "val"));
    }

    internal static bool IsTicked(string? value) => value == null || WordXml.ParseOnOff(value) == true;

    /// <summary>
    /// What Word shows for the FORMCHECKBOX or FORMDROPDOWN field that starts at a mark, whatever result the field stores, or
    /// null for another field and for a drop-down without a choice.
    /// </summary>
    internal static string? ReadLegacyFormField(OfficeXmlNode fieldBegin) {
        if (fieldBegin.WAttr("fldCharType") != "begin") return null;
        OfficeXmlNode data = fieldBegin.WChild("ffData");
        OfficeXmlNode box = data.WChild("checkBox");
        if (box.Exists) {
            OfficeXmlNode state = box.WChild("checked");
            if (state.IsNone) state = box.WChild("default");
            return CheckBoxText(state.OnOff() == true);
        }
        OfficeXmlNode list = data.WChild("ddList");
        return list.IsNone ? null : SelectEntry(list.WElements("listEntry").Select(static entry => entry.WAttr("val")),
            list.WChild("result").WAttr("val"), list.WChild("default").WAttr("val"));
    }

    internal static string CheckBoxText(bool ticked) => (ticked ? CheckedBox : UncheckedBox).ToString();

    /// <summary>The entry a drop-down form field shows: the chosen one, else the default one, else the first.</summary>
    internal static string? SelectEntry(IEnumerable<string?> entries, string? chosen, string? byDefault) {
        int index = WordXml.ParseInt32(chosen) ?? WordXml.ParseInt32(byDefault) ?? 0;
        return index >= 0 && entries.ElementAtOrDefault(index) is { Length: > 0 } entry ? entry : null;
    }
}
