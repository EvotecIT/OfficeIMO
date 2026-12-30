using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// The text of a paragraph as the Reader returns it. <see cref="WordParagraph.Text"/> is what an edit replaces, so it leaves
/// out what the text setter keeps beside the text. This adds those parts: the state of check boxes, the characters of
/// <c>w:sym</c> symbols and the words of grouped shapes, with each text box and each of its paragraphs on lines of their own.
/// </summary>
/// <remarks><see cref="WordStreamedBodyText"/> reads the same text without the model.</remarks>
internal sealed class WordReaderText {
    internal const char CheckedBox = '\u2612';
    internal const char UncheckedBox = '\u2610';
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const int MaximumDepth = 256;
    private readonly StringBuilder _text = new();
    private readonly List<(WordRunInfo Run, int Start)> _runs = new();
    private int _boxEnd = -1;
    // The open fields of the current paragraph: where the result of a check box starts, or -1 for another field.
    private List<(int Start, int BoxEnd)> _fields = new();

    internal int Length => _text.Length;
    internal string Since(int start) => _text.ToString(start, _text.Length - start);

    /// <summary>Links a run to the text it added from a position on, so that a later cut reaches it too.</summary>
    internal WordRunInfo Track(WordRunInfo run, int start) {
        _runs.Add((run, start));
        return run;
    }

    internal void RemoveSince(int start) => Cut(start, _boxEnd > start ? -1 : _boxEnd);

    // Drops the text after a position, also from the runs that added it.
    private void Cut(int length, int boxEnd) {
        _boxEnd = boxEnd;
        if (length >= _text.Length) return;
        _text.Length = length;
        for (int index = _runs.Count - 1; index >= 0 && _runs[index].Start + _runs[index].Run.Text.Length > length; index--) {
            (WordRunInfo run, int start) = _runs[index];
            run.Text = start >= length ? string.Empty : run.Text.Substring(0, length - start);
        }
    }

    /// <summary>Whether the text ends with the line break that closes a text box, which nothing follows.</summary>
    internal bool EndsWithBoxBreak => _boxEnd == _text.Length && _text[_boxEnd - 1] == '\n';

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

    // A check box shows its state, and the result the field stores goes when the field ends in the same paragraph.
    private void AppendFieldMark(OfficeXmlNode mark, bool visible) {
        switch (mark.WAttr("fldCharType")) {
            case "begin":
                bool? state = visible ? ReadLegacyCheckBox(mark) : null;
                if (state is bool ticked) _text.Append(ticked ? CheckedBox : UncheckedBox);
                _fields.Add((state.HasValue ? _text.Length : -1, _boxEnd));
                break;
            case "end" when _fields.Count > 0:
                (int start, int boxEnd) = _fields[_fields.Count - 1];
                _fields.RemoveAt(_fields.Count - 1);
                if (start >= 0) Cut(start, boxEnd);
                break;
        }
    }

    internal void Append(string text) => _text.Append(text);

    internal void Append(OfficeXmlNode element) => Append(element, 0);

    private void Append(OfficeXmlNode element, int depth) {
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
                    List<(int Start, int BoxEnd)> outerFields = _fields;
                    _fields = new List<(int Start, int BoxEnd)>();
                    AppendChildren(element, depth);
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

    /// <summary>Whether the FORMCHECKBOX field that starts at a mark is ticked, or null for another field.</summary>
    internal static bool? ReadLegacyCheckBox(OfficeXmlNode fieldBegin) {
        if (fieldBegin.WAttr("fldCharType") != "begin") return null;
        OfficeXmlNode box = fieldBegin.WChild("ffData").WChild("checkBox");
        if (box.IsNone) return null;
        OfficeXmlNode state = box.WChild("checked");
        if (state.IsNone) state = box.WChild("default");
        return state.OnOff() == true;
    }
}
