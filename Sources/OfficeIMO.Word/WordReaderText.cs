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
    private int _boxEnd = -1;

    internal int Length => _text.Length;
    internal string Since(int start) => _text.ToString(start, _text.Length - start);
    internal void Truncate(int length) => _text.Length = length;

    /// <summary>Whether the text ends with the line break that closes a text box, which nothing follows.</summary>
    internal bool EndsWithBoxBreak => _boxEnd == _text.Length && _text[_boxEnd - 1] == '\n';

    /// <summary>Adds what a run shows, given the fields that are open before it.</summary>
    internal void AppendRun(OfficeXmlNode run, WordComplexFieldRunVisibility.FieldState? fields) {
        bool hidden = WordParagraph.IsHiddenCommentReferenceRun(run);
        var visibility = new WordComplexFieldRunVisibility(fields);
        foreach (OfficeXmlNode child in run.SelectedChildren()) {
            if (!hidden && visibility.IsVisible && !child.Is(W, "rPr")) Append(child);
            if (child.Is(W, "fldChar")) visibility.Observe(child);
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
                    if (ReadLegacyCheckBox(element) is bool field) _text.Append(field ? CheckedBox : UncheckedBox);
                    return;
                case "sym":
                    _text.Append(OfficeSymbolFontEncoding.GetSymbolText(element.WAttr("font"), element.WAttr("char")));
                    return;
                case "sdt" when ReadCheckBox(element) is bool control:
                    _text.Append(control ? CheckedBox : UncheckedBox);
                    return;
                case "p":
                    BreakLine();
                    break;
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
