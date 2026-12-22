using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    /// <summary>Projects actual page and column breaks as text separators without changing literal U+2028 text.</summary>
    internal string GetTextWithNonTextBreakReplacement(char replacement) {
        string text = Text;
        IReadOnlyDictionary<int, WordBreakType>? breaks = GetNonTextBreakPositions();
        if (breaks == null) return text;
        char[] projected = text.ToCharArray();
        foreach (int position in breaks.Keys) projected[position] = replacement;
        return new string(projected);
    }

    /// <summary>Reads visible XML text with a selected separator only at actual page and column break positions.</summary>
    internal static string ReadVisibleText(OfficeXmlNode element, char nonTextBreakReplacement) {
        var text = new StringBuilder();
        var breaks = new Dictionary<int, WordBreakType>();
        AppendVisibleText(text, element, breaks);
        foreach (int position in breaks.Keys) text[position] = nonTextBreakReplacement;
        return text.ToString();
    }

    // Positions share the visible-text traversal, so literal U+2028 text is never mistaken for a page break.
    internal IReadOnlyDictionary<int, WordBreakType>? GetNonTextBreakPositions() {
        OfficeXmlNode run = VisibleRunNode.IsNone ? InlineRunNode : VisibleRunNode;
        if (run.IsNone && IsCheckBox) return null;
        OfficeXmlNode element = run.IsNone ? InlineControl : run;
        if (element.IsNone) element = InlineHyperlinkNode;
        Dictionary<int, WordBreakType> breaks;
        if (element.IsNone && Field?.CurrentNodes() is { } field) {
            element = field.SimpleField;
            if (element.IsNone) {
                if (!field.Runs.Any(ContainsNonTextWrappingBreak)) return null;
                breaks = new Dictionary<int, WordBreakType>();
                ReadComplexFieldResultText(field.Runs, breaks);
                return breaks.Count == 0 ? null : breaks;
            }
        }
        if (element.IsNone || !ContainsNonTextWrappingBreak(element)) return null;
        breaks = new Dictionary<int, WordBreakType>();
        AppendVisibleText(new StringBuilder(), element, breaks);
        return breaks.Count == 0 ? null : breaks;
    }

    private static bool ContainsNonTextWrappingBreak(OfficeXmlNode element) =>
        WordFieldInventory.EnumerateFieldContent(element).Any(child => child.Is(W, "br") &&
            child.WAttr("type") is not (null or "textWrapping"));
}
