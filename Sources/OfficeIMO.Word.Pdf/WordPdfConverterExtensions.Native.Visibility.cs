namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static bool GetNativeParagraphHiddenDefault(WordParagraph paragraph) =>
        GetNativeParagraphStyleDefaults(paragraph).Hidden ??
        GetNativeRunDefaults(paragraph._document).WChild("vanish").OnOff() ?? false;

    private static bool ShouldRenderNativeEmptyParagraphLineBox(WordParagraph paragraph) {
        // A paragraph mark inherits run defaults independently of the visible text.
        OfficeXmlNode markProperties = paragraph.Node().WChild("pPr").WChild("rPr");
        bool hiddenMark = markProperties.WChild("vanish").OnOff() ??
            GetNativeCharacterStyleDefaults(paragraph._document, markProperties).Hidden ??
            GetNativeParagraphHiddenDefault(paragraph);
        return !hiddenMark;
    }

    /// <summary>
    /// Whether the text or equation run holding <paramref name="element"/> is hidden text, by the same rule as
    /// <see cref="IsNativeHiddenTextRun"/>: direct <c>w:vanish</c>, then the character style, then the paragraph defaults.
    /// </summary>
    private static bool IsNativeHiddenRunContent(WordDocument document, OfficeXmlNode element) {
        OfficeXmlNode run = default, paragraph = default;
        for (OfficeXmlNode ancestor = element; !ancestor.IsNone; ancestor = ancestor.Parent) {
            if (run.IsNone && (ancestor.IsW("r") || ancestor.Is(WordXml.M, "r"))) run = ancestor;
            else if (ancestor.IsW("p")) { paragraph = ancestor; break; }
        }
        if (run.IsNone) return false;
        OfficeXmlNode runProperties = run.WChild("rPr");
        return runProperties.WChild("vanish").OnOff() ??
            GetNativeCharacterStyleDefaults(document, runProperties).Hidden ??
            (!paragraph.IsNone && GetNativeParagraphHiddenDefault(document.ParagraphView(paragraph)));
    }

    /// <summary>Whether all the text of an equation is hidden. Word draws nothing of it then, and its line takes no room for it.</summary>
    private static bool IsNativeHiddenEquation(WordDocument document, OfficeXmlNode equation) {
        bool hasText = false;
        foreach (OfficeXmlNode run in equation.Descendants(WordXml.M, "r")) {
            if (!IsNativeHiddenRunContent(document, run)) return false;
            hasText = true;
        }
        return hasText;
    }

    /// <summary>
    /// The table's rows that Word shows. Word leaves out a row marked hidden when nothing in it is visible: all its
    /// paragraph marks and text are hidden, directly or by a style. A row that holds a picture or an
    /// object is kept, and so is one that takes part in a vertical merge, whose spans count the source rows. Rows also
    /// stay when the table style formats them by position, because Word counts the hidden ones for that.
    /// A table with no row left disappears.
    /// </summary>
    internal static IReadOnlyList<WordTableRow> GetNativeVisibleTableRows(WordTable table) {
        if (GetNativeTableRowGroup(table) is { } group) return group.Rows;
        IReadOnlyList<WordTableRow> rows = table.Rows;
        if (!rows.Any(IsNativeMarkedHidden) || FormatsNativeRowsByPosition(table)) return rows;
        List<WordTableRow>? visible = null;
        for (int index = 0; index < rows.Count; index++) {
            if (IsNativeHiddenTableRow(table.Document, rows[index])) visible ??= rows.Take(index).ToList();
            else visible?.Add(rows[index]);
        }
        return visible ?? rows;
    }

    /// <summary>The rows of a whole table that Word doesn't show but still counts when it sizes the columns.</summary>
    internal static IEnumerable<WordTableRow> GetNativeHiddenTableRows(WordTable table) {
        if (GetNativeTableRowGroup(table) != null) return Array.Empty<WordTableRow>();
        IReadOnlyList<WordTableRow> visible = GetNativeVisibleTableRows(table);
        return visible.Count == table.Rows.Count ? Array.Empty<WordTableRow>()
            : table.Rows.Where(row => IsNativeHiddenTableRow(table.Document, row));
    }

    private static bool IsNativeMarkedHidden(WordTableRow row) => row.Node().WChild("trPr").WChild("hidden").OnOff() == true;

    /// <summary>Whether the table shows a first-row, last-row or row-band format of its style.</summary>
    private static bool FormatsNativeRowsByPosition(WordTable table) =>
        GetNativeTableStyleChain(table.Document, GetNativeTableStyleId(table)).Any(style =>
            style.WElements("tblStylePr").Any(format => format.WAttr("type") switch {
                NativeFirstRowStyle => table.ConditionalFormattingFirstRow == true,
                NativeLastRowStyle => table.ConditionalFormattingLastRow == true,
                NativeBand1HorizontalStyle or NativeBand2HorizontalStyle => table.ConditionalFormattingNoHorizontalBand != true,
                _ => false
            }));

    private static bool IsNativeHiddenTableRow(WordDocument document, WordTableRow row) {
        if (!IsNativeMarkedHidden(row)) return false;
        foreach (OfficeXmlNode node in row.Node().DescendantElements()) {
            if (node.IsW("vMerge") || node.IsW("drawing") || node.IsW("pict") || node.IsW("object") ||
                node.IsW("p") && ShouldRenderNativeEmptyParagraphLineBox(document.ParagraphView(node)) ||
                (node.IsW("r") || node.Is(WordXml.M, "r")) && !IsNativeHiddenRunContent(document, node)) return false;
        }
        return true;
    }

    private static bool IsNativeHiddenTextRun(WordParagraph paragraph, WordParagraph? fallback = null) {
        OfficeXmlNode runProperties = GetNativeRunProperties(paragraph);
        NativeCharacterStyleDefaults characterStyle = GetNativeCharacterStyleDefaults(paragraph._document, runProperties);
        return runProperties.WChild("vanish").OnOff() ??
            characterStyle.Hidden ?? GetNativeParagraphHiddenDefault(fallback ?? paragraph);
    }
}
