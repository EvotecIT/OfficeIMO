using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

[PowerForge.Fluent.Fluent]
public sealed partial class WordPaperStyle {
    /// <summary>Applies horizontal hairlines, a muted header, and matched header/value alignment for numeric columns. Cell fills are retained.</summary>
    /// <param name="table">The table to style.</param>
    /// <param name="hasHeader">Whether the first row contains column labels.</param>
    /// <param name="allowRowSplit">Whether long evidence rows may continue on another page.</param>
    /// <param name="alignNumericColumns">Whether columns containing only numbers should align right, including their headers.</param>
    public void ApplyTable(WordTable table, bool hasHeader = true, bool allowRowSplit = false, bool alignNumericColumns = true) {
        ArgumentNullException.ThrowIfNull(table);
        table.Style = WordTableStyle.TableNormal;
        table.Width = WordTableWidth.Percent(100);
        table.RepeatHeaderRowAtTheTopOfEachPage = hasHeader;
        table.AllowRowToBreakAcrossPages = allowRowSplit;
        table.StyleDetails!.SetCustomBorders(topStyle: WordBorderStyle.Nil, bottomStyle: WordBorderStyle.Nil,
            leftStyle: WordBorderStyle.Nil, rightStyle: WordBorderStyle.Nil,
            insideHStyle: WordBorderStyle.Single, insideHSize: RuleSize,
            insideHColor: OfficeIMO.OfficeColor.Parse(Border, OfficeColorSyntax.Hex), insideVStyle: WordBorderStyle.Nil);
        table.StyleDetails.MarginDefaultTop = TableCellVerticalPadding;
        table.StyleDetails.MarginDefaultBottom = TableCellVerticalPadding;
        table.StyleDetails.MarginDefaultLeft = TableCellHorizontalPadding;
        table.StyleDetails.MarginDefaultRight = TableCellHorizontalPadding;
        // Styling cells never adds or removes rows, so one row list serves the whole pass.
        IReadOnlyList<WordTableRow> tableRows = table.Rows;
        int columnCount = tableRows.Count == 0 ? 0 : tableRows[0].Cells.Count;
        var numericColumns = new HashSet<int>();
        if (alignNumericColumns) {
            for (int column = 0; column < columnCount; column++) {
                string[] values = tableRows.Skip(hasHeader ? 1 : 0).Where(row => row.Cells.Count > column)
                    .Select(row => string.Join(" ", row.Cells[column].Paragraphs.Select(p => p.Text))).Where(text => !string.IsNullOrWhiteSpace(text)).ToArray();
                if (values.Length > 0 && values.All(IsNumeric)) numericColumns.Add(column);
            }
        }
        for (int row = 0; row < tableRows.Count; row++) {
            IReadOnlyList<WordTableCell> cells = tableRows[row].Cells;
            for (int column = 0; column < cells.Count; column++) {
                WordTableCell cell = cells[column];
                // Explicit cell borders can otherwise override the table's border contract.
                WordXmlEdits.RemoveChild(cell.Node().WChild("tcPr"), "tcBorders");
                bool header = hasHeader && row == 0;
                if (header) cell.ShadingFillValue = Surface;
                foreach (WordParagraph paragraph in cell.Paragraphs) {
                    paragraph.FontFamily = FontFamily;
                    paragraph.FontSize = header ? global::OfficeIMO.OfficeLength.Points(9) : TableFontSize;
                    paragraph.Bold = header;
                    paragraph.RunColorValue = header ? Muted : Ink;
                    paragraph.LineSpacingBefore = TableParagraphSpacing;
                    paragraph.LineSpacingAfter = TableParagraphSpacing;
                    if (TableLineSpacing.HasValue) {
                        paragraph.LineSpacing = WordLineSpacing.Exact(TableLineSpacing.Value);
                    }
                    paragraph.ParagraphAlignment = numericColumns.Contains(column) ? WordParagraphAlignment.Right : WordParagraphAlignment.Left;
                    if (!header && numericColumns.Contains(column)) {
                        paragraph.ParagraphAlignment = WordParagraphAlignment.Right;
                        foreach (OfficeXmlNode run in paragraph.ParagraphNode.Children(W, "r")) {
                            OfficeXmlNode properties = run.GetOrPrependChild(W, "rPr");
                            OfficeXmlNode old = properties.Child(W14, "numSpacing");
                            if (old.Exists) old.Remove();
                            OfficeXmlNode spacing = properties.CreateElement(W14, "numSpacing", "w14");
                            WordXmlNodes.SetAttribute(spacing, "w14", W14, "val", "tabular");
                            OfficeXmlNode following = properties.FirstChild;
                            while (following.Exists && following.LocalName != "extLst" &&
                                   !following.Is(W, "rPrChange") &&
                                   !following.Is(W14, "stylisticSets") && !following.Is(W14, "cntxtAlts")) {
                                following = following.NextSibling;
                            }
                            properties.InsertBefore(spacing, following);
                        }
                    }
                }
            }
        }
    }

    /// <summary>Adds a two-column evidence table using the paper rules and preserving multiline values.</summary>
    /// <param name="document">The destination document.</param>
    /// <param name="rows">Labels and their evidence text, in display order.</param>
    /// <param name="keyHeader">First column label.</param>
    /// <param name="valueHeader">Second column label.</param>
    /// <param name="allowRowSplit">Whether long evidence may continue on another page.</param>
    /// <param name="hasHeader">Whether to include a header row; false is useful for cover and definition tables.</param>
    /// <returns>The styled evidence table.</returns>
    public WordTable AddKeyValueTable(WordDocument document, IEnumerable<KeyValuePair<string, string>> rows,
        string keyHeader = "Field", string valueHeader = "Value", bool allowRowSplit = false, bool hasHeader = true) {
        var values = rows.ToList();
        int offset = hasHeader ? 1 : 0;
        WordTable table = document.AddTable(Math.Max(1, values.Count + offset), 2, WordTableStyle.TableNormal);
        // Filling cells never adds or removes rows, so one row list serves every row.
        IReadOnlyList<WordTableRow> tableRows = table.Rows;
        if (hasHeader) {
            SetCellText(tableRows[0].Cells[0], keyHeader);
            SetCellText(tableRows[0].Cells[1], valueHeader);
        }
        for (int row = 0; row < values.Count; row++) {
            IReadOnlyList<WordTableCell> cells = tableRows[row + offset].Cells;
            SetCellText(cells[0], values[row].Key);
            SetCellText(cells[1], values[row].Value);
        }
        ApplyKeyValueTable(table, hasHeader: hasHeader, allowRowSplit: allowRowSplit);
        if (!hasHeader) {
            foreach (WordTableRow row in table.Rows) ApplyCellTone(row.Cells[0], Muted);
        }
        return table;
    }

    /// <summary>Styles a key/value or definition table with all labels and values aligned left, including numbers.</summary>
    public void ApplyKeyValueTable(WordTable table, bool hasHeader = true, bool allowRowSplit = false)
        => ApplyTable(table, hasHeader, allowRowSplit, alignNumericColumns: false);

    /// <summary>Styles a compact count table with content-sized columns and a right-aligned value column and header.</summary>
    public void ApplyCountTable(WordTable table, bool hasHeader = true) {
        ApplyTable(table, hasHeader);
        table.AutoFitToContents();
        foreach (WordTableRow row in table.Rows) {
            if (row.Cells.Count < 2) continue;
            foreach (WordParagraph paragraph in row.Cells[1].Paragraphs) paragraph.ParagraphAlignment = WordParagraphAlignment.Right;
        }
    }

    /// <summary>Adds a content-sized count table. Unknown values may be supplied as text alongside numeric counts.</summary>
    public WordTable AddCountTable(WordDocument document, IEnumerable<KeyValuePair<string, string>> rows,
        string keyHeader = "Metric", string valueHeader = "Count") {
        WordTable table = AddKeyValueTable(document, rows, keyHeader, valueHeader);
        ApplyCountTable(table);
        return table;
    }

}
