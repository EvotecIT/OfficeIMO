using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    /// <summary>Applies theme alignment to plain numeric values and their otherwise unaligned header labels.</summary>
    private void ApplyDefaultTableNumberAlignment() {
        OfficeXmlNode paragraph = ParagraphNode;
        OfficeXmlNode cell = paragraph.Parent;
        if (!cell.Is(W, "tc") || cell.ModelChildren("p").Count() != 1 || cell.ModelChildren("tbl").Any()) return;
        OfficeXmlNode table = cell.Ancestor(W, "tbl");
        if (table.WChild("tblPr").WChild("tblStyle").WVal() != WordThemeDefaults.TableStyleId) return;
        WordParagraphAlignment alignment = _document.EffectiveCreationTheme.TableStyle.NumberAlignment switch {
            OfficeAlignment.Right => WordParagraphAlignment.Right,
            OfficeAlignment.Center => WordParagraphAlignment.Center,
            OfficeAlignment.Start => WordParagraphAlignment.Start,
            OfficeAlignment.End => WordParagraphAlignment.End,
            _ => WordParagraphAlignment.Left
        };
        bool numeric = WordNumericText.IsNumber(Text);
        if (numeric && IsUnaligned(paragraph) && paragraph.ModelChildren("r").Count() == 1) ParagraphAlignment = alignment;
        ApplyDefaultNumericHeaderAlignment(table, cell, numeric, alignment);
    }

    /// <summary>Infers plain numeric columns while retaining authored header alignment, styles and rich content.</summary>
    private void ApplyDefaultNumericHeaderAlignment(OfficeXmlNode table, OfficeXmlNode sourceCell, bool numeric,
        WordParagraphAlignment alignment) {
        OfficeXmlNode firstRow = WordTableXml.Rows(table).FirstOrDefault();
        if (firstRow.IsNone || !numeric && sourceCell.Parent != firstRow) return;
        if (!WordTable.HasFirstRowFormatting(table) && !WordTableRow.ReadOnOff(firstRow.WChild("trPr").WChild("tblHeader"))) return;
        if (!WordTableCellSpanResolver.TryGetLogicalColumn(sourceCell, out int column)) return;
        OfficeXmlNode header = FindCell(firstRow, column);
        if (header.IsNone || WordTableCellSpanResolver.GetColumnSpan(header) != 1 || header.ModelChildren("tbl").Any()) return;
        OfficeXmlNode[] paragraphs = header.ModelChildren("p").ToArray();
        if (paragraphs.Length != 1) return;
        OfficeXmlNode paragraph = paragraphs[0];
        OfficeXmlNode run = paragraph.ModelChildren("r").FirstOrDefault();
        if (run.IsNone || !IsUnaligned(paragraph) || paragraph.ModelChildren("r").Count() != 1 ||
            paragraph.Elements().Any(element => !element.Is(W, "r") && !element.Is(W, "pPr"))) return;

        bool sawNumber = false;
        foreach (OfficeXmlNode row in WordTableXml.Rows(table).Skip(1)) {
            OfficeXmlNode value = FindCell(row, column);
            if (value.IsNone || WordTableCellSpanResolver.GetColumnSpan(value) != 1 || value.ModelChildren("tbl").Any() ||
                value.ModelChildren("p").Count() != 1) return;
            string text = value.InnerText;
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (!WordNumericText.IsNumber(text)) return;
            sawNumber = true;
        }
        if (sawNumber) Wrap(_document, paragraph, run).ParagraphAlignment = alignment;

        static OfficeXmlNode FindCell(OfficeXmlNode row, int column) => WordTableXml.Cells(row)
            .FirstOrDefault(candidate => WordTableCellSpanResolver.TryGetLogicalColumn(candidate, out int start) && start == column);
    }

    private static bool IsUnaligned(OfficeXmlNode paragraph) {
        OfficeXmlNode properties = paragraph.WChild("pPr");
        return properties.WChild("jc").IsNone && properties.WChild("pStyle").IsNone;
    }
}
