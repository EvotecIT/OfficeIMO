using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    /// <summary>Applies theme alignment to plain numeric values and their otherwise unaligned header labels.</summary>
    private void ApplyDefaultTableNumberAlignment() {
        OfficeXmlNode paragraph = SdkParagraphNode;
        OfficeXmlNode cell = paragraph.Parent;
        if (!cell.IsModel("tc") || cell.ModelChildren("p").Count() != 1 || cell.ModelChildren("tbl").Any()) return;
        OfficeXmlNode table = cell.Ancestor(W, "tbl");
        if (table.ModelChild("tblPr").ModelChild("tblStyle").Attribute(W, "val") != "OfficeIMOModern") return;
        WordParagraphAlignment alignment = _document.EffectiveCreationTheme.TableStyle.NumberAlignment switch {
            OfficeAlignment.Right => WordParagraphAlignment.Right,
            OfficeAlignment.Center => WordParagraphAlignment.Center,
            OfficeAlignment.Start => WordParagraphAlignment.Start,
            OfficeAlignment.End => WordParagraphAlignment.End,
            _ => WordParagraphAlignment.Left
        };
        bool numeric = WordNumericText.IsNumber(Text);
        OfficeXmlNode properties = paragraph.ModelChild("pPr");
        if (numeric && properties.ModelChild("jc").IsNone && properties.ModelChild("pStyle").IsNone && paragraph.ModelChildren("r").Count() == 1)
            ParagraphAlignment = alignment;
        ApplyDefaultNumericHeaderAlignment(table, cell, numeric, alignment);
    }

    /// <summary>Infers plain numeric columns while retaining authored header alignment, styles and rich content.</summary>
    private void ApplyDefaultNumericHeaderAlignment(OfficeXmlNode table, OfficeXmlNode sourceCell, bool numeric,
        WordParagraphAlignment alignment) {
        OfficeXmlNode firstRow = WordTableXml.Rows(table).FirstOrDefault(static node => node.IsModelElement());
        if (firstRow.IsNone || !numeric && sourceCell.Parent != firstRow) return;
        OfficeXmlNode repeat = firstRow.ModelChild("trPr").ModelChild("tblHeader");
        if (!WordTable.HasFirstRowFormatting(table) && (repeat.IsNone || !WordTableRow.ReadOnOff(repeat))) return;
        if (!WordTableCellSpanResolver.TryGetLogicalColumn(sourceCell, out int column)) return;
        OfficeXmlNode header = FindCell(firstRow, column);
        if (header.IsNone || WordTableCellSpanResolver.GetColumnSpan(header) != 1 || header.ModelChildren("tbl").Any()) return;
        OfficeXmlNode[] headerParagraphs = header.ModelChildren("p").ToArray();
        if (headerParagraphs.Length != 1) return;
        OfficeXmlNode paragraph = headerParagraphs[0];
        OfficeXmlNode properties = paragraph.ModelChild("pPr");
        if (!properties.ModelChild("jc").IsNone || !properties.ModelChild("pStyle").IsNone ||
            paragraph.ModelChildren("r").Count() != 1 || paragraph.Elements().Any(element => !element.IsModel("r") && !element.IsModel("pPr"))) return;
        bool sawNumber = false;
        foreach (OfficeXmlNode row in WordTableXml.Rows(table).SkipWhile(row => row != firstRow).Skip(1)) {
            if (!row.IsModelElement()) continue;
            OfficeXmlNode value = FindCell(row, column);
            if (value.IsNone || WordTableCellSpanResolver.GetColumnSpan(value) != 1 || value.ModelChildren("tbl").Any() ||
                value.ModelChildren("p").Count() != 1) return;
            string text = value.InnerText;
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (!WordNumericText.IsNumber(text)) return;
            sawNumber = true;
        }
        if (sawNumber) Wrap(_document, paragraph).ParagraphAlignment = alignment;

        static OfficeXmlNode FindCell(OfficeXmlNode row, int column) => WordTableXml.Cells(row)
            .FirstOrDefault(candidate => candidate.IsModelElement() &&
                WordTableCellSpanResolver.TryGetLogicalColumn(candidate, out int start) && start == column);
    }
}
