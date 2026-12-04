using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPackageView {
    // ---- Elements behind engine objects --------------------------------------------------------------------

    internal static OfficeXmlNode ElementOf(WordParagraph paragraph) => paragraph.ParagraphNode;

    internal static OfficeXmlNode ElementOf(WordTable table) => table.TableNode;

    internal static OfficeXmlNode ElementOf(WordTableRow row) => row.RowNode;

    internal static OfficeXmlNode ElementOf(WordTableCell cell) => cell.CellNode;
}
