using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Changes stored text casing in a cell while preserving cell or rich-run formatting.
        /// Formulas and non-text values are left unchanged.
        /// </summary>
        /// <returns><see langword="true"/> when text was transformed; otherwise <see langword="false"/>.</returns>
        internal bool TransformCellTextCase(int row, int column, OfficeIMO.Drawing.OfficeTextCase textCase, CultureInfo? culture = null) {
            if (!TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? snapshot) ||
                snapshot == null ||
                snapshot.Kind != ExcelCellValueKind.Text) {
                return false;
            }

            bool transformedRichText = false;
            WriteLockConditional(() => {
                EnsureDynamicArrayCellWritable(row, column);
                transformedRichText = TransformRichTextCaseCore(row, column, textCase, culture);
            });
            if (transformedRichText) {
                return true;
            }

            CellValue(row, column, OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(snapshot.Text, textCase, culture));
            return true;
        }

        private bool TransformRichTextCaseCore(
            int row,
            int column,
            OfficeIMO.Drawing.OfficeTextCase textCase,
            CultureInfo? culture) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode cell = TryGetExistingCell(row, column)?.Markup ?? default;
            OfficeXmlNode source = ResolveRichTextOwner(cell);
            if (source.IsNone || !source.Child(spreadsheet, "r").Exists) return false;
            OfficeXmlNode[] sourceTextNodes = EnumerateRichTextNodes(source).ToArray();
            if (sourceTextNodes.Length == 0) return false;

            string[] original = sourceTextNodes.Select(text => Utilities.ExcelSanitizer.DecodeXString(text.InnerText)).ToArray();
            IReadOnlyList<string> transformed = OfficeIMO.Drawing.OfficeTextCaseTransformer.ApplySegments(original, textCase, culture);
            if (original.SequenceEqual(transformed, StringComparer.Ordinal)) return true;

            OfficeXmlNode inline;
            if (source.Is(spreadsheet, "is")) {
                inline = TryGetTableHeader(row, column, out _, out _) ? source.Clone() : source;
            } else {
                inline = cell.CreateElement(spreadsheet, "is");
                foreach (OfficeXmlNode child in source.Children()) inline.Append(child.Clone());
            }

            OfficeXmlNode[] targetTextNodes = EnumerateRichTextNodes(inline).ToArray();
            if (targetTextNodes.Length != transformed.Count) {
                throw new InvalidOperationException("The Excel rich-text text-node collection changed while its text case was being transformed.");
            }

            for (int index = 0; index < targetTextNodes.Length; index++) {
                targetTextNodes[index].SetInnerText(Utilities.ExcelSanitizer.EncodeXString(transformed[index]));
            }

            PrepareTableHeaderRichText(row, column, inline);
            cell.Child(spreadsheet, "f").Remove();
            cell.Child(spreadsheet, "v").Remove();
            cell.SetAttribute("t", "inlineStr");
            OfficeXmlNode previous = cell.Child(spreadsheet, "is");
            if (previous != inline) {
                OfficeXmlNode extension = cell.Child(spreadsheet, "extLst");
                cell.InsertBefore(inline, previous.Exists ? previous : extension);
                previous.Remove();
            }
            _excelDocument.MarkFormulaInputMutation();
            ClearHeaderCache();
            return true;
        }

        private static IEnumerable<OfficeXmlNode> EnumerateRichTextNodes(OfficeXmlNode owner) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode child in owner.Children()) {
                if (child.Is(spreadsheet, "t")) {
                    yield return child;
                } else if (child.Is(spreadsheet, "r")) {
                    OfficeXmlNode text = child.Child(spreadsheet, "t");
                    if (text.Exists) yield return text;
                }
            }
        }

        private OfficeXmlNode ResolveRichTextOwner(OfficeXmlNode cell) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode inline = cell.Child(spreadsheet, "is");
            if (inline.Exists) return inline;
            if (cell.Attribute("t") != "s" ||
                !int.TryParse(cell.Child(spreadsheet, "v").InnerText, NumberStyles.None, CultureInfo.InvariantCulture, out int index) ||
                index < 0) return default;

            foreach ((_, ExcelPartRef part) in ExcelPartRef.Workbook(_excelDocument).Parts) {
                if (part.NormalizedRelationshipType != OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "sharedStrings") continue;
                foreach (OfficeXmlNode item in part.Root.Children(spreadsheet, "si")) {
                    if (index-- == 0) return item;
                }
                break;
            }
            return default;
        }
    }
}
