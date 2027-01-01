using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // The fill that the caller's table style paints behind the cell being built, and whether that style colors the cell's text itself.
        [ThreadStatic] private static (global::OfficeIMO.OfficeColor Fill, bool ColorsText)? _nativeConfiguredCellFill;

        /// <summary>
        /// Marks the configured fill painted behind a cell's content until the scope is disposed. Shading in the document replaces it.
        /// A nested cell without a fill shows the one of the cell around it, while its text color comes from its own table.
        /// </summary>
        private static NativeConfiguredCellFillScope EnterNativeConfiguredCellFill(WordTableCell cell, PdfCore.PdfTableStyle style,
            bool usesConfiguredStyle, int rowIndex, int rowCount, int columnIndex, global::OfficeIMO.OfficeTheme? theme) {
            var scope = new NativeConfiguredCellFillScope(_nativeConfiguredCellFill);
            if (WordConverterNodes.ResolveTableCellShading(cell).Exists) {
                _nativeConfiguredCellFill = null;
                return scope;
            }
            if (IsInNativeFilledBoxOfCell(cell.Node())) _nativeConfiguredCellFill = null;
            global::OfficeIMO.OfficeColor? fill = _nativeConfiguredCellFill?.Fill;
            if (usesConfiguredStyle && style.CellFills?.TryGetValue((rowIndex, columnIndex), out global::OfficeIMO.OfficeColor own) == true)
                fill = own.IsThemeRole ? own.Resolve(theme ?? global::OfficeIMO.OfficeTheme.Default) : own;
            if (fill is { } painted) {
                global::OfficeIMO.OfficeColor? text = rowIndex < style.HeaderRowCount ? style.HeaderTextColor
                    : rowIndex >= rowCount - style.FooterRowCount ? style.FooterTextColor : style.TextColor;
                _nativeConfiguredCellFill = (painted, text.HasValue);
            }
            return scope;
        }

        /// <summary>Whether a text box with a fill stands between the cell and the cell around it, and so hides the fill of that one.</summary>
        private static bool IsInNativeFilledBoxOfCell(OfficeXmlNode cell) {
            OfficeXmlNode content = cell.Ancestor(WordXml.W, "txbxContent");
            if (content.IsNone || cell.Ancestor(WordXml.W, "tc").Ancestor(WordXml.W, "txbxContent").Equals(content)) return false;
            foreach (OfficeXmlNode ancestor in content.Ancestors()) {
                if (ancestor.Is(WordXml.Wps, "wsp")) {
                    OfficeXmlNode properties = ancestor.Child(WordXml.Wps, "spPr");
                    if (properties.Elements().Any(child => child.LocalName is "solidFill" or "gradFill" or "pattFill" or "blipFill")) return true;
                    return !properties.Child(WordXml.A, "noFill").Exists &&
                        ancestor.Child(WordXml.Wps, "style").Child(WordXml.A, "fillRef").Attribute("idx") is { } index && index != "0";
                }
                // An older shape is white unless it says otherwise.
                if (ancestor.NamespaceId == WordXml.V && ancestor.LocalName != "textbox") return ancestor.Attribute("filled") is not ("f" or "false" or "0");
            }
            return false;
        }

        private readonly struct NativeConfiguredCellFillScope : IDisposable {
            private readonly (global::OfficeIMO.OfficeColor Fill, bool ColorsText)? _previous;

            internal NativeConfiguredCellFillScope((global::OfficeIMO.OfficeColor Fill, bool ColorsText)? previous) => _previous = previous;

            public void Dispose() => _nativeConfiguredCellFill = _previous;
        }
    }
}
