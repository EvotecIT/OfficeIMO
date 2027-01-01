using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // The fill that the caller's table style paints behind the cell being built, whether that style colors the cell's text itself, and the cell painted.
        [ThreadStatic] private static (global::OfficeIMO.OfficeColor Fill, bool ColorsText, OfficeXmlNode Cell)? _nativeConfiguredCellFill;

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
            global::OfficeIMO.OfficeColor? fill = _nativeConfiguredCellFill?.Fill;
            OfficeXmlNode filled = _nativeConfiguredCellFill?.Cell ?? default;
            if (usesConfiguredStyle && style.CellFills?.TryGetValue((rowIndex, columnIndex), out global::OfficeIMO.OfficeColor own) == true) {
                fill = own.IsThemeRole ? own.Resolve(theme ?? global::OfficeIMO.OfficeTheme.Default) : own;
                filled = cell.Node();
            }
            if (fill is { } painted) {
                global::OfficeIMO.OfficeColor? text = rowIndex < style.HeaderRowCount ? style.HeaderTextColor
                    : rowIndex >= rowCount - style.FooterRowCount ? style.FooterTextColor : style.TextColor;
                _nativeConfiguredCellFill = (painted, text.HasValue, filled);
            }
            return scope;
        }

        /// <summary>Whether a text box with a fill stands between the text and the cell, and so hides the fill of the cell.</summary>
        private static bool IsInNativeFilledBoxOfCell(OfficeXmlNode text, OfficeXmlNode cell) {
            foreach (OfficeXmlNode ancestor in text.Ancestors()) {
                if (ancestor.Equals(cell)) return false;
                if (ancestor.Is(WordXml.Wps, "wsp") && HasNativeVisibleBoxFill(ancestor)) return true;
            }
            return false;
        }

        // The shape's own fill comes before the one of its style, also when it is transparent.
        private static bool HasNativeVisibleBoxFill(OfficeXmlNode shape) {
            OfficeXmlNode properties = shape.Child(WordXml.Wps, "spPr");
            var colors = GetNativeDrawingThemeColors(shape);
            if (properties.Child(WordXml.A, "noFill").Exists) return false;
            if (properties.Child(WordXml.A, "gradFill").Exists)
                return !TryGetNativeDrawingGradientFill(properties, out OfficeLinearGradient? gradient, colors) || gradient!.Stops.Any(stop => stop.Color.A > 0);
            if (properties.Child(WordXml.A, "solidFill").Exists)
                return !TryGetNativeDrawingSolidFillColor(properties, out global::OfficeIMO.OfficeColor own, colors) || own.A > 0;
            return properties.Elements().Any(child => child.LocalName is "pattFill" or "blipFill") ||
                shape.Child(WordXml.Wps, "style").Child(WordXml.A, "fillRef").Attribute("idx") is { } index && index != "0";
        }

        private readonly struct NativeConfiguredCellFillScope : IDisposable {
            private readonly (global::OfficeIMO.OfficeColor Fill, bool ColorsText, OfficeXmlNode Cell)? _previous;

            internal NativeConfiguredCellFillScope((global::OfficeIMO.OfficeColor Fill, bool ColorsText, OfficeXmlNode Cell)? previous) => _previous = previous;

            public void Dispose() => _nativeConfiguredCellFill = _previous;
        }
    }
}
