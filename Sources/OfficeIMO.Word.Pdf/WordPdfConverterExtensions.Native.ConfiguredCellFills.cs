using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // The fill that the caller's table style paints behind the cell being built, and whether that style colors the cell's text itself.
        [ThreadStatic] private static (global::OfficeIMO.OfficeColor Fill, bool ColorsText)? _nativeConfiguredCellFill;

        /// <summary>
        /// Marks the configured fill painted behind a cell's content until the scope is disposed. Shading in the document replaces it.
        /// A nested cell without a fill shows the one of the cell around it.
        /// </summary>
        private static NativeConfiguredCellFillScope EnterNativeConfiguredCellFill(WordTableCell cell, PdfCore.PdfTableStyle style,
            bool usesConfiguredStyle, int rowIndex, int rowCount, int columnIndex) {
            var scope = new NativeConfiguredCellFillScope(_nativeConfiguredCellFill);
            if (WordConverterNodes.ResolveTableCellShading(cell).Exists) {
                _nativeConfiguredCellFill = null;
            } else if (usesConfiguredStyle && style.CellFills?.TryGetValue((rowIndex, columnIndex), out global::OfficeIMO.OfficeColor fill) == true) {
                global::OfficeIMO.OfficeColor? text = rowIndex < style.HeaderRowCount ? style.HeaderTextColor
                    : rowIndex >= rowCount - style.FooterRowCount ? style.FooterTextColor : style.TextColor;
                _nativeConfiguredCellFill = (fill, text.HasValue);
            }
            return scope;
        }

        private readonly struct NativeConfiguredCellFillScope : IDisposable {
            private readonly (global::OfficeIMO.OfficeColor Fill, bool ColorsText)? _previous;

            internal NativeConfiguredCellFillScope((global::OfficeIMO.OfficeColor Fill, bool ColorsText)? previous) => _previous = previous;

            public void Dispose() => _nativeConfiguredCellFill = _previous;
        }
    }
}
