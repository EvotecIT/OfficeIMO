namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private void ApplyTableCellPadding(WordTableCell cell, AngleSharp.Dom.IElement element) {
            string? style = element.GetAttribute("style");
            if (string.IsNullOrWhiteSpace(style) || style!.IndexOf("padding", StringComparison.OrdinalIgnoreCase) < 0) return;
            CssStyleMapper.CssProperties parsed = ParseElementBoxStyles(element);
            // A side that matches the margin the cell gets from its table anyway needs no margin of its own,
            // so a Word table exported to HTML and read back does not gain a tcMar in every cell.
            if (Margin(parsed.PaddingTop, "top") is { } top) cell.PaddingTop = top;
            if (Margin(parsed.PaddingRight, "right") is { } right) cell.PaddingRight = right;
            if (Margin(parsed.PaddingBottom, "bottom") is { } bottom) cell.PaddingBottom = bottom;
            if (Margin(parsed.PaddingLeft, "left") is { } left) cell.PaddingLeft = left;

            global::OfficeIMO.OfficeLength? Margin(int? padding, string side) {
                if (!padding.HasValue) return null;
                short twips = NormalizeTableCellPadding(padding.Value, side);
                if (twips == WordConverterNodes.ResolveTableCellMarginTwips(cell, cell.ParentTable, side)) return null;
                return global::OfficeIMO.OfficeLength.Points(twips / 20D);
            }
        }

        private short NormalizeTableCellPadding(int twips, string side) {
            if (twips > short.MaxValue) {
                AddUnsupportedCssDiagnostic("unsupported-css-value", "Table cell padding exceeded the native margin limit and was bounded.",
                    "td:padding-" + side, "maximum-twips=" + short.MaxValue);
            }
            return (short)Math.Max(0, Math.Min(short.MaxValue, twips));
        }
    }
}
