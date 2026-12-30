using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>Finds the values typed or chosen in form fields that a reader of the page sees next to its text.</summary>
internal static class PdfLogicalFormText {
    /// <summary>
    /// Returns the visible value of each widget of the page, or null for one that adds no text: an empty field, a
    /// button, a password, a hidden widget, a further widget of the same field, and a value the page content already shows.
    /// </summary>
    internal static string?[] GetVisibleValues(PdfLogicalPage page) {
        var values = new string?[page.FormWidgets.Count];
        var fields = new HashSet<PdfFormField>();
        for (int index = 0; index < values.Length; index++) {
            PdfLogicalFormWidget widget = page.FormWidgets[index];
            if (widget.IsHidden || widget.IsInvisible || widget.IsNoView || GetDisplayValue(widget.Field) is not string value) continue;
            if (!fields.Add(widget.Field) || IsShownByPageContent(page, widget, value)) continue;
            values[index] = value;
        }
        return values;
    }

    /// <summary>Finds the text line that a widget with a value continues: the nearest one that starts to its left on the same line.</summary>
    internal static PdfLogicalTextBlock? FindLabel(PdfLogicalPage page, PdfLogicalFormWidget widget) {
        double left = Math.Min(widget.X1, widget.X2);
        double bottom = Math.Min(widget.Y1, widget.Y2), top = Math.Max(widget.Y1, widget.Y2);
        PdfLogicalTextBlock? label = null;
        foreach (PdfLogicalTextBlock block in page.TextBlocks) {
            if (block.IsTableContent || string.IsNullOrWhiteSpace(block.Text)
                || block.BaselineY < bottom || block.BaselineY > top || block.XStart >= left) continue;
            if (label is null || block.XStart > label.XStart) label = block;
        }
        return label;
    }

    private static string? GetDisplayValue(PdfFormField field) {
        if (field.IsPassword) return null;
        string? value = field.Kind switch {
            PdfFormFieldKind.Text => field.Value,
            PdfFormFieldKind.Choice when field.HasSelectedOptions =>
                string.Join(", ", field.SelectedOptions.Select(static option => option.DisplayText)),
            PdfFormFieldKind.Choice => field.HasValues ? string.Join(", ", field.Values) : field.Value,
            _ => null
        };
        return string.IsNullOrWhiteSpace(value) ? null : value!.Trim();
    }

    private static bool IsShownByPageContent(PdfLogicalPage page, PdfLogicalFormWidget widget, string value) {
        const double tolerance = 2D;
        double left = Math.Min(widget.X1, widget.X2), right = Math.Max(widget.X1, widget.X2);
        double bottom = Math.Min(widget.Y1, widget.Y2) - tolerance, top = Math.Max(widget.Y1, widget.Y2) + tolerance;
        StringBuilder? shown = null;
        foreach (PdfLogicalTextBlock block in page.TextBlocks) {
            foreach (PdfTextSpan span in block.Spans) {
                if (span.Text.Length == 0 || span.RotationDegrees == 0D && (span.Y < bottom || span.Y > top)) continue;
                double angle = span.RotationDegrees * Math.PI / 180D, along = Math.Cos(angle), across = Math.Sin(angle);
                bool measured = PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries);
                for (int index = 0; index < span.Text.Length; index++) {
                    if (char.IsWhiteSpace(span.Text[index])) continue;
                    double center = measured
                        ? (boundaries[index] + boundaries[index + 1]) / 2D
                        : span.Advance * (index + 0.5D) / span.Text.Length;
                    double x = span.X + along * center, y = span.Y + across * center;
                    if (x > left && x < right && y >= bottom && y <= top) (shown ??= new StringBuilder()).Append(span.Text[index]);
                }
            }
        }
        if (shown is null) return false;
        var expected = new StringBuilder();
        AppendWithoutWhitespace(expected, value);
        return shown.ToString().Contains(expected.ToString());
    }

    private static void AppendWithoutWhitespace(StringBuilder builder, string text) {
        foreach (char character in text) {
            if (!char.IsWhiteSpace(character)) builder.Append(character);
        }
    }
}
