using System.Globalization;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentStamper {
    /// <summary>
    /// Writes page numbers near the top or bottom edge of existing pages. Every page gets the size that fits the longest
    /// wording, so numbers on equally wide pages look the same.
    /// </summary>
    /// <exception cref="ArgumentException">The wording has no <c>{n}</c>, or doesn't fit on one line of a page at 6 points.</exception>
    public void PageNumbers(PdfPageNumberOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
        WritePageNumbers(options, cancellationToken);

    /// <summary>Writes page numbers and returns the smallest text size used, in points.</summary>
    internal double WritePageNumbers(PdfPageNumberOptions? options, System.Threading.CancellationToken cancellationToken) {
        const double edge = 28D, lineHeight = 1.6D;
        PdfPageNumberOptions numbers = options?.Clone() ?? new PdfPageNumberOptions();
        numbers.Validate();
        PdfCreateOptions rendering = numbers.RenderingOptions ?? new PdfCreateOptions();
        // Page geometry stays readable in a document that allows changes and denies copying.
        int pageCount = _document.GetPageLayouts(null, cancellationToken).Count;
        string Format(long number) => number.ToString(CultureInfo.InvariantCulture);
        string total = Format((long)numbers.StartNumber + pageCount - 1);
        string Wording(string number) => numbers.Text.Replace("{total}", total).Replace("{n}", number);
        double perPoint = LineWidthPerPoint(Wording(total), rendering), chosen = numbers.FontSize.ToPoints(), smallest = chosen;
        Content((canvas, page) => {
            double width = page.Width.ToPoints(), height = page.Height.ToPoints();
            double margin = Math.Min(edge, Math.Min(width, height) / 10D);
            double size = Math.Min(chosen, Math.Min((width - 2D * margin) * 0.98D / perPoint, (height - 2D * margin) / lineHeight));
            if (size < PdfPageNumberOptions.SmallestText) throw new ArgumentException("The wording of the page numbers is too long to fit on one line of the page. Use a shorter one.");
            smallest = Math.Min(smallest, size);
            double line = size * lineHeight;
            canvas.Text(Wording(Format((long)numbers.StartNumber + page.PageNumber - 1)),
                OfficeLength.Points(margin), OfficeLength.Points(numbers.AtTop ? margin : height - margin - line),
                OfficeLength.Points(width - 2D * margin), OfficeLength.Points(line),
                fontSize: OfficeLength.Points(size), alignment: numbers.Alignment);
        }, new PdfCanvasStampOptions { TargetPages = numbers.TargetPages, RenderingOptions = rendering }, cancellationToken);
        return smallest;
    }

    /// <summary>Width of the text on one line for each point of its size.</summary>
    private static double LineWidthPerPoint(string text, PdfCreateOptions rendering) {
        const double probe = 20D;
        var style = new PdfCanvasTextBoxStyle { FontSize = OfficeLength.Points(probe) };
        double width = style.MeasureLine(new PdfTextRun(text, fontSize: OfficeLength.Points(probe)), rendering)?.Advance ?? probe * text.Length * 0.6D;
        return Math.Max(width, 1D) / probe;
    }
}
