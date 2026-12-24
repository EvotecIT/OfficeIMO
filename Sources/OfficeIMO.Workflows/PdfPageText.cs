using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Writes page numbers and watermarks on existing pages. Text always fits the page: it gets smaller, or the edit is refused.</summary>
internal static class PdfPageText {
    /// <summary>Smallest text written, in points.</summary>
    internal const double SmallestText = 6D;

    /// <summary>Distance of page numbers from the page edge, in points.</summary>
    private const double PageNumberMargin = 28D;

    /// <summary>Returns the size used, which is below the chosen one when the wording is long.</summary>
    internal static double AddPageNumbers(PdfDocument document, PdfPageNumberOptions options, OfficePageSelector? pages, CancellationToken cancellationToken = default) {
        options = options.Snapshot();
        PdfCreateOptions fonts = options.RenderingOptions ?? new PdfCreateOptions();
        int pageCount = document.Inspect().PageCount;
        string total = (options.StartNumber + pageCount - 1).ToString(CultureInfo.InvariantCulture);
        string Number(string number) => options.Text.Replace("{total}", total).Replace("{n}", number);
        // Every page gets the size that fits the longest wording, so numbers on equally wide pages look the same.
        double perPoint = LineWidthPerPoint(Number(total), null, fonts);
        double smallest = options.FontSize;
        document.Stamp.Content((canvas, page) => {
            double width = page.Width.ToPoints(), height = page.Height.ToPoints();
            double margin = Math.Min(PageNumberMargin, Math.Min(width, height) / 10D);
            double size = Math.Min(options.FontSize, (width - 2D * margin) * 0.98D / perPoint);
            if (size < SmallestText) throw new ArgumentException("The wording of the page numbers is too long to fit on one line of the page. Use a shorter one.");
            smallest = Math.Min(smallest, size);
            double lineHeight = size * 1.6D;
            canvas.Text(Number((options.StartNumber + page.PageNumber - 1).ToString(CultureInfo.InvariantCulture)),
                OfficeLength.Points(margin), OfficeLength.Points(options.AtTop ? margin : height - margin - lineHeight),
                OfficeLength.Points(width - 2D * margin), OfficeLength.Points(lineHeight),
                fontSize: OfficeLength.Points(size), alignment: options.Alignment);
        }, new PdfCanvasStampOptions { TargetPages = pages, RenderingOptions = fonts }, cancellationToken);
        return smallest;
    }

    internal static void AddWatermark(PdfDocument document, PdfTextWatermarkOptions options, OfficePageSelector? pages, CancellationToken cancellationToken = default) {
        options = options.Snapshot();
        PdfCreateOptions fonts = options.RenderingOptions ?? new PdfCreateOptions();
        var watermark = new PdfWatermarkOptions {
            Text = options.Text, TargetPages = pages, Opacity = options.Opacity, BehindContent = options.BehindContent,
            Rotation = options.Diagonal ? -45D : 0D, Color = options.Color, RenderingOptions = fonts
        };
        // One line as wide as the chosen share of the page, but never so tall that a short word fills it.
        (double pageWidth, double pageHeight) = SmallestPage(document, pages);
        double width = pageWidth * options.PageShare, height = pageHeight * options.PageShare;
        double perPoint = LineWidthPerPoint(options.Text, watermark.Font, fonts);
        double size = height * 0.25D;
        if (options.Diagonal) {
            double diagonal = LongestDiagonal(pageWidth, pageHeight);
            width = Math.Min(width, diagonal);
            size = Math.Min(size, diagonal / (perPoint + 1D));
        }
        size = Math.Min(size, width * 0.96D / perPoint);
        if (size < SmallestText) throw new ArgumentException("The words are too long for a watermark of this size. Choose a larger size or fewer words.");
        watermark.FontSize = OfficeLength.Points(size);
        watermark.Width = OfficeLength.Points(width);
        watermark.Height = OfficeLength.Points(size * 1.5D);
        document.Stamp.Watermark(watermark, cancellationToken);
    }

    /// <summary>Displayed size of the smallest chosen page. One watermark serves all of them, so it has to fit that one.</summary>
    internal static (double Width, double Height) SmallestPage(PdfDocument document, OfficePageSelector? pages) {
        PdfDocumentInfo info = document.Inspect();
        IEnumerable<PdfPageInfo> targets = pages is null ? info.Pages : pages.Resolve(info.PageCount).Distinct().Select(number => info.Pages[number - 1]);
        PdfPageInteractionMap[] sizes = targets.GroupBy(static page => (page.Width, page.Height, page.RotationDegrees))
            .Select(group => document.GetEditingInteractions(group.First().PageNumber)).ToArray();
        return (sizes.Min(static page => page.Width), sizes.Min(static page => page.Height));
    }

    /// <summary>Largest width plus height of a box that stays on the page when it is turned by 45 degrees, where it takes up (width + height) / √2 both ways.</summary>
    internal static double LongestDiagonal(double pageWidth, double pageHeight) => 0.95D * Math.Min(pageWidth, pageHeight) * Math.Sqrt(2D);

    /// <summary>Width of the text on one line for each point of its size.</summary>
    private static double LineWidthPerPoint(string text, PdfStandardFont? font, PdfCreateOptions fonts) {
        const double probe = 20D;
        var style = new PdfCanvasTextBoxStyle { Font = font, FontSize = OfficeLength.Points(probe) };
        double width = style.MeasureLine(new PdfTextRun(text, standardFont: font, fontSize: OfficeLength.Points(probe)), fonts)?.Advance ?? probe * text.Length * 0.6D;
        return Math.Max(width, 1D) / probe;
    }
}
