using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Footer builder. Forwards to the footer slots of <see cref="PdfPageSetup"/>.</summary>
public sealed partial class PdfFooterBuilder {
    private readonly PdfCreateOptions _opts;
    private readonly PdfDocument _doc;
    internal PdfFooterBuilder(PdfDocument doc, PdfCreateOptions opts) { _doc = doc; _opts = opts; }
    private PdfHeaderFooter Running => _opts.PageSetup.Footer;
    private PdfHeaderFooter FirstPage => _opts.PageSetup.FirstPageFooter;
    private PdfHeaderFooter EvenPages => _opts.PageSetup.EvenPageFooter;

    /// <summary>The widest text set so far in one zone, on any page. Page numbers count with five digits.</summary>
    internal double MeasureTextWidth(OfficeAlignment alignment) => PdfWriter.MeasureWidestHeaderFooterText(_opts, alignment, isHeader: false);

    /// <summary>Sets <see cref="PdfHeaderFooter.Alignment"/> of the footer text.</summary>
    public PdfFooterBuilder Alignment(OfficeAlignment alignment) { Running.Alignment = alignment; return this; }
    /// <summary>Sets <see cref="PdfHeaderFooter.Color"/> of the footer text.</summary>
    public PdfFooterBuilder Color(global::OfficeIMO.OfficeColor color) { Running.Color = color; return this; }
    /// <summary>Sets <see cref="PdfHeaderFooter.StandardFont"/> and clears <see cref="PdfHeaderFooter.FontFamily"/>.</summary>
    public PdfFooterBuilder StandardFont(PdfStandardFont font) { Running.StandardFont = font; Running.FontFamily = null; return this; }
    /// <summary>Sets <see cref="PdfHeaderFooter.FontFamily"/> to a registered named font family.</summary>
    public PdfFooterBuilder FontFamily(string familyName) { Running.FontFamily = familyName; return this; }
    /// <summary>Sets <see cref="PdfHeaderFooter.FontSize"/>.</summary>
    public PdfFooterBuilder FontSize(global::OfficeIMO.OfficeLength size) { Guard.Positive(size.ToPoints(), nameof(size)); Running.FontSize = size; return this; }
    /// <summary>Sets <see cref="PdfHeaderFooter.Offset"/>, the baseline distance below the bottom margin.</summary>
    public PdfFooterBuilder Offset(global::OfficeIMO.OfficeLength offset) { Guard.NonNegative(offset.ToPoints(), nameof(offset)); Running.Offset = offset; return this; }
    /// <summary>Renders the current page number in the footer, followed by the total page count when <paramref name="includeTotal"/> is true.</summary>
    public PdfFooterBuilder PageNumber(bool includeTotal = false) => Text(includeTotal ? "{page}/{pages}" : "{page}");
    /// <summary>Renders left, center, and right footer zones on one line. Supports {page} and {pages}.</summary>
    public PdfFooterBuilder Zones(string? left, string? center, string? right) { Running.SetZones(left, center, right); return this; }
    /// <summary>Renders independently styled left, center, and right footer zones on one line.</summary>
    public PdfFooterBuilder StyledZones(System.Action<PdfFooterTextBuilder>? left, System.Action<PdfFooterTextBuilder>? center, System.Action<PdfFooterTextBuilder>? right) {
        Running.SetStyledZones(BuildSegments(left), BuildSegments(center), BuildSegments(right));
        return this;
    }
    /// <summary>Renders page-1-only left, center, and right footer zones. Supports {page} and {pages}.</summary>
    public PdfFooterBuilder FirstPageZones(string? left, string? center, string? right) { FirstPage.SetZones(left, center, right); return this; }
    /// <summary>Renders independently styled page-1-only footer zones.</summary>
    public PdfFooterBuilder FirstPageStyledZones(System.Action<PdfFooterTextBuilder>? left, System.Action<PdfFooterTextBuilder>? center, System.Action<PdfFooterTextBuilder>? right) {
        FirstPage.SetStyledZones(BuildSegments(left), BuildSegments(center), BuildSegments(right));
        return this;
    }
    /// <summary>Renders even-page-only left, center, and right footer zones. Supports {page} and {pages}.</summary>
    public PdfFooterBuilder EvenPagesZones(string? left, string? center, string? right) { EvenPages.SetZones(left, center, right); return this; }
    /// <summary>Renders independently styled even-page-only footer zones.</summary>
    public PdfFooterBuilder EvenPagesStyledZones(System.Action<PdfFooterTextBuilder>? left, System.Action<PdfFooterTextBuilder>? center, System.Action<PdfFooterTextBuilder>? right) {
        EvenPages.SetStyledZones(BuildSegments(left), BuildSegments(center), BuildSegments(right));
        return this;
    }

    private static System.Collections.Generic.List<PdfFooterSegment>? BuildSegments(System.Action<PdfFooterTextBuilder>? build) {
        if (build == null) return null;
        var segments = new System.Collections.Generic.List<PdfFooterSegment>();
        build(new PdfFooterTextBuilder(segments));
        return segments;
    }

    /// <summary>Adds an image to the running footer.</summary>
    public PdfFooterBuilder Image(PdfHeaderFooterImage image) { Running.AddImage(image); return this; }
    /// <summary>Adds an image with its reusable style to the page-1-only footer.</summary>
    public PdfFooterBuilder FirstPageImage(PdfHeaderFooterImage image) { FirstPage.AddImage(image); return this; }
    /// <summary>Adds an image with its reusable style to the even-page-only footer.</summary>
    public PdfFooterBuilder EvenPagesImage(PdfHeaderFooterImage image) { EvenPages.AddImage(image); return this; }

    /// <summary>Adds an image to the running footer. See <see cref="PdfHeaderFooterImage"/>.</summary>
    public PdfFooterBuilder Image(byte[] bytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle? style = null) =>
        Image(new PdfHeaderFooterImage(bytes, width, height, style));
    /// <summary>Adds an image to the page-1-only footer.</summary>
    public PdfFooterBuilder FirstPageImage(byte[] bytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle? style = null) =>
        FirstPageImage(new PdfHeaderFooterImage(bytes, width, height, style));
    /// <summary>Adds an image to the even-page-only footer.</summary>
    public PdfFooterBuilder EvenPagesImage(byte[] bytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle? style = null) =>
        EvenPagesImage(new PdfHeaderFooterImage(bytes, width, height, style));

    /// <summary>Adds a shape to the running footer.</summary>
    public PdfFooterBuilder Shape(OfficeShape shape, OfficeAlignment alignment = OfficeAlignment.Start) { Running.AddShape(new PdfHeaderFooterShape(shape, alignment)); return this; }
    /// <summary>Adds a shape to the page-1-only footer.</summary>
    public PdfFooterBuilder FirstPageShape(OfficeShape shape, OfficeAlignment alignment = OfficeAlignment.Start) { FirstPage.AddShape(new PdfHeaderFooterShape(shape, alignment)); return this; }
    /// <summary>Adds a shape to the even-page-only footer.</summary>
    public PdfFooterBuilder EvenPagesShape(OfficeShape shape, OfficeAlignment alignment = OfficeAlignment.Start) { EvenPages.AddShape(new PdfHeaderFooterShape(shape, alignment)); return this; }

    /// <summary>Renders a literal footer text format. Supports {page} and {pages}.</summary>
    public PdfFooterBuilder Text(string format) { Running.SetText(format); return this; }
    /// <summary>Builds a custom footer from text and page tokens.</summary>
    /// <param name="build">Delegate to compose footer segments.</param>
    public PdfFooterBuilder Text(System.Action<PdfFooterTextBuilder> build) { Guard.NotNull(build, nameof(build)); Running.SetText(BuildSegments(build)!); return this; }
    /// <summary>Renders a page-1-only footer text format. Supports {page} and {pages}.</summary>
    public PdfFooterBuilder FirstPageText(string format) { FirstPage.SetText(format); return this; }
    /// <summary>Builds a page-1-only footer from text and page tokens.</summary>
    /// <param name="build">Delegate to compose first-page footer segments.</param>
    public PdfFooterBuilder FirstPageText(System.Action<PdfFooterTextBuilder> build) { Guard.NotNull(build, nameof(build)); FirstPage.SetText(BuildSegments(build)!); return this; }
    /// <summary>Renders an even-page-only footer text format. Supports {page} and {pages}.</summary>
    public PdfFooterBuilder EvenPagesText(string format) { EvenPages.SetText(format); return this; }
    /// <summary>Builds an even-page-only footer from text and page tokens.</summary>
    /// <param name="build">Delegate to compose even-page footer segments.</param>
    public PdfFooterBuilder EvenPagesText(System.Action<PdfFooterTextBuilder> build) { Guard.NotNull(build, nameof(build)); EvenPages.SetText(BuildSegments(build)!); return this; }
}
