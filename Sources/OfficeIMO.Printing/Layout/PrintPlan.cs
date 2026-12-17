using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>One source page placed on a sheet.</summary>
public sealed class PrintPlacement {
    internal PrintPlacement(
        int pageNumber,
        double x,
        double y,
        double width,
        double height,
        double scale,
        bool clipped,
        double slotX,
        double slotY,
        double slotWidth,
        double slotHeight) {
        PageNumber = pageNumber;
        X = x;
        Y = y;
        Width = width;
        Height = height;
        Scale = scale;
        IsClipped = clipped;
        SlotX = slotX;
        SlotY = slotY;
        SlotWidth = slotWidth;
        SlotHeight = slotHeight;
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }
    /// <summary>Left position on paper in points.</summary>
    public double X { get; }
    /// <summary>Top position on paper in points.</summary>
    public double Y { get; }
    /// <summary>Placed source width in points.</summary>
    public double Width { get; }
    /// <summary>Placed source height in points.</summary>
    public double Height { get; }
    /// <summary>Applied source-to-paper scale.</summary>
    public double Scale { get; }
    /// <summary>Whether source content exceeds the slot boundary and is cropped.</summary>
    public bool IsClipped { get; }
    /// <summary>Left edge of the target sheet slot in points.</summary>
    public double SlotX { get; }
    /// <summary>Top edge of the target sheet slot in points.</summary>
    public double SlotY { get; }
    /// <summary>Width of the target sheet slot in points.</summary>
    public double SlotWidth { get; }
    /// <summary>Height of the target sheet slot in points.</summary>
    public double SlotHeight { get; }
}

/// <summary>One printed side of a sheet of paper.</summary>
public sealed class PrintSheet {
    internal PrintSheet(int sheetNumber, OfficePageSize paperSize, IReadOnlyList<PrintPlacement> placements) {
        SheetNumber = sheetNumber;
        PaperSize = paperSize;
        Placements = Array.AsReadOnly(placements.ToArray());
    }

    /// <summary>One-based sheet number.</summary>
    public int SheetNumber { get; }
    /// <summary>Resolved paper size.</summary>
    public OfficePageSize PaperSize { get; }
    /// <summary>Source pages on this sheet.</summary>
    public IReadOnlyList<PrintPlacement> Placements { get; }
}

/// <summary>The sheets a document prints on: which page goes where, at which size.</summary>
public sealed class PrintPlan {
    internal PrintPlan(int sourcePageCount, int[] selectedPages, PrintSheet[] sheets, PrintColorMode colorMode = PrintColorMode.Color) {
        SourcePageCount = sourcePageCount;
        SelectedPages = Array.AsReadOnly(selectedPages);
        Sheets = Array.AsReadOnly(sheets);
        ColorMode = colorMode;
    }

    /// <summary>Total source document pages.</summary>
    public int SourcePageCount { get; }
    /// <summary>Selected one-based source pages in print order.</summary>
    public IReadOnlyList<int> SelectedPages { get; }
    /// <summary>Printed sheets, one per paper side.</summary>
    public IReadOnlyList<PrintSheet> Sheets { get; }
    /// <summary>Color treatment of previewed and printed sheets.</summary>
    public PrintColorMode ColorMode { get; }

    /// <summary>Lays out a document's pages without contacting a printer.</summary>
    /// <param name="document">Open PDF document; it stays open.</param>
    /// <param name="layout">Paper, margins, page selection and scaling, or null for one page per A4 sheet. A null paper size means A4 here,
    /// because no printer is asked for its default.</param>
    /// <param name="cancellationToken">Cancels planning.</param>
    /// <exception cref="PdfPermissionDeniedException">The document was opened with its user password and does not permit printing.</exception>
    public static PrintPlan Create(PdfDocument document, PrintLayoutOptions? layout = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        PrintLayoutOptions options = (layout ?? new PrintLayoutOptions()).Snapshot();
        var geometry = new Geometry(options.PaperSize ?? OfficePageSizes.A4, options.Orientation, options.PagesPerSheet,
            (options.MarginLeft ?? options.Margin).ToPoints(), (options.MarginTop ?? options.Margin).ToPoints(),
            (options.MarginRight ?? options.Margin).ToPoints(), (options.MarginBottom ?? options.Margin).ToPoints(),
            options.ScaleMode, options.CustomScalePercent, options.Alignment);
        IReadOnlyList<PdfPageLayoutInfo> pageLayouts = document.GetPrintablePageLayouts(options: null, cancellationToken);
        int[] pages = (options.PageSelector is null ? Enumerable.Range(1, pageLayouts.Count) : options.PageSelector.Resolve(pageLayouts.Count))
            .Where(page => options.PageSubset == PrintPageSubset.All || page % 2 == (options.PageSubset == PrintPageSubset.Odd ? 1 : 0)).ToArray();
        if (pages.Length == 0) throw new ArgumentException("The page selection and odd/even filter contain no pages.", nameof(layout));

        var sheets = new List<PrintSheet>((pages.Length + geometry.PagesPerSheet - 1) / geometry.PagesPerSheet);
        for (int offset = 0; offset < pages.Length; offset += geometry.PagesPerSheet) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(geometry.PagesPerSheet, pages.Length - offset);
            OfficePageSize paper = ResolvePaper(geometry, pageLayouts, pages, offset, count);
            if (!HasPrintableArea(geometry, paper)) throw new ArgumentException("Print margins leave no printable paper area.", nameof(layout));
            sheets.Add(new PrintSheet(sheets.Count + 1, paper, CreatePlacements(geometry, pageLayouts, pages, offset, count, paper, cancellationToken)));
        }
        return new PrintPlan(pageLayouts.Count, pages, sheets.ToArray(), options.ColorMode);
    }

    private static OfficePageSize ResolvePaper(Geometry geometry, IReadOnlyList<PdfPageLayoutInfo> pageLayouts,
        IReadOnlyList<int> pages, int offset, int count) {
        if (geometry.Orientation == PrintOrientation.Portrait) return geometry.PaperSize.Portrait();
        if (geometry.Orientation == PrintOrientation.Landscape) return geometry.PaperSize.Landscape();
        OfficePageSize portrait = geometry.PaperSize.Portrait(), landscape = geometry.PaperSize.Landscape();
        double portraitScale = GridFitScale(geometry, pageLayouts, pages, offset, count, portrait);
        double landscapeScale = GridFitScale(geometry, pageLayouts, pages, offset, count, landscape);
        if (Math.Abs(portraitScale - landscapeScale) > 1e-9) return landscapeScale > portraitScale ? landscape : portrait;
        (double width, double height) = GetVisualPageSize(pageLayouts[pages[offset] - 1]);
        return width > height ? landscape : portrait;
    }

    /// <summary>The smallest scale at which every source page on the sheet fits its slot, or zero when the margins leave no area.</summary>
    private static double GridFitScale(Geometry geometry, IReadOnlyList<PdfPageLayoutInfo> pageLayouts,
        IReadOnlyList<int> pages, int offset, int count, OfficePageSize paper) {
        if (!HasPrintableArea(geometry, paper)) return 0D;
        (_, _, double slotWidth, double slotHeight) = Grid(geometry, paper);
        double scale = double.MaxValue;
        for (int index = 0; index < count; index++) {
            (double width, double height) = GetVisualPageSize(pageLayouts[pages[offset + index] - 1]);
            scale = Math.Min(scale, Math.Min(slotWidth / width, slotHeight / height));
        }
        return scale;
    }

    private static bool HasPrintableArea(Geometry geometry, OfficePageSize paper) =>
        paper.Width.ToPoints() > geometry.MarginLeft + geometry.MarginRight && paper.Height.ToPoints() > geometry.MarginTop + geometry.MarginBottom;

    /// <summary>Columns, rows and slot size of the sheet grid; six-up runs three across on landscape paper.</summary>
    private static (int Columns, int Rows, double SlotWidth, double SlotHeight) Grid(Geometry geometry, OfficePageSize paper) {
        (int columns, int rows) = geometry.PagesPerSheet switch {
            1 => (1, 1), 2 => (2, 1), 4 => (2, 2),
            6 when paper.Width.ToPoints() > paper.Height.ToPoints() => (3, 2),
            6 => (2, 3), _ => (3, 3)
        };
        double printableWidth = paper.Width.ToPoints() - geometry.MarginLeft - geometry.MarginRight;
        double printableHeight = paper.Height.ToPoints() - geometry.MarginTop - geometry.MarginBottom;
        return (columns, rows, printableWidth / columns, printableHeight / rows);
    }

    private static IReadOnlyList<PrintPlacement> CreatePlacements(
        Geometry geometry,
        IReadOnlyList<PdfPageLayoutInfo> pageLayouts,
        IReadOnlyList<int> pages,
        int offset,
        int count,
        OfficePageSize paper,
        CancellationToken cancellationToken) {
        (int columns, _, double slotWidth, double slotHeight) = Grid(geometry, paper);
        var placements = new List<PrintPlacement>(count);

        for (int index = 0; index < count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int pageNumber = pages[offset + index];
            PdfPageLayoutInfo source = pageLayouts[pageNumber - 1];
            (double sourceWidth, double sourceHeight) = GetVisualPageSize(source);
            int column = index % columns;
            int row = index / columns;
            double fitScale = Math.Min(slotWidth / sourceWidth, slotHeight / sourceHeight);
            double fillScale = Math.Max(slotWidth / sourceWidth, slotHeight / sourceHeight);
            double scale = geometry.ScaleMode switch {
                PrintScaleMode.ActualSize => Math.Min(1D, fitScale),
                PrintScaleMode.Fill => fillScale,
                PrintScaleMode.Custom => geometry.CustomScalePercent / 100D,
                _ => fitScale
            };
            double width = sourceWidth * scale;
            double height = sourceHeight * scale;
            double slotX = geometry.MarginLeft + column * slotWidth;
            double slotY = geometry.MarginTop + row * slotHeight;
            (double horizontal, double vertical) = AlignmentFactors(geometry.Alignment);
            placements.Add(new PrintPlacement(
                pageNumber,
                slotX + (slotWidth - width) * horizontal,
                slotY + (slotHeight - height) * vertical,
                width,
                height,
                scale,
                width > slotWidth + 0.01D || height > slotHeight + 0.01D,
                slotX,
                slotY,
                slotWidth,
                slotHeight));
        }
        return placements;
    }

    private static (double Width, double Height) GetVisualPageSize(PdfPageLayoutInfo page) =>
        (page.VisualWidth, page.VisualHeight);

    private static (double Horizontal, double Vertical) AlignmentFactors(PrintAlignment alignment) => alignment switch {
        PrintAlignment.TopLeft => (0, 0), PrintAlignment.Top => (0.5, 0), PrintAlignment.TopRight => (1, 0),
        PrintAlignment.Left => (0, 0.5), PrintAlignment.Right => (1, 0.5),
        PrintAlignment.BottomLeft => (0, 1), PrintAlignment.Bottom => (0.5, 1), PrintAlignment.BottomRight => (1, 1),
        _ => (0.5, 0.5)
    };

    /// <summary>Layout values the sheet geometry uses; margins are in points.</summary>
    private sealed record Geometry(OfficePageSize PaperSize, PrintOrientation Orientation, int PagesPerSheet,
        double MarginLeft, double MarginTop, double MarginRight, double MarginBottom,
        PrintScaleMode ScaleMode, double CustomScalePercent, PrintAlignment Alignment);
}
