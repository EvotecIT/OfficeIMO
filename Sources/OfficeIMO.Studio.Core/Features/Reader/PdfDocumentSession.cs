using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Workspace;

namespace OfficeIMO.Studio.Features.Reader;

/// <summary>
/// Owns one immutable OfficeIMO PDF snapshot and exposes reader-oriented operations to the desktop host.
/// </summary>
internal sealed class PdfDocumentSession {
    private readonly PdfDocument _document;
    private readonly object _displayLock = new();
    private PdfPageDisplayRenderer? _display;

    private PdfDocumentSession(
        string path,
        string fileName,
        long fileSize,
        PdfDocument document,
        PdfDocumentViewInfo viewInfo,
        PdfDocumentInfo? documentInfo) {
        Path = path;
        FileName = fileName;
        FileSize = fileSize;
        _document = document;
        ViewInfo = viewInfo;
        DocumentInfo = documentInfo;
    }

    internal string Path { get; }

    internal string FileName { get; }

    internal long FileSize { get; }

    internal PdfDocumentViewInfo ViewInfo { get; }

    internal PdfDocumentInfo? DocumentInfo { get; }

    internal bool CanSearch => ViewInfo.CanExtractText;

    // Search finds a scan's OCR layer, so selection and copying reach it too.
    private static readonly PdfPageInteractionOptions SelectionOptions = new() { IncludeTextRenderingMode3 = true };
    private static readonly PdfPageInteractionOptions TextOptions = new() { IncludeTextRenderingMode3 = true, TextOnly = true };
    private static readonly PdfPageInteractionOptions AccessibleTextOptions = new() { IncludeTextRenderingMode3 = true, TextOnly = true, ReadableTextOnly = true };

    internal IReadOnlyList<PdfPageInfo> Pages => DocumentInfo?.Pages ?? ViewInfo.Pages;

    internal PdfVisualComparisonReport CompareTo(PdfDocumentSession actual, PdfVisualComparisonOptions options, CancellationToken token) =>
        _document.Proof.CompareVisual(actual._document, options: options, cancellationToken: token);

    /// <summary>
    /// A page's text elements in extraction order, each with its geometry on the page as displayed: from its top-left
    /// corner, after the page box, rotation and user unit. Hosts select and copy text from them.
    /// </summary>
    internal IReadOnlyList<PdfPageInteractionRegion> GetTextRegions(int pageNumber, CancellationToken cancellationToken) {
        if (pageNumber <= 0 || pageNumber > Pages.Count) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        if (!CanSearch) throw new NotSupportedException("Copying text is restricted by this document's permissions.");
        cancellationToken.ThrowIfCancellationRequested();
        return _document.Render.Interactions(pageNumber, TextOptions).TextRegions;
    }

    /// <summary>
    /// Finds text, ignoring case, page by page. <paramref name="pageSearched"/> receives each page as it is searched,
    /// the number of pages and that page's hits, numbered in document order, so a host can show hits as they are found.
    /// </summary>
    internal async Task<IReadOnlyList<PdfSearchHit>> SearchAsync(
        string query,
        CancellationToken cancellationToken,
        IProgress<double>? progress = null,
        Action<int, int, IReadOnlyList<PdfSearchHit>>? pageSearched = null) {
        if (string.IsNullOrWhiteSpace(query)) return Array.Empty<PdfSearchHit>();
        if (!CanSearch) throw new InvalidOperationException("Text search is restricted by this document's permissions.");
        string needle = query.Trim();
        return await Task.Run<IReadOnlyList<PdfSearchHit>>(() => {
            var matches = new List<PdfSearchHit>();
            cancellationToken.ThrowIfCancellationRequested();
            _document.TextEditor.Find(needle, new PdfTextSearchOptions { IncludeTextRenderingMode3 = true }, (searched, count, occurrences) => {
                int first = matches.Count;
                foreach (PdfTextMatch occurrence in occurrences) {
                    var bounds = occurrence.VisualBounds;
                    matches.Add(new PdfSearchHit(occurrence.PageNumber, occurrence.Text) {
                        Bounds = new StudioRectangle(bounds.Left, bounds.Top, bounds.Width, bounds.Height),
                        LineBounds = occurrence.VisualLineBounds
                            .Select(static line => new StudioRectangle(line.Left, line.Top, line.Width, line.Height))
                            .ToArray(),
                        OccurrenceNumber = matches.Count + 1
                    });
                }
                progress?.Report((double)searched / count);
                pageSearched?.Invoke(searched, count, matches.GetRange(first, matches.Count - first).AsReadOnly());
            }, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return matches.AsReadOnly();
        }, cancellationToken).ConfigureAwait(false);
    }

    internal static PdfDocumentSession FromWorkspace(PdfWorkspace workspace) {
        ArgumentNullException.ThrowIfNull(workspace);
        PdfDocument document = workspace.CreateDocumentSnapshot();
        return new PdfDocumentSession(
            workspace.Path,
            workspace.FileName,
            workspace.FileSize,
            document,
            workspace.ViewInfo,
            workspace.DocumentInfo);
    }

    internal async Task<PdfPageScene> LoadPageSceneAsync(
        int pageNumber,
        CancellationToken cancellationToken,
        Func<OfficeIMO.Drawing.OfficeDrawing, IReadOnlyList<string>>? analyzePresentation = null) {
        if (pageNumber <= 0 || pageNumber > Pages.Count) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber));
        }

        return await Task.Run(() => {
            cancellationToken.ThrowIfCancellationRequested();
            if (!ViewInfo.CanExtractContent) {
                (double width, double height) = GetDisplaySize(pageNumber);
                var display = new OfficeIMO.Drawing.OfficeDrawing(width, height);
                PdfPageInteractionMap annotationInteractions = _document.GetEditingInteractions(pageNumber);
                return new PdfPageScene(pageNumber, display, annotationInteractions, [], RequiresRasterFallback: true) {
                    DeniesCopying = true,
                    AccessibleText = ReadAccessibleText(pageNumber, cancellationToken)
                };
            }
            OfficeIMO.Drawing.OfficeDrawing drawing = _document.Render.Drawing(pageNumber);
            cancellationToken.ThrowIfCancellationRequested();
            PdfPageInteractionMap interactions = _document.Render.Interactions(pageNumber, SelectionOptions);
            IReadOnlyList<PdfRenderCapabilityDiagnostic> diagnostics =
                _document.Render.CapabilityDiagnostics(pageNumber);
            IReadOnlyList<string> adapterDiagnostics =
                analyzePresentation?.Invoke(drawing) ?? [];
            cancellationToken.ThrowIfCancellationRequested();

            return new PdfPageScene(
                pageNumber,
                drawing,
                interactions,
                diagnostics.Select(static diagnostic => diagnostic.Message).Concat(adapterDiagnostics).ToArray(),
                adapterDiagnostics.Count > 0) {
                Capabilities = diagnostics
            };
        }, cancellationToken).ConfigureAwait(false);
    }

    // The picture of the page does not need its text, so text that cannot be read must not hide the page.
    private string? ReadAccessibleText(int pageNumber, CancellationToken cancellationToken) {
        if (!CanSearch) return null;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            return string.Concat(_document.Render.Interactions(pageNumber, AccessibleTextOptions).TextRegions.Select(static region => region.Text));
        } catch (Exception error) when (error is OfficeLimitExceededException or PdfUnsupportedTextMappingException) {
            return null;
        }
    }

    internal static async Task<PdfDocumentSession> OpenAsync(string path, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        string fullPath = System.IO.Path.GetFullPath(path);
        if (!File.Exists(fullPath)) {
            throw new FileNotFoundException("The selected PDF no longer exists.", fullPath);
        }

        if (!string.Equals(System.IO.Path.GetExtension(fullPath), ".pdf", StringComparison.OrdinalIgnoreCase)) {
            throw new NotSupportedException("OfficeIMO Studio currently opens PDF documents.");
        }

        cancellationToken.ThrowIfCancellationRequested();
        var file = new FileInfo(fullPath);
        PdfDocument document;
        PdfDocumentViewInfo viewInfo;
        PdfDocumentInfo? documentInfo;
        try {
            document = await PdfDocument
                .LoadAsync(fullPath, StudioPdfSecurityPolicy.CreateLoadOptions(), cancellationToken)
                .ConfigureAwait(false);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf && StudioPdfSecurityPolicy.IsOpenLimit(exception)) {
            throw StudioPdfSecurityPolicy.DescribeOpenLimit(exception);
        }
        try {
            (viewInfo, documentInfo) = await Task
                .Run(() => {
                    PdfDocumentViewInfo view = document.InspectForViewing(cancellationToken: cancellationToken);
                    return (view, view.CanExtractContent ? document.Inspect(cancellationToken: cancellationToken) : null);
                }, cancellationToken)
                .ConfigureAwait(false);
        } catch (Exception exception) {
            document.Dispose();
            if (exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf } limit && StudioPdfSecurityPolicy.IsOpenLimit(limit))
                throw StudioPdfSecurityPolicy.DescribeOpenLimit(limit);
            throw;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return new PdfDocumentSession(fullPath, file.Name, file.Length, document, viewInfo, documentInfo);
    }

    /// <summary>The page as displayed, in points: its effective box at the page's user unit, rotated.</summary>
    internal (double Width, double Height) GetDisplaySize(int pageNumber) {
        PdfPageInfo info = Pages[pageNumber - 1];
        (double width, double height) = GetPhysicalSize(info);
        return Math.Abs(info.RotationDegrees) % 180 == 90 ? (height, width) : (width, height);
    }

    /// <summary>The page's size in points (1/72 inch) before rotation: its effective box at the page's user unit.</summary>
    internal static (double Width, double Height) GetPhysicalSize(PdfPageInfo info) =>
        ((info.Geometry.EffectiveBox?.Width ?? info.Width) * (info.UserUnit ?? 1D),
         (info.Geometry.EffectiveBox?.Height ?? info.Height) * (info.UserUnit ?? 1D));

    /// <summary>
    /// Renders a page as PNG. The page image stays within <see cref="StudioPdfSecurityPolicy.MaxRasterPixels"/>;
    /// a larger scale is refused before any page content is read.
    /// </summary>
    internal async Task<PdfRenderedPage> RenderPageAsync(
        int pageNumber,
        double scale,
        CancellationToken cancellationToken) {
        if (pageNumber <= 0 || pageNumber > Pages.Count) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber));
        }
        (double displayWidth, double displayHeight) = GetDisplaySize(pageNumber);
        double pixels = Math.Ceiling(displayWidth * scale) * Math.Ceiling(displayHeight * scale);
        if (!(pixels <= StudioPdfSecurityPolicy.MaxRasterPixels)) {
            throw new ArgumentOutOfRangeException(nameof(scale), scale,
                $"At this scale the page needs {pixels:N0} pixels; pages render at up to {StudioPdfSecurityPolicy.MaxRasterPixels:N0}.");
        }

        // Studio scales are pixels per point; the image export scale is relative to 96 DPI.
        var options = new PdfImageExportOptions {
            Format = global::OfficeIMO.OfficeImageExportFormat.Png,
            Scale = scale * 72D / 96D,
            PageSelector = global::OfficeIMO.OfficePageSelector.Parse(pageNumber.ToString(CultureInfo.InvariantCulture)),
            MaxOutputs = 1,
            // One page: its failure, such as a read or pixel limit, reaches the host as the typed exception.
            ContinueOnError = false,
            MaxRasterPixels = StudioPdfSecurityPolicy.MaximumRenderWorkingPixels,
            RasterOverflowBehavior = global::OfficeIMO.OfficeRasterOverflowBehavior.Throw,
            RenderTimeout = StudioPdfSecurityPolicy.RenderTimeout,
            MaxOutputBytes = StudioPdfSecurityPolicy.MaximumRasterOutputBytes,
            MaxOutputBytesPerPage = StudioPdfSecurityPolicy.MaximumRasterOutputBytes
        };

        // Raster output exposes only pixels, so pages of documents that restrict content copying render too.
        IReadOnlyList<PdfPageRenderResult> results = await Task.Run(
            () => _document.Render.Pages(options, cancellationToken),
            cancellationToken).ConfigureAwait(false);
        PdfPageRenderResult result = results.Count == 1 ? results[0]
            : throw new InvalidOperationException("The PDF renderer did not return the requested page.");

        byte[]? bytes = result.Bytes;
        if (!result.Succeeded || bytes is null) {
            string detail = result.Diagnostics.Count == 0
                ? "The managed renderer could not render this page."
                : string.Join(Environment.NewLine, result.Diagnostics);
            throw new InvalidOperationException(detail);
        }

        return new PdfRenderedPage(
            result.PageNumber,
            scale,
            bytes,
            result.Width,
            result.Height,
            result.Elapsed,
            result.Diagnostics);
    }

    /// <summary>
    /// Renders a rectangle of a page as opaque RGBA pixels for display. The page image at <paramref name="scale"/> is
    /// the page's display size times the scale, each side rounded up; the rectangle may be all of it or a tile, and
    /// tiles join without seams. A rectangle holds at most <see cref="StudioPdfSecurityPolicy.MaxRasterPixels"/>.
    /// Recently rendered pages and their decoded images are kept for further tiles and zoom levels of this revision.
    /// </summary>
    internal async Task<PdfRenderedPixels> RenderRegionAsync(
        int pageNumber, double scale, int x, int y, int width, int height, CancellationToken cancellationToken) {
        if (pageNumber <= 0 || pageNumber > Pages.Count) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        if (!(scale > 0D) || double.IsInfinity(scale))
            throw new ArgumentOutOfRangeException(nameof(scale), scale, "The scale must be a finite positive number.");
        if (width <= 0 || height <= 0 || (long)width * height > StudioPdfSecurityPolicy.MaxRasterPixels) {
            throw new ArgumentOutOfRangeException(nameof(width),
                $"A rectangle holds 1 to {StudioPdfSecurityPolicy.MaxRasterPixels:N0} pixels; render a larger area as tiles.");
        }
        var limits = new PdfPageRegionLimits {
            MaximumRegionPixels = StudioPdfSecurityPolicy.MaxRasterPixels,
            MaximumWorkingPixels = StudioPdfSecurityPolicy.MaximumRenderWorkingPixels,
            Timeout = StudioPdfSecurityPolicy.RenderTimeout
        };
        OfficeIMO.Drawing.OfficeRasterImage image = await Task.Run(() => {
            lock (_displayLock) {
                _display ??= new PdfPageDisplayRenderer(_document, StudioPdfSecurityPolicy.DisplayCachedPages,
                    StudioPdfSecurityPolicy.DisplayImageCacheBytes);
                return _display.RenderRegion(pageNumber, scale, x, y, width, height, limits, cancellationToken);
            }
        }, cancellationToken).ConfigureAwait(false);
        return new PdfRenderedPixels(pageNumber, scale, x, y, image.Width, image.Height, image.PixelBuffer);
    }
}

/// <summary>Opaque RGBA pixels of a page rectangle, rows top to bottom, four bytes per pixel.</summary>
internal sealed record PdfRenderedPixels(int PageNumber, double Scale, int X, int Y, int Width, int Height, byte[] Pixels);
