using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Visio;

namespace OfficeIMO.Tool.Agent;

/// <summary>One page, slide or worksheet drawn as PNG for a model to look at.</summary>
internal sealed record AgentPageView(byte[] Png, int Width, int Height, double Dpi, string Kind, int Number, int Count, string? Name,
    IReadOnlyList<string> DiagnosticCodes);

internal sealed partial class OfficeImoAgentService {
    internal const int DefaultPageViewSize = 1568;
    internal const int MaximumPageViewSize = 3000;
    // MCP clients refuse tool results of about 1 MB, and the picture travels as Base64.
    internal const int MaximumPageViewBytes = 700_000;
    private const long MaximumPageLayoutBytes = 268435456;

    /// <summary>
    /// Draws one page, slide or worksheet through the engine's image export without writing an output file. Formats without
    /// fixed pages are laid out by their PDF conversion first, which also settles the page count.
    /// </summary>
    internal async Task<AgentPageView> ViewPageAsync(string path, string page = "1", string? range = null,
        int maxSize = DefaultPageViewSize, long maxInputBytes = 268435456, CancellationToken cancellationToken = default) {
        if (maxSize is < 64 or > MaximumPageViewSize) throw new AgentUsageException("maxSize must be from 64 through " + MaximumPageViewSize + ".");
        if (!OfficePageSelector.TryParse(page, out OfficePageSelector? selector)) throw new AgentUsageException("The page is not valid. Pass a number, last, or a worksheet name.");
        (string input, string extension) = ResolveImageSource(path, maxInputBytes);
        bool spreadsheet = extension is ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".ods";
        if (range != null && !spreadsheet) throw new AgentUsageException("range applies to worksheets only.");
        try {
            return await Task.Run(async () => {
                using Stream source = OfficeImoToolPathSafety.OpenRegularFileForRead(input, followLinks: true);
                switch (extension) {
                    case ".pdf": {
                        using var document = PdfDocument.Load(source, new PdfLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken);
                        return DrawPdf(document);
                    }
                    case ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm": {
                        using var document = PowerPointDocument.Load(source, new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }, cancellationToken);
                        return Draw("Slide", document.Slides.Count, null, (number, size) => document.ToImages(Configure(new PowerPointImageExportOptions(), number, size), cancellationToken));
                    }
                    case ".odp": {
                        using var document = OdpDocument.Load(source, cancellationToken: cancellationToken);
                        return Draw("Slide", document.Slides.Count, null, (number, size) => document.ToImages(Configure(new OdpImageExportOptions(), number, size), cancellationToken));
                    }
                    case ".vsdx": {
                        using var document = VisioDocument.Load(source, new VisioLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken);
                        return Draw("Page", document.Pages.Count, document.Pages.Select(item => item.Name).ToArray(),
                            (number, size) => document.ToImages(Configure(new VisioImageExportOptions(), number, size), cancellationToken));
                    }
                    case ".ods": {
                        using var document = OdsDocument.Load(source, cancellationToken: cancellationToken);
                        return Draw("Worksheet", document.Sheets.Count, document.Sheets.Select(item => item.Name).ToArray(),
                            (number, size) => document.ToImages(Configure(new OdsImageExportOptions { ExcelImageOptions = Cells(new()) }, number, size), cancellationToken));
                    }
                    case ".xlsx" or ".xlsm" or ".xltx" or ".xltm": {
                        using var document = ExcelDocument.Load(source, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }, cancellationToken);
                        return Draw("Worksheet", document.Sheets.Count, document.Sheets.Select(item => item.Name).ToArray(),
                            (number, size) => document.ToImages(Configure(Cells(new()), number, size), cancellationToken));
                    }
                    default: {
                        using var layout = new MemoryStream();
                        OfficeConversionReport report;
                        if (extension == ".odt") {
                            using var text = OdtDocument.Load(source, cancellationToken: cancellationToken);
                            report = text.SaveAsPdf(layout, new OdtPdfExportOptions { MaxOutputBytes = MaximumPageLayoutBytes }, cancellationToken);
                        } else if (extension == ".rtf") {
                            report = RtfDocument.Load(source, new RtfLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken)
                                .SaveAsPdf(layout, new RtfPdfExportOptions { MaxOutputBytes = MaximumPageLayoutBytes }, cancellationToken);
                        } else {
                            OfficeDocumentFormat format = extension == ".eml" ? OfficeDocumentFormat.Email
                                : extension == ".epub" ? OfficeDocumentFormat.Epub : OfficeDocumentFormat.Word;
                            report = await OfficeConverter.ConvertAsync(source, format, layout, OfficeDocumentFormat.Pdf, new OfficeConversionOptions {
                                SourceName = "document" + extension, MaxInputBytes = maxInputBytes, MaxOutputBytes = MaximumPageLayoutBytes,
                                LossPolicy = OfficeLossPolicy.Report
                            }, cancellationToken).ConfigureAwait(false);
                        }
                        layout.Position = 0;
                        using var document = PdfDocument.Load(layout, new PdfLoadOptions { MaxInputBytes = MaximumPageLayoutBytes }, cancellationToken);
                        // Content lost before the PDF was written leaves no trace in the PDF, so the layout report travels along.
                        return DrawPdf(document, report.Diagnostics);
                    }
                }
            }, cancellationToken).ConfigureAwait(false);
        } catch (OfficeLimitExceededException exception) when (spreadsheet) {
            throw new AgentUsageException(AgentJson.Limit(exception.Message, 240) + " Pass a smaller range, such as A1:H40.", exception);
        } catch (ArgumentException exception) when (range != null) {
            throw new AgentUsageException("The range is not valid. Pass cells such as A1:H40.", exception);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException
            or OfficeConversionException or OfficeLimitExceededException or TimeoutException) {
            throw new AgentUsageException("The page could not be drawn: " + AgentJson.Limit(exception.Message, 240), exception);
        }

        AgentPageView DrawPdf(PdfDocument document, IReadOnlyList<OfficeDiagnostic>? layout = null) => Draw("Page", document.Pages.Count, null,
            (number, size) => document.ToImages(Configure(new PdfImageExportOptions(), number, size), cancellationToken), layout);

        ExcelImageExportOptions Cells(ExcelImageExportOptions options) {
            if (range == null) return options;
            options.Scope = ExcelImageExportScope.Range;
            options.Range = range;
            return options;
        }

        AgentPageView Draw(string kind, int count, IReadOnlyList<string>? names, Func<int, int, IReadOnlyList<OfficeImageExportResult>> render,
            IReadOnlyList<OfficeDiagnostic>? layout = null) {
            if (count == 0) throw new AgentUsageException("The document has nothing to draw.");
            int number;
            try {
                number = (names == null ? selector!.Resolve(count, 1) : selector!.Resolve(names, 1))[0];
            } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or OfficeLimitExceededException) {
                throw new AgentUsageException("Choose one " + kind.ToLowerInvariant() + " from 1 through " + count + (names == null ? "." : ", or its name."), exception);
            }
            int size = maxSize;
            while (true) {
                OfficeImageExportResult image = render(number, size)[0];
                cancellationToken.ThrowIfCancellationRequested();
                if (image.Length <= MaximumPageViewBytes) {
                    return new AgentPageView(image.Bytes, image.Width, image.Height, image.DpiX, kind, number, count, names?[number - 1],
                        (layout ?? []).Concat(image.Diagnostics).Where(item => item.Severity != OfficeDiagnosticSeverity.Information).Select(item => item.Code).Distinct(StringComparer.Ordinal).ToArray());
                }
                // Photographs and scans compress badly; draw them again with fewer pixels until the client accepts the result.
                size = Math.Max(64, (int)(Math.Max(image.Width, image.Height) * Math.Sqrt((double)MaximumPageViewBytes / image.Length) * 0.95));
            }
        }

        static T Configure<T>(T options, int number, int size) where T : OfficeImageExportOptions {
            options.Format = OfficeImageExportFormat.Png;
            options.PageSelector = OfficePageSelector.From(number);
            // Up to 192 pixels per inch, reduced to the size limit; small pages stay small.
            options.Scale = 2;
            options.MaxOutputWidth = options.MaxOutputHeight = size;
            options.RenderTimeout = TimeSpan.FromMinutes(2);
            return options;
        }
    }
}
