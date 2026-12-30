using OfficeIMO.Pdf;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal async Task<AgentPdfPrintPlanResult> PdfPrintPlanAsync(string path, string? pages, string paper,
        string orientation, int pagesPerSheet, string scale, double margin, string? passwordEnvironmentVariable,
        int maxOutputCharacters, CancellationToken cancellationToken, double customScalePercent = 100,
        string alignment = "center", string pageSubset = "all", string colorMode = "color",
        double? marginLeft = null, double? marginTop = null, double? marginRight = null, double? marginBottom = null) {
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        var settings = new PdfWorkflowSettings { Pages = pages, PasswordEnvironmentVariable = passwordEnvironmentVariable };
        settings.Validate();
        string input = ResolvePdfInput(path);
        await using Stream stream = await PdfInput(input).OpenRead(cancellationToken).ConfigureAwait(false);
        PdfDocument document = await PdfDocument.LoadAsync(stream, new PdfLoadOptions {
            Password = PdfPassword(settings), MaxInputBytes = settings.MaxInputBytes
        }, cancellationToken).ConfigureAwait(false);
        int pageCount = document.GetPrintablePageLayouts(cancellationToken).Count;
        var selector = settings.Selector();
        if (selector is not null) _ = selector.Resolve(pageCount, PdfWorkflowSettings.MaximumPages);
        else if (pageCount > PdfWorkflowSettings.MaximumPages) throw new AgentUsageException("Print-plan selection is limited to 100000 pages.");
        static OfficeLength? Length(double? points) => points is { } value ? OfficeLength.Points(value) : null;
        PrintPlan plan = PrintPlan.Create(document, new PrintLayoutOptions {
            PageSelector = selector, PagesPerSheet = pagesPerSheet, Margin = OfficeLength.Points(margin),
            MarginLeft = Length(marginLeft), MarginTop = Length(marginTop), MarginRight = Length(marginRight), MarginBottom = Length(marginBottom),
            CustomScalePercent = customScalePercent,
            Alignment = alignment.ToLowerInvariant() switch {
                "top-left" => PrintAlignment.TopLeft, "top" => PrintAlignment.Top, "top-right" => PrintAlignment.TopRight,
                "left" => PrintAlignment.Left, "center" => PrintAlignment.Center, "right" => PrintAlignment.Right,
                "bottom-left" => PrintAlignment.BottomLeft, "bottom" => PrintAlignment.Bottom, "bottom-right" => PrintAlignment.BottomRight,
                _ => throw new AgentUsageException("alignment must be top-left, top, top-right, left, center, right, bottom-left, bottom, or bottom-right.")
            },
            PageSubset = pageSubset.ToLowerInvariant() switch {
                "all" => PrintPageSubset.All, "odd" => PrintPageSubset.Odd, "even" => PrintPageSubset.Even,
                _ => throw new AgentUsageException("pageSubset must be all, odd, or even.")
            },
            ColorMode = colorMode.ToLowerInvariant() switch {
                "color" => PrintColorMode.Color, "grayscale" => PrintColorMode.Grayscale,
                _ => throw new AgentUsageException("colorMode must be color or grayscale.")
            },
            PaperSize = paper.ToLowerInvariant() switch {
                "a4" => OfficePageSizes.A4, "letter" => OfficePageSizes.Letter, "legal" => OfficePageSizes.Legal, "a3" => OfficePageSizes.A3,
                _ => throw new AgentUsageException("paper must be A4, Letter, Legal, or A3.")
            },
            Orientation = orientation.ToLowerInvariant() switch {
                "auto" => PrintOrientation.Auto, "portrait" => PrintOrientation.Portrait, "landscape" => PrintOrientation.Landscape,
                _ => throw new AgentUsageException("orientation must be auto, portrait, or landscape.")
            },
            ScaleMode = scale.ToLowerInvariant() switch {
                "fit" => PrintScaleMode.Fit, "actual" => PrintScaleMode.ActualSize, "fill" => PrintScaleMode.Fill, "custom" => PrintScaleMode.Custom,
                _ => throw new AgentUsageException("scale must be fit, actual, fill, or custom.")
            }
        }, cancellationToken);
        var sampled = plan.SelectedPages.Take(25).ToList();
        var result = new AgentPdfPrintPlanResult {
            SourcePageCount = plan.SourcePageCount, SelectedPageCount = plan.SelectedPages.Count, SheetCount = plan.Sheets.Count,
            ClippedPlacementCount = plan.Sheets.Sum(sheet => sheet.Placements.Count(placement => placement.IsClipped)),
            SelectedPages = sampled, Truncated = sampled.Count < plan.SelectedPages.Count,
            ColorMode = plan.ColorMode.ToString().ToLowerInvariant()
        };
        while (AgentJson.Measure(result) > maxOutputCharacters) { sampled.RemoveAt(sampled.Count - 1); result.Truncated = true; }
        return result;
    }
}
