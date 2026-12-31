namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private int _printFitPasses;
    /// <summary>Whether pages divide a transformed box, so a wider page changes how wide its parts become.</summary>
    private bool _dividesTransformedBox;
    private double _printFitRatio;

    private bool CapturePrintLayoutBoxes => _options.AutoFitWidePrintRoot
        && _options.Mode == HtmlRenderMode.Paged && _options.HonorCssPageRules
        && !_pageRules.HasPageSpecificRules;

    /// <summary>Completes the pages, or returns null when they have to be laid out again to fit the paper.</summary>
    private HtmlRenderDocument? CompletePrintLayout(HtmlRenderDocument rendered) {
        if (!CapturePrintLayoutBoxes) return rendered;
        double contentWidth = _options.PageWidth - _options.Margins.Left - _options.Margins.Right;
        // A print-fit pass expands percentage-positioned boxes with the layout
        // surface. Hold their fit contribution at the first resolved width;
        // in-flow boxes can still request the second bounded pass.
        double physicalContentWidth = contentWidth * (_options.PrintFitScale ?? 1D);
        double positionedOverflowCap = physicalContentWidth * 1.5D;
        if (_options.PrintFitContentWidth is double firstFitWidth) {
            positionedOverflowCap = Math.Min(positionedOverflowCap, firstFitWidth);
        }
        double overflowWidth = contentWidth;
        bool mayFit = _printFitPasses < 2;
        if (mayFit || _dividesTransformedBox && _printFitPasses < 5) {
            overflowWidth = MeasureOverflow(MeasurePaintEffects(rendered.Pages));
            // A box as wide as the page keeps the same overflow at every width, so more passes would only shrink it.
            mayFit |= overflowWidth / contentWidth < 0.98D * _printFitRatio;
        }
        if (mayFit) {
            if (HtmlCssPrintFitResolver.TryApplyWidth(overflowWidth, _pageRules, _options)) return FitAgain();
        }
        HtmlDiagnostic[] reported = _diagnostics.ToArray();
        rendered = DrawPaintEffects(rendered);
        // An effect that could not be drawn shows its content unchanged, which can be wider than the measured effect.
        if (!mayFit || _leftEffectUndrawn) overflowWidth = MeasureOverflow(rendered.Pages);
        if (mayFit && _leftEffectUndrawn && HtmlCssPrintFitResolver.TryApplyWidth(overflowWidth, _pageRules, _options)) {
            // The next pass draws and reports these effects itself.
            _diagnostics.Clear();
            _diagnostics.AddRange(reported);
            return FitAgain();
        }
        if (overflowWidth > contentWidth + 0.5D) {
            var diagnostic = new HtmlDiagnostic(ComponentName, HtmlRenderDiagnosticCodes.PrintFitOverflowUnresolved,
                "Visible layout overflow remains after bounded print fitting or exceeds the configured surface limits.",
                OfficeDiagnosticSeverity.Warning, "document",
                "content-width=" + contentWidth.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    + ";overflow-width=" + overflowWidth.ToString(System.Globalization.CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Approximation);
            _diagnostics.Add(diagnostic);
            rendered = rendered.WithAdditionalDiagnostics(new[] { diagnostic });
        }
        return rendered.Project(rendered.Pages.Select(page => page.WithScene(
            HtmlRenderScrollableOverflow.RemoveLayoutBoxes(page.Scene, _cancellationToken))), rendered.Mode);

        double MeasureOverflow(IReadOnlyList<HtmlRenderPage> pages) {
            double width = contentWidth;
            foreach (HtmlRenderPage page in pages) {
                CheckCancellation();
                width = Math.Max(width, HtmlRenderScrollableOverflow.MeasureRight(page.Scene, _cancellationToken,
                    page.Margins.Left + positionedOverflowCap) - page.Margins.Left);
            }
            return width;
        }

        HtmlRenderDocument? FitAgain() {
            ++_printFitPasses;
            _printFitRatio = overflowWidth / contentWidth;
            ResetLayoutPassState();
            return null;
        }
    }

    private HtmlRenderDocument DrawPaintEffects(HtmlRenderDocument rendered) {
        _leftEffectUndrawn = false;
        return !_projectsEffects ? rendered
            : new HtmlRenderDocument(rendered.Mode, ProjectPaintEffects(rendered.Pages), _diagnostics, _fonts, _metadata, _bookmarkDefinitions);
    }
}
