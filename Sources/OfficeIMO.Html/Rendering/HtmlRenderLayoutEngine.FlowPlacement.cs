using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Finishes pages placed in the flow of another document, whose page the content does not own.</summary>
    private IReadOnlyList<HtmlRenderPage> CompleteFlowPlacement(HtmlRenderFlowPlacement flow, IReadOnlyList<HtmlRenderPage> pages, int flowPageCount, double y) {
        double excess = 0D;
        int widest = 1;
        var finished = new List<HtmlRenderPage>(pages.Count);
        for (int index = 0; index < pages.Count; index++) {
            CheckCancellation();
            HtmlRenderPage page = pages[index];
            double pageExcess = HtmlRenderScrollableOverflow.MeasureRight(page.Scene, _cancellationToken) - page.Margins.Left - flow.FrameWidth(index + 1);
            if (pageExcess > excess) {
                excess = pageExcess;
                widest = index + 1;
            }
            // A first frame without anything in it was left because nothing fits there.
            bool occupied = page.Scene.Count > 0;
            page = page.WithScene(HtmlRenderScrollableOverflow.RemoveLayoutBoxes(page.Scene, _cancellationToken));
            // Positioned boxes and footnotes can reach below the last line; what follows starts below them.
            if (index == pages.Count - 1) flow.End = Math.Min(page.Height, Math.Max(index == flowPageCount - 1 ? y : 0D, MaximumScrollBottom(page.Scene)));
            double top = index == 0 ? flow.StartOffset : 0D;
            double bottom = index == pages.Count - 1 ? flow.End : page.Height;
            List<HtmlRenderVisual> background = !occupied
                ? new List<HtmlRenderVisual>()
                : CreateRootBackground(page.Margins.Left, top, flow.FrameWidth(index + 1), bottom - top, int.MinValue + 1);
            finished.Add(background.Count == 0 ? page : page.WithScene(background.Concat(page.Scene)));
        }
        if (excess > 0.5D) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.PrintFitOverflowUnresolved,
                "The HTML content is wider than the space it was placed in, and it is not scaled down. What reaches outside can overlap other content or be cut.",
                OfficeDiagnosticSeverity.Warning, "document",
                "content-width=" + flow.FrameWidth(widest).ToString("0.##", System.Globalization.CultureInfo.InvariantCulture)
                    + ";overflow-width=" + (flow.FrameWidth(widest) + excess).ToString("0.##", System.Globalization.CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Approximation);
        }
        return finished;
    }

    /// <summary>
    /// Gives the fonts that the HTML declares or that come with its options names of their own, so they stay apart from
    /// fonts of the same name in the document around it.
    /// </summary>
    internal static HtmlRenderDocument NameOwnFonts(HtmlRenderDocument rendered, HtmlRenderFontFaceUsage usage, OfficeFontFaceCollection supplied,
        CancellationToken cancellationToken) {
        foreach (OfficeFontFace face in supplied.Faces) usage.Declare(face.FamilyName);
        if (!usage.DeclaresFamilies) return rendered;
        var fonts = new HtmlRenderFrameFonts(new OfficeFontFaceCollection(), parentUsage: null, rendered.Fonts, usage);
        return fonts.ChangesNames ? rendered.WithFonts(fonts.Fonts,
            rendered.Pages.Select(page => page.WithScene(RenameFrameFonts(page.Scene, fonts, cancellationToken)))) : rendered;
    }

    private void ReportOmittedFromFlowPlacement(IElement element, string code, string content) =>
        AddUnsupported(code, content + " is left out of HTML placed between other content, because the page belongs to the document around it.",
            element, lossKind: OfficeConversionLossKind.Omission);
}
