using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Html.Dom;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static readonly Regex NumberedChapter = new Regex(
        @"^(?i:chapter|part|book)[ \t]+(?:[0-9]+|[IVXLCDM]+)(?:(?:\.[ \t]+|[ \t]*[:\u2013\u2014-][ \t]*)[^.!?\r\n]*[\p{L}\p{N}])?$",
        RegexOptions.CultureInvariant);

    private static void PrepareChapterPlan(PdfDocumentReadResult snapshot, HtmlElement[] pages,
        HashSet<int> unresolved, PdfEpubOptions options, Dictionary<string, string> starts, CancellationToken token) {
        var plan = new List<PdfEpubChapterStart>();
        var blocks = new HtmlElement[pages.Length][];
        for (int index = 0; index < pages.Length; index++) {
            token.ThrowIfCancellationRequested();
            PdfLogicalPage page = snapshot.Pages[index];
            blocks[index] = unresolved.Contains(page.PageNumber) ? Array.Empty<HtmlElement>() : pages[index].Children.ToArray();
            if (blocks[index].Length == 0) continue;

            var bodyFonts = page.Paragraphs.SelectMany(paragraph => paragraph.Lines)
                .Where(line => line.FontSize > 0 && !IsRunningText(page, line))
                .Select(line => line.FontSize).OrderBy(size => size).ToArray();
            double bodySize = bodyFonts.Length == 0 ? 0 : bodyFonts[bodyFonts.Length / 2];
            var uniqueLines = page.TextBlocks.GroupBy(line => line.Text.Trim(), StringComparer.Ordinal)
                .Where(group => group.Count() == 1).ToDictionary(group => group.Key, group => group.Single(), StringComparer.Ordinal);
            for (int block = 0; block < blocks[index].Length; block++) {
                HtmlElement element = blocks[index][block];
                if (element.LocalName is not ("p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6")) continue;
                string title = element.TextContent.Trim();
                if (title.Length == 0) continue;
                if (element.LocalName == "h1" ||
                    title.Length <= 120 && NumberedChapter.IsMatch(title) ||
                    block == 0 && IsPageOpeningTitle(title, page, bodySize, uniqueLines))
                    plan.Add(new PdfEpubChapterStart(index + 1, block + 1, title));
            }
        }

        options.EditChapterPlan?.Invoke(plan);
        foreach (PdfEpubChapterStart entry in plan) {
            token.ThrowIfCancellationRequested();
            if (entry == null || entry.PageOccurrence > blocks.Length || entry.BlockNumber > blocks[entry.PageOccurrence - 1].Length)
                throw new ArgumentException("A chapter start must refer to an existing reflowable page occurrence and block.", nameof(options));
            HtmlElement element = blocks[entry.PageOccurrence - 1][entry.BlockNumber - 1];
            string id = element.GetAttribute("id") ??
                "pdf-epub-chapter-" + entry.PageOccurrence.ToString(CultureInfo.InvariantCulture) + "-" +
                entry.BlockNumber.ToString(CultureInfo.InvariantCulture);
            if (starts.ContainsKey(id)) throw new ArgumentException("A chapter plan cannot repeat a chapter start.", nameof(options));
            element.SetAttribute("id", id);
            starts.Add(id, entry.Title);
        }
    }

    private static bool IsPageOpeningTitle(string title, PdfLogicalPage page, double bodySize,
        IReadOnlyDictionary<string, PdfLogicalTextBlock> lines) {
        if (title.Length > 90 || !char.IsLetterOrDigit(title[0]) || char.IsPunctuation(title[title.Length - 1]) ||
            !lines.TryGetValue(title, out PdfLogicalTextBlock? line) || bodySize <= 0 ||
            line.Kind is PdfLogicalElementKind.Header or PdfLogicalElementKind.Footer or PdfLogicalElementKind.Footnote)
            return false;
        PdfLogicalVisualBounds? bounds = VisualBounds(page, line);
        if (bounds == null || bounds.Top > page.GetVisualPageSize().Height * 0.30) return false;
        return line.FontSize >= bodySize * 1.15 ||
            line.FontSize >= bodySize && line.Runs.Any(run => run.IsBold) &&
            page.Paragraphs.Any(paragraph => paragraph.Lines.Any(body => body.FontSize <= bodySize && !body.Runs.Any(run => run.IsBold)));
    }

    private static PdfLogicalVisualBounds? VisualBounds(PdfLogicalPage page, PdfLogicalTextBlock line) {
        if (line.VisualBounds is { } visual) return visual;
        if (line.XEnd <= line.XStart || line.FontSize <= 0) return null;
        PdfVisualBounds bounds = page.TransformBoundsToVisual(line.XStart, line.BaselineY - line.FontSize * 0.25,
            line.XEnd, line.BaselineY + line.FontSize);
        return new PdfLogicalVisualBounds(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom);
    }

    private static bool IsRunningText(PdfLogicalPage page, PdfLogicalTextBlock line) {
        if (line.Kind is PdfLogicalElementKind.Header or PdfLogicalElementKind.Footer) return true;
        string value = line.Text.Trim();
        if (value != page.PageNumber.ToString(CultureInfo.InvariantCulture) &&
            !string.Equals(value, PageLabel(page.PageNumber), StringComparison.OrdinalIgnoreCase)) return false;
        double height = page.GetVisualPageSize().Height;
        PdfLogicalVisualBounds? bounds = VisualBounds(page, line);
        return bounds != null && (bounds.Bottom <= height * 0.10 || bounds.Top >= height * 0.90);
    }
}
