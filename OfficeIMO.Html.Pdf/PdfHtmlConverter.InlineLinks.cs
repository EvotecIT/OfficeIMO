using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class PdfHtmlConverterExtensions {
    private static bool IsSemanticAnchor(PdfCore.PdfLogicalLinkAnnotation link) =>
        link.Uri is not null && IsSafeLinkUri(link.Uri);

    private static void AppendSemanticAnchorStart(StringBuilder builder, PdfCore.PdfLogicalLinkAnnotation link) {
        builder.Append("<a");
        AppendLinkTargetAttributes(builder, link);
        builder.Append('>');
    }

    private sealed class SemanticInlineLinks {
        private readonly List<PdfCore.PdfLogicalLinkAnnotation> _candidates;
        private readonly HashSet<PdfCore.PdfLogicalLinkAnnotation> _written = new();
        private long _remainingWork;

        private SemanticInlineLinks(List<PdfCore.PdfLogicalLinkAnnotation> candidates, long maximumWork) {
            _candidates = candidates;
            _remainingWork = maximumWork;
        }

        internal static SemanticInlineLinks? Create(PdfCore.PdfLogicalPage page, PdfHtmlExportOptions options) {
            if (!options.IncludeLinkAnnotations) return null;
            List<PdfCore.PdfLogicalLinkAnnotation> candidates = page.Links.Where(IsSemanticAnchor).ToList();
            return candidates.Count == 0 ? null : new SemanticInlineLinks(candidates, options.MaximumAnnotationMatchWork);
        }

        internal List<PdfCore.PdfLogicalInlineSegment>? Place(string text, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, string? listMarker) {
            if (text.Length == 0 || lines.Count == 0) return null;

            // Bound glyph-to-annotation comparisons. Over-budget or unaligned links retain their separate entries.
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                long work = (long)Math.Max(1, line.Text.Length) * _candidates.Count;
                if (work > _remainingWork) return null;
                _remainingWork -= work;
            }

            List<PdfCore.PdfLogicalInlineSegment>? segments = PdfCore.PdfLogicalInlineText.SegmentAligned(text, lines, links: _candidates, listMarker: listMarker);
            return segments?.Any(static segment => segment.Link is not null) == true ? segments : null;
        }

        internal void MarkWritten(PdfCore.PdfLogicalLinkAnnotation link) => _written.Add(link);
        internal bool IsWritten(PdfCore.PdfLogicalLinkAnnotation link) => _written.Contains(link);
    }
}
