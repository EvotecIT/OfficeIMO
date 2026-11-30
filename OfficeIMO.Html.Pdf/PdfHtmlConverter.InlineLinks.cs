using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class PdfHtmlConverterExtensions {
    private static bool IsSemanticAnchor(PdfCore.PdfLogicalLinkAnnotation link) =>
        link.Uri is not null && IsSafeLinkUri(link.Uri);

    private static void AppendSemanticAnchorStart(StringBuilder builder, PdfCore.PdfLogicalLinkAnnotation link) {
        builder.Append("<a");
        AppendLinkTargetAttributes(builder, link);
        if (!string.IsNullOrWhiteSpace(link.Contents)) {
            builder.Append(" title=\"");
            builder.Append(HtmlAttribute(link.Contents!));
            builder.Append('"');
        }
        builder.Append('>');
    }

    private sealed class SemanticInlineLinks {
        private readonly List<PdfCore.PdfLogicalLinkAnnotation> _candidates;
        private readonly HashSet<PdfCore.PdfLogicalLinkAnnotation> _written = new();
        private readonly Dictionary<PdfCore.PdfLogicalLinkAnnotation, HashSet<PdfCore.PdfSelectionQuad>> _writtenQuads = new();
        private readonly long _regionCount;
        private long _remainingWork;

        private SemanticInlineLinks(List<PdfCore.PdfLogicalLinkAnnotation> candidates, long maximumWork) {
            _candidates = candidates;
            _regionCount = candidates.Sum(static link => (long)Math.Max(1, link.SourceLink.QuadRegions?.Count ?? 0));
            _remainingWork = maximumWork;
        }

        internal static SemanticInlineLinks? Create(PdfCore.PdfLogicalPage page, PdfHtmlExportOptions options) {
            if (!options.IncludeLinkAnnotations) return null;
            List<PdfCore.PdfLogicalLinkAnnotation> candidates = page.Links.Where(IsSemanticAnchor).ToList();
            return candidates.Count == 0 ? null : new SemanticInlineLinks(candidates, options.MaximumAnnotationMatchWork);
        }

        internal List<PdfCore.PdfLogicalInlineSegment>? Place(string text, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, string? listMarker) {
            if (text.Length == 0 || lines.Count == 0) return null;

            // Bound glyph-to-region comparisons. Over-budget or unaligned links retain their separate entries.
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                int characterCount = Math.Max(1, line.Text.Length);
                if (_regionCount > _remainingWork / characterCount) return null;
                _remainingWork -= _regionCount * characterCount;
            }

            HashSet<(PdfCore.PdfLogicalLinkAnnotation Link, PdfCore.PdfSelectionQuad Quad)>? covered = null;
            List<PdfCore.PdfLogicalInlineSegment>? segments = PdfCore.PdfLogicalInlineText.SegmentAligned(text, lines,
                links: _candidates, listMarker: listMarker, onQuadMapped: (link, quad) => {
                    if (!_written.Contains(link)) (covered ??= new()).Add((link, quad));
                });
            if (segments is null || !segments.Any(static segment => segment.Link is not null)) return null;

            // Commit coverage only after the proposed segments match the emitted text.
            if (covered is not null) {
                foreach (var (link, quad) in covered) MarkQuadWritten(link, quad);
            }
            return segments;
        }

        internal void MarkWritten(PdfCore.PdfLogicalLinkAnnotation link) {
            if (link.SourceLink.QuadRegions is null) _written.Add(link);
        }

        private void MarkQuadWritten(PdfCore.PdfLogicalLinkAnnotation link, PdfCore.PdfSelectionQuad quad) {
            if (link.SourceLink.QuadRegions is { } regions && !_written.Contains(link)) {
                if (!_writtenQuads.TryGetValue(link, out var mapped)) {
                    _writtenQuads.Add(link, mapped = new HashSet<PdfCore.PdfSelectionQuad>());
                }
                mapped.Add(quad);
                if (mapped.Count == regions.Count) {
                    _writtenQuads.Remove(link);
                    _written.Add(link);
                }
            }
        }

        internal bool IsWritten(PdfCore.PdfLogicalLinkAnnotation link) => _written.Contains(link);
    }
}
