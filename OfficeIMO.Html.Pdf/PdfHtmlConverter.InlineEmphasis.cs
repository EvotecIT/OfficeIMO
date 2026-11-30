using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class PdfHtmlConverterExtensions {
    private static void AppendSemanticInlineText(StringBuilder builder, string text,
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, bool includeEmphasis, IReadOnlyList<PdfCore.PdfLogicalTextRun>? bodyRuns = null,
        SemanticInlineLinks? inlineLinks = null, string? listMarker = null) {
        List<PdfCore.PdfLogicalInlineSegment>? segments = inlineLinks?.Place(text, lines, listMarker);
        if (segments is null && includeEmphasis) {
            segments = PdfCore.PdfLogicalInlineText.SegmentAligned(text, lines, bodyRuns);
        }
        if (segments is null) {
            AppendHtmlText(builder, text);
            return;
        }

        PdfCore.PdfLogicalLinkAnnotation? activeLink = null;
        foreach (PdfCore.PdfLogicalInlineSegment segment in segments) {
            if (!ReferenceEquals(activeLink, segment.Link)) {
                if (activeLink is not null) builder.Append("</a>");
                activeLink = segment.Link;
                if (activeLink is not null) {
                    AppendSemanticAnchorStart(builder, activeLink);
                }
            }
            if (segment.Link is { } written) inlineLinks!.MarkWritten(written, segment.Quad);
            AppendSemanticEmphasis(builder, segment, includeEmphasis);
        }
        if (activeLink is not null) builder.Append("</a>");
    }

    private static void AppendSemanticEmphasis(StringBuilder builder, PdfCore.PdfLogicalInlineSegment segment, bool includeEmphasis) {
        string value = segment.Text;
        if (!includeEmphasis || !segment.IsBold && !segment.IsItalic || string.IsNullOrWhiteSpace(value)) {
            AppendHtmlText(builder, value);
            return;
        }

        int first = 0;
        int last = value.Length;
        while (char.IsWhiteSpace(value[first])) first++;
        while (char.IsWhiteSpace(value[last - 1])) last--;
        if (first > 0) AppendHtmlText(builder, value.Substring(0, first));
        if (segment.IsBold) builder.Append("<strong>");
        if (segment.IsItalic) builder.Append("<em>");
        AppendHtmlText(builder, value.Substring(first, last - first));
        if (segment.IsItalic) builder.Append("</em>");
        if (segment.IsBold) builder.Append("</strong>");
        if (last < value.Length) AppendHtmlText(builder, value.Substring(last));
    }
}
