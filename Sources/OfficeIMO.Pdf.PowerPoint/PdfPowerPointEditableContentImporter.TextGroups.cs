using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private enum TextGroupKind { Paragraph, Title, List }

    /// <summary>Source lines that belong together in one text box: a wrapped paragraph, the slide title or a list.</summary>
    private sealed class TextGroup {
        internal TextGroup(TextGroupKind kind) => Kind = kind;
        internal TextGroupKind Kind { get; }
        internal List<TextGroupParagraph> Paragraphs { get; } = new();
        internal IEnumerable<PdfCore.PdfLogicalTextBlock> Lines => Paragraphs.SelectMany(static paragraph => paragraph.Lines);
        internal bool Written { get; set; }
    }

    private sealed record TextGroupParagraph(
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> Lines,
        PdfCore.PdfLogicalListItem? Item,
        OfficeAlignment Alignment,
        double Indent) {
        /// <summary>The printed marker, when the source sets it as a line of its own beside the text.</summary>
        internal PdfCore.PdfLogicalTextBlock? Marker { get; init; }
        internal double Left => Marker?.XStart ?? Lines[0].XStart;
    }

    private static TextGroupParagraph CreateListParagraph(PdfCore.PdfLogicalListItem item) {
        bool separateMarker = item.Lines.Count > 1 &&
            string.Equals(item.Lines[0].Text.Trim(), item.Marker, StringComparison.Ordinal) &&
            item.Lines[1].XStart >= item.Lines[0].XEnd;
        return new TextGroupParagraph(separateMarker ? item.Lines.Skip(1).ToArray() : item.Lines, item, OfficeAlignment.Left, 0D) {
            Marker = separateMarker ? item.Lines[0] : null
        };
    }

    /// <summary>Links carried onto slide text. Links to other pages wait until every slide exists.</summary>
    private sealed class SlideLinks {
        private static readonly HashSet<string> AllowedSchemes = new(StringComparer.OrdinalIgnoreCase) {
            Uri.UriSchemeHttp, Uri.UriSchemeHttps, Uri.UriSchemeMailto
        };
        private readonly List<(PptCore.PowerPointTextRun Run, int Page, PdfCore.PdfLogicalLinkAnnotation Link, int Slide)> _pending = new();
        // A page selected twice puts the same annotations on two slides, and each slide counts its own.
        private readonly HashSet<(int Slide, PdfCore.PdfLogicalLinkAnnotation Link)> _carried = new();
        private int _slide;

        internal int CarriedCount => _carried.Count;

        internal void StartSlide() => _slide++;

        internal void Apply(PptCore.PowerPointTextRun run, PdfCore.PdfLogicalLinkAnnotation link) {
            if (!string.IsNullOrWhiteSpace(link.Uri)) {
                if (!Uri.TryCreate(link.Uri, UriKind.Absolute, out Uri? uri) || !AllowedSchemes.Contains(uri.Scheme)) return;
                run.Hyperlink = uri;
                _carried.Add((_slide, link));
            } else if (link.IsInternalDestinationLink && link.DestinationPageNumber is int page) {
                _pending.Add((run, page, link, _slide));
            }
        }

        internal void ResolvePages(PptCore.PowerPointDocument presentation, IReadOnlyList<PdfPowerPointEditablePageEntry> pages) {
            foreach ((PptCore.PowerPointTextRun run, int page, PdfCore.PdfLogicalLinkAnnotation link, int slide) in _pending) {
                PdfPowerPointEditablePageEntry? target = pages.FirstOrDefault(entry => entry.PageNumber == page);
                if (target == null) continue;
                run.SetHyperlink(presentation.Slides[target.SlideIndex]);
                _carried.Add((slide, link));
            }
        }
    }

    private static Dictionary<PdfCore.PdfLogicalTextBlock, TextGroup> BuildTextGroups(
        PdfCore.PdfLogicalPage page,
        IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables,
        CancellationToken cancellationToken) {
        var byLine = new Dictionary<PdfCore.PdfLogicalTextBlock, TextGroup>();
        if (page.RotationDegrees != 0 || page.TextBlocks.Count == 0) return byLine;
        var blockBySpan = new Dictionary<PdfCore.PdfTextSpan, PdfCore.PdfLogicalTextBlock>();
        foreach (PdfCore.PdfLogicalTextBlock block in page.TextBlocks) {
            foreach (PdfCore.PdfTextSpan span in block.Spans) blockBySpan[span] = block;
        }

        TextGroup? openList = null;
        foreach (PdfCore.PdfLogicalListItem item in page.ListItems) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!item.CanProjectAsList || item.IsContentsEntry || item.Marker.Length == 0 ||
                item.IsOrdered && !TryGetNumberingScheme(item, out _) || !TryClaim(item.Lines, out List<PdfCore.PdfLogicalTextBlock> blocks)) {
                openList = null;
                continue;
            }
            if (openList == null || !ContinuesList(openList, item, page)) openList = new TextGroup(TextGroupKind.List);
            openList.Paragraphs.Add(CreateListParagraph(item));
            foreach (PdfCore.PdfLogicalTextBlock block in blocks) byLine[block] = openList;
        }

        if (FindSlideTitle(page) is { } heading && TryClaim(heading.Lines, out List<PdfCore.PdfLogicalTextBlock> titleBlocks)) {
            OfficeAlignment alignment = OfficeAlignment.Left;
            double indent = 0D;
            if (heading.Lines.Count == 1 || TryDescribeWrappedLines(heading.Lines, out alignment, out indent)) {
                Add(TextGroupKind.Title, heading.Lines, titleBlocks, alignment, indent);
            }
        }
        foreach (IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines in page.Paragraphs.Select(static paragraph => paragraph.Lines)
                     .Concat(page.Headings.Select(static candidate => candidate.Lines))) {
            cancellationToken.ThrowIfCancellationRequested();
            if (lines.Count < 2 || !TryClaim(lines, out List<PdfCore.PdfLogicalTextBlock> blocks) ||
                !TryDescribeWrappedLines(lines, out OfficeAlignment alignment, out double indent)) continue;
            Add(TextGroupKind.Paragraph, lines, blocks, alignment, indent);
        }
        return byLine;

        void Add(TextGroupKind kind, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, List<PdfCore.PdfLogicalTextBlock> blocks, OfficeAlignment alignment, double indent) {
            var group = new TextGroup(kind);
            group.Paragraphs.Add(new TextGroupParagraph(lines, null, alignment, indent));
            foreach (PdfCore.PdfLogicalTextBlock block in blocks) byLine[block] = group;
        }

        // Every line must be upright text that is fully recovered, outside tables, and not already in another group.
        bool TryClaim(IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, out List<PdfCore.PdfLogicalTextBlock> blocks) {
            blocks = new List<PdfCore.PdfLogicalTextBlock>();
            var spans = new HashSet<PdfCore.PdfTextSpan>(lines.SelectMany(static line => line.Spans));
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                if (line.Spans.Count == 0 || line.IsTableContent ||
                    line.Spans.Any(static span => Math.Abs(span.RotationDegrees) > 0.01D) ||
                    !CanReconstructEditableTextBlock(line, page) || IsTextInsideTable(line, page, tables, cancellationToken)) return false;
                foreach (PdfCore.PdfTextSpan span in line.Spans) {
                    if (!blockBySpan.TryGetValue(span, out PdfCore.PdfLogicalTextBlock? block)) {
                        if (string.IsNullOrWhiteSpace(span.Text)) continue;
                        return false;
                    }
                    if (byLine.ContainsKey(block)) return false;
                    if (!blocks.Contains(block)) blocks.Add(block);
                }
            }
            return blocks.Count > 0 && blocks.All(block => block.Spans.All(span => spans.Contains(span) || string.IsNullOrWhiteSpace(span.Text)));
        }
    }

    // The title is the one heading set larger than all other text on the slide.
    private static PdfCore.PdfLogicalHeading? FindSlideTitle(PdfCore.PdfLogicalPage page) {
        PdfCore.PdfLogicalHeading? title = page.Headings.OrderByDescending(static heading => heading.FontSize).FirstOrDefault();
        if (title == null) return null;
        var lines = new HashSet<PdfCore.PdfTextSpan>(title.Lines.SelectMany(static line => line.Spans));
        return page.TextBlocks.All(block => block.FontSize < title.FontSize - 0.5D || block.Spans.Any(lines.Contains)) ? title : null;
    }

    private static bool ContinuesList(TextGroup list, PdfCore.PdfLogicalListItem next, PdfCore.PdfLogicalPage page) {
        TextGroupParagraph previous = list.Paragraphs[list.Paragraphs.Count - 1];
        PdfCore.PdfLogicalTextBlock above = previous.Lines[previous.Lines.Count - 1], below = next.Lines[0];
        double gap = above.BaselineY - below.BaselineY;
        double size = Math.Max(above.FontSize, below.FontSize);
        if (gap <= 0D || gap > size * 3D || previous.Item!.IsOrdered != next.IsOrdered && previous.Item.Level == next.Level ||
            below.XStart > above.XEnd || Math.Abs(below.XStart - previous.Left) > size * 4D) return false;
        return !page.TextBlocks.Any(block => block.BaselineY < above.BaselineY - 0.5D && block.BaselineY > below.BaselineY + 0.5D &&
            block.XStart < Math.Max(above.XEnd, below.XEnd) && block.XEnd > Math.Min(above.XStart, below.XStart));
    }

    /// <summary>Recognizes lines that one wrapped paragraph produces: an even pitch and size, a shared edge or centre, and breaks where the next word no longer fits.</summary>
    private static bool TryDescribeWrappedLines(IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, out OfficeAlignment alignment, out double indent) {
        alignment = OfficeAlignment.Left;
        indent = 0D;
        double size = lines[0].FontSize, pitch = lines[0].BaselineY - lines[1].BaselineY;
        if (size <= 0D || pitch < size * 0.7D || pitch > size * 2.2D) return false;
        for (int index = 1; index < lines.Count; index++) {
            if (Math.Abs(lines[index].FontSize - size) > size * 0.1D ||
                Math.Abs(lines[index - 1].BaselineY - lines[index].BaselineY - pitch) > size * 0.15D) return false;
        }
        double tolerance = Math.Max(1.5D, size * 0.08D);
        double left = lines[1].XStart, right = lines.Max(static line => line.XEnd);
        bool bodyLeft = lines.Skip(1).All(line => Math.Abs(line.XStart - left) <= tolerance);
        double firstOffset = lines[0].XStart - left;
        double centre = (lines[0].XStart + lines[0].XEnd) / 2D;
        if (bodyLeft && Math.Abs(firstOffset) <= tolerance) alignment = OfficeAlignment.Left;
        else if (lines.All(line => Math.Abs((line.XStart + line.XEnd) / 2D - centre) <= tolerance)) alignment = OfficeAlignment.Center;
        else if (lines.All(line => Math.Abs(line.XEnd - right) <= tolerance)) alignment = OfficeAlignment.Right;
        else if (bodyLeft && Math.Abs(firstOffset) <= size * 4D) indent = firstOffset;
        else return false;

        double width = lines.Max(static line => line.XEnd - line.XStart);
        for (int index = 1; index < lines.Count; index++) {
            PdfCore.PdfLogicalTextBlock previous = lines[index - 1], next = lines[index];
            int firstWord = next.Text.IndexOf(' ');
            double wordWidth = (next.XEnd - next.XStart) * (firstWord < 0 ? 1D : firstWord / (double)next.Text.Length);
            double free = alignment == OfficeAlignment.Left ? right - previous.XEnd : width - (previous.XEnd - previous.XStart);
            if (free > wordWidth + size * 0.5D) return false;
        }
        return true;
    }

    private static void WriteTextGroup(
        PptCore.PowerPointSlide slide,
        PdfCore.PdfLogicalPage page,
        TextGroup group,
        EditablePagePlacement placement,
        SlideLinks links,
        CancellationToken cancellationToken) {
        PdfCore.PdfLogicalTextBlock[] lines = group.Lines.ToArray();
        double left = group.Paragraphs.Min(static paragraph => Math.Min(paragraph.Left, paragraph.Lines.Min(static line => line.XStart))), right = lines.Max(static line => line.XEnd);
        double size = lines[0].FontSize, scale = GetEditableTypographyScale(page, placement.Scale);
        PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(
            left, lines.Min(static line => line.BaselineY) - size * 0.3D, right, lines.Max(static line => line.BaselineY) + size * 0.9D);
        EditableBounds bounds = placement.Map(visual.Left, visual.Top, visual.Width, visual.Height);
        bool wraps = group.Paragraphs.Any(static paragraph => paragraph.Lines.Count > 1);
        // Leaves room for a substituted font that runs slightly wider, less than another word would need.
        double extra = wraps ? bounds.Width * 0.02D + size * 0.2D * scale : bounds.Width * 0.08D + size * scale;
        double boxLeft = group.Paragraphs[0].Alignment switch {
            OfficeAlignment.Center => bounds.Left - extra / 2D,
            OfficeAlignment.Right => bounds.Left - extra,
            _ => bounds.Left
        };
        OfficeLength x = OfficeLength.Points(boxLeft), y = OfficeLength.Points(bounds.Top);
        OfficeLength width = OfficeLength.Points(bounds.Width + extra), height = OfficeLength.Points(bounds.Height);
        PptCore.PowerPointTextBox box = group.Kind == TextGroupKind.Title
            ? slide.AddTitle(string.Empty, x, y, width, height)
            : slide.AddTextBox(string.Empty, x, y, width, height);
        box.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
        box.TextVerticalAlignment = OfficeTextVerticalAlignment.Top;
        if (!wraps) box.DisableTextWrapping();
        box.FillColor = OfficeColor.White;
        box.FillOpacity = 0D;
        box.StrokeColor = OfficeColor.White;
        box.StrokeOpacity = 0D;

        int baseLevel = group.Paragraphs.Min(static paragraph => paragraph.Item?.Level ?? 0);
        TextGroupParagraph? previous = null;
        foreach (TextGroupParagraph source in group.Paragraphs) {
            cancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointParagraph paragraph = previous == null ? box.Paragraphs[0] : box.AddParagraph();
            double fontSize = source.Lines[0].FontSize;
            double pitch = source.Lines.Count > 1 ? source.Lines[0].BaselineY - source.Lines[1].BaselineY : fontSize * 1.2D;
            paragraph.Alignment = source.Alignment;
            paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(pitch * scale));
            paragraph.SpacingAfter = OfficeLength.Zero;
            double gap = previous == null ? 0D : previous.Lines[previous.Lines.Count - 1].BaselineY - source.Lines[0].BaselineY - pitch;
            paragraph.SpacingBefore = OfficeLength.Points(Math.Max(0D, gap * scale));
            int textStart = 0;
            if (source.Item is { } item) textStart = ApplyListFormat(paragraph, source, item, previous?.Item, item.Level - baseLevel, left, scale);
            else if (source.Indent != 0D) {
                paragraph.IndentStart = OfficeLength.Points(Math.Max(0D, -source.Indent * scale));
                paragraph.FirstLineIndent = OfficeLength.Points(source.Indent * scale);
            }
            WriteSegments(paragraph, PdfCore.PdfLogicalInlineText.Segment(source.Lines, page.Links, firstLineStart: textStart), fontSize, scale, links);
            previous = source;
        }
    }

    private static void WriteSegments(
        PptCore.PowerPointParagraph paragraph,
        IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments,
        double fallbackFontSize,
        double scale,
        SlideLinks links) {
        PdfCore.PdfLogicalTextRun? style = null;
        for (int index = 0; index < segments.Count; index++) {
            PdfCore.PdfLogicalInlineSegment segment = segments[index];
            PptCore.PowerPointTextRun target;
            if (index == 0) {
                paragraph.Text = segment.Text;
                target = paragraph.Runs[0];
            } else target = paragraph.AddText(segment.Text);
            style = segment.Run ?? style;
            if (style != null) ApplyEditableTextRunStyle(target, style, fallbackFontSize, scale);
            else target.FontSize = OfficeLength.Points(ScaleEditableFontSize(fallbackFontSize, scale));
            if (segment.Link != null) links.Apply(target, segment.Link);
        }
    }

    /// <summary>Makes the paragraph a native list item and returns where its text starts after the printed marker.</summary>
    private static int ApplyListFormat(
        PptCore.PowerPointParagraph paragraph,
        TextGroupParagraph source,
        PdfCore.PdfLogicalListItem item,
        PdfCore.PdfLogicalListItem? previous,
        int listLevel,
        double boxLeft,
        double scale) {
        PdfCore.PdfLogicalTextBlock line = source.Lines[0];
        int level = Math.Min(8, Math.Max(0, listLevel));
        if (level > 0) paragraph.Level = level;
        if (TryGetNumberingScheme(item, out PptCore.PowerPointNumberingScheme scheme)) {
            bool continues = previous != null && previous.Level == item.Level && previous.Ordinal + 1 == item.Ordinal;
            paragraph.SetNumbered(scheme, continues ? null : item.Ordinal);
        } else {
            char mark = item.Marker[0];
            paragraph.SetBullet(item.Marker.Length == 1 && mark > ' ' && char.GetUnicodeCategory(mark) != System.Globalization.UnicodeCategory.PrivateUse ? mark : '\u2022');
        }

        int textStart = source.Marker == null && line.Text.StartsWith(item.Marker, StringComparison.Ordinal) ? item.Marker.Length : 0;
        while (textStart < line.Text.Length && char.IsWhiteSpace(line.Text[textStart])) textStart++;
        // Text that starts in its own run shows the real hanging indent.
        double hanging = line.FontSize * 1.2D;
        string text = line.Text.Substring(textStart);
        foreach (PdfCore.PdfTextSpan span in line.Spans) {
            string spanText = span.Text.Trim();
            if (spanText.Length == 0 || span.X <= line.XStart + 1D || !text.StartsWith(spanText, StringComparison.Ordinal)) continue;
            hanging = span.X - line.XStart;
            break;
        }
        if (source.Marker != null) hanging = line.XStart - source.Left;
        else if (source.Lines.Count > 1 && source.Lines[1].XStart > line.XStart + 1D) hanging = source.Lines[1].XStart - line.XStart;
        paragraph.IndentStart = OfficeLength.Points((source.Left - boxLeft + hanging) * scale);
        paragraph.FirstLineIndent = OfficeLength.Points(-hanging * scale);
        return textStart;
    }

    private static bool TryGetNumberingScheme(PdfCore.PdfLogicalListItem item, out PptCore.PowerPointNumberingScheme scheme) {
        scheme = default;
        PdfCore.PdfLogicalListMarker marker = item.MarkerInfo;
        if (!item.IsOrdered || marker.IncludesParentNumbers || item.Ordinal is not (>= 1 and <= 32767)) return false;
        (int style, bool supported) = (marker.Prefix, marker.Suffix) switch {
            ("", ".") => (0, true),
            ("", ")") => (1, true),
            ("(", ")") => (2, true),
            _ => (0, false)
        };
        if (!supported) return false;
        PptCore.PowerPointNumberingScheme[] schemes = item.NumberFormat switch {
            PdfCore.PdfLogicalListNumberFormat.Number => new[] { PptCore.PowerPointNumberingScheme.ArabicPeriod, PptCore.PowerPointNumberingScheme.ArabicParenR, PptCore.PowerPointNumberingScheme.ArabicParenBoth },
            PdfCore.PdfLogicalListNumberFormat.LowerLetter => new[] { PptCore.PowerPointNumberingScheme.AlphaLowerCharacterPeriod, PptCore.PowerPointNumberingScheme.AlphaLowerCharacterParenR, PptCore.PowerPointNumberingScheme.AlphaLowerCharacterParenBoth },
            PdfCore.PdfLogicalListNumberFormat.UpperLetter => new[] { PptCore.PowerPointNumberingScheme.AlphaUpperCharacterPeriod, PptCore.PowerPointNumberingScheme.AlphaUpperCharacterParenR, PptCore.PowerPointNumberingScheme.AlphaUpperCharacterParenBoth },
            PdfCore.PdfLogicalListNumberFormat.LowerRoman => new[] { PptCore.PowerPointNumberingScheme.RomanLowerCharacterPeriod, PptCore.PowerPointNumberingScheme.RomanLowerCharacterParenR, PptCore.PowerPointNumberingScheme.RomanLowerCharacterParenBoth },
            _ => new[] { PptCore.PowerPointNumberingScheme.RomanUpperCharacterPeriod, PptCore.PowerPointNumberingScheme.RomanUpperCharacterParenR, PptCore.PowerPointNumberingScheme.RomanUpperCharacterParenBoth }
        };
        scheme = schemes[style];
        return true;
    }
}
