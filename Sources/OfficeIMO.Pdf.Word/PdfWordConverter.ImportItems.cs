using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        private static double GetImageSortY(PdfCore.PdfLogicalImage image) {
            if (image.PlacedY.HasValue || image.PlacedHeight.HasValue) {
                return image.PlacedY.GetValueOrDefault() + image.PlacedHeight.GetValueOrDefault();
            }

            return 0D;
        }

        private sealed class ImportItem {
            private ImportItem(ImportItemKind kind, double y, int sequence, int? readingOrderIndex) {
                Kind = kind;
                Y = y;
                Sequence = sequence;
                ReadingOrderIndex = readingOrderIndex;
            }

            public ImportItemKind Kind { get; }
            public double Y { get; }
            public int Sequence { get; }
            public int? ReadingOrderIndex { get; }
            public PdfCore.PdfLogicalHeading? Heading { get; private set; }
            public PdfCore.PdfLogicalParagraph? Paragraph { get; private set; }
            public PdfCore.PdfLogicalTextBlock? TextBlock { get; private set; }
            public PdfCore.PdfLogicalListItem? ListItem { get; private set; }
            public PdfCore.PdfLogicalTableExtraction? TableExtraction { get; private set; }
            public PdfCore.PdfLogicalImage? Image { get; private set; }
            public PdfCore.PdfImagePlacement? ImagePlacement { get; private set; }
            public PdfCore.PdfLogicalFormWidget? FormWidget { get; private set; }
            public PdfCore.PdfLogicalLinkAnnotation? Link { get; private set; }

            /// <summary>Whether the picture in the document carries <see cref="Link"/>.</summary>
            public bool IsPictureLinked { get; set; }
            public string? LinkText { get; private set; }

            /// <summary>Source lines of a heading, paragraph or text block; none for other content.</summary>
            public IReadOnlyList<PdfCore.PdfLogicalTextBlock> Lines { get; private set; } = Array.Empty<PdfCore.PdfLogicalTextBlock>();

            /// <summary>Where the item is on the page as seen; null when the PDF doesn't place it.</summary>
            public ItemBounds? Bounds { get; set; }

            /// <summary>The text is centred on the page or in its column.</summary>
            public bool IsCentered { get; set; }

            /// <summary>The item is wider than the text column it was read in and stands outside the columns.</summary>
            public bool SpansColumns { get; set; }

            /// <summary>Footnotes whose marks stand in this text.</summary>
            public List<SourceFootnote> Footnotes { get; } = new List<SourceFootnote>();

            /// <summary>The joined lines, split where the style changes and where link annotations begin and end.</summary>
            public IReadOnlyList<PdfCore.PdfLogicalInlineSegment> Segments { get; private set; } = Array.Empty<PdfCore.PdfLogicalInlineSegment>();

            /// <summary>Links drawn over the cells of a table, with the words they cover.</summary>
            public IReadOnlyList<TableLink> TableLinks { get; private set; } = Array.Empty<TableLink>();

            // How the lines at the places where paragraphs were put together go on.
            private readonly Dictionary<int, PdfCore.PdfLineJoin> _joins = new Dictionary<int, PdfCore.PdfLineJoin>();

            /// <summary>The place in the joined text where the line after this one begins, counted from the start of this line.</summary>
            public int GetJoinedLength(int lineIndex) {
                PdfCore.PdfLogicalTextBlock line = Lines[lineIndex];
                PdfCore.PdfLineJoin join = _joins.TryGetValue(lineIndex, out PdfCore.PdfLineJoin joined) ? joined : line.NextLine;
                return line.Text.Length + (join == PdfCore.PdfLineJoin.Space ? 1 : join == PdfCore.PdfLineJoin.Word ? -1 : 0);
            }

            /// <summary>Continues this paragraph with the text of another one.</summary>
            public void Append(ImportItem next, PdfCore.PdfLineBreakWords? words) {
                PdfCore.PdfLineJoin join = words?.GetJoin(Lines[Lines.Count - 1].Text, next.Lines[0].Text) ?? PdfCore.PdfLineJoin.Space;
                var segments = new List<PdfCore.PdfLogicalInlineSegment>(Segments);
                PdfCore.PdfLogicalInlineText.JoinSegments(segments, join, link: null);
                foreach (KeyValuePair<int, PdfCore.PdfLineJoin> later in next._joins) _joins[Lines.Count + later.Key] = later.Value;
                _joins[Lines.Count - 1] = join;
                int length = segments.Sum(static segment => segment.Text.Length);
                // The mark can stand after a hyphen that is gone now.
                foreach (SourceFootnote note in Footnotes) note.AnchorOffset = Math.Min(note.AnchorOffset, length);
                foreach (SourceFootnote note in next.Footnotes) {
                    note.AnchorOffset += length;
                    Footnotes.Add(note);
                }
                segments.AddRange(next.Segments);
                Segments = segments;
                Lines = Lines.Concat(next.Lines).ToArray();
                if (Bounds is ItemBounds own && next.Bounds is ItemBounds other) {
                    Bounds = new ItemBounds(Math.Min(own.Left, other.Left), Math.Min(own.Top, other.Top), Math.Max(own.Right, other.Right), Math.Max(own.Bottom, other.Bottom));
                }
            }

            public static ImportItem ForHeading(PdfCore.PdfLogicalHeading heading, double y, int sequence, int? readingOrderIndex, IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments) =>
                new ImportItem(ImportItemKind.Heading, y, sequence, readingOrderIndex) { Heading = heading, Lines = heading.Lines, Segments = segments };

            public static ImportItem ForParagraph(PdfCore.PdfLogicalParagraph paragraph, double y, int sequence, int? readingOrderIndex, IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments) =>
                new ImportItem(ImportItemKind.Paragraph, y, sequence, readingOrderIndex) { Paragraph = paragraph, Lines = paragraph.Lines, Segments = segments };

            public static ImportItem ForTextBlock(PdfCore.PdfLogicalTextBlock block, double y, int sequence, int? readingOrderIndex, IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments) =>
                new ImportItem(ImportItemKind.TextBlock, y, sequence, readingOrderIndex) { TextBlock = block, Lines = new[] { block }, Segments = segments };

            public static ImportItem ForListItem(PdfCore.PdfLogicalListItem listItem, double y, int sequence, int? readingOrderIndex, IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments) =>
                new ImportItem(ImportItemKind.ListItem, y, sequence, readingOrderIndex) { ListItem = listItem, Segments = segments };

            public static ImportItem ForTable(PdfCore.PdfLogicalTableExtraction table, double y, int sequence, int? readingOrderIndex, IReadOnlyList<TableLink> links) =>
                new ImportItem(ImportItemKind.Table, y, sequence, readingOrderIndex) { TableExtraction = table, TableLinks = links };

            public static ImportItem ForImage(PdfCore.PdfLogicalImage image, PdfCore.PdfImagePlacement? placement, double y, int sequence, int? readingOrderIndex, PdfCore.PdfLogicalLinkAnnotation? link = null) =>
                new ImportItem(ImportItemKind.Image, y, sequence, readingOrderIndex) { Image = image, ImagePlacement = placement, Link = link };

            public static ImportItem ForFormWidget(PdfCore.PdfLogicalFormWidget widget, double y, int sequence, int? readingOrderIndex) =>
                new ImportItem(ImportItemKind.FormWidget, y, sequence, readingOrderIndex) { FormWidget = widget };

            public PdfCore.PdfLogicalVectorFigure? Figure { get; private set; }

            public static ImportItem ForFigure(PdfCore.PdfLogicalVectorFigure figure, double y, int sequence, int? readingOrderIndex) =>
                new ImportItem(ImportItemKind.Figure, y, sequence, readingOrderIndex) {
                    Figure = figure,
                    Bounds = new ItemBounds(figure.Left, figure.Top, figure.Left + figure.Width, figure.Top + figure.Height)
                };

            public static ImportItem ForLink(PdfCore.PdfLogicalLinkAnnotation link, double y, int sequence, int? readingOrderIndex, string? linkText) =>
                new ImportItem(ImportItemKind.Link, y, sequence, readingOrderIndex) { Link = link, LinkText = linkText };
        }

        /// <summary>A rectangle on the page as seen, measured from its top left corner.</summary>
        private readonly record struct ItemBounds(double Left, double Top, double Right, double Bottom);

        /// <summary>A link over the words of a table, and the source cell it lies on when the read knows where the cells stand.</summary>
        private sealed record TableLink(PdfCore.PdfLogicalLinkAnnotation Link, string Text, (int Row, int Column)? Cell);

        private enum ImportItemKind {
            Heading,
            Paragraph,
            TextBlock,
            ListItem,
            Table,
            Image,
            FormWidget,
            Link,
            Figure
        }
    }
}
