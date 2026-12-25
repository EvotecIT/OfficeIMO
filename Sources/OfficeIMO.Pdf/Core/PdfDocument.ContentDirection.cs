using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    private OfficeTextDirection? _contentDirection;

    /// <summary>Whether blocks added now are laid out from right to left.</summary>
    private bool FlowsRightToLeft =>
        (_contentDirection ?? CompositionOptions.ContentDirection) == OfficeTextDirection.RightToLeft;

    /// <summary>Runs <paramref name="build"/> with another content direction; null keeps the current one.</summary>
    private T WithContentDirection<T>(OfficeTextDirection? direction, Func<T> build) {
        OfficeTextDirection? previous = _contentDirection;
        if (direction.HasValue) _contentDirection = direction;
        try {
            return build();
        } finally {
            _contentDirection = previous;
        }
    }

    /// <summary>Resolves Start and End for the current content direction. Left, Center and Right are physical.</summary>
    private OfficeAlignment Directed(OfficeAlignment alignment) => FlowsRightToLeft ? MirrorLogical(alignment) : alignment;

    internal static OfficeAlignment MirrorLogical(OfficeAlignment alignment) => alignment switch {
        OfficeAlignment.Start => OfficeAlignment.Right,
        OfficeAlignment.End => OfficeAlignment.Left,
        _ => alignment
    };

    /// <summary>A box style sets its alignment for the current content direction; the caller's style is not changed.</summary>
    private PdfPanelStyle? Directed(PdfPanelStyle? style) {
        if (style == null || !FlowsRightToLeft) return style;
        PdfPanelStyle directed = style.Clone();
        directed.Alignment = MirrorLogical(style.LogicalAlignment);
        return directed;
    }

    /// <summary>Marks a block that lays itself out in the current content direction.</summary>
    private IPdfBlock DirectBlock(IPdfBlock block) {
        if (!FlowsRightToLeft) return block;
        switch (block) {
            case RichParagraphBlock paragraph:
                return DirectParagraph(paragraph);
            case HeadingBlock heading:
                heading.IsRightToLeft = true;
                return heading;
            case PdfListBlock list:
                list.IsRightToLeft = true;
                return list;
            case RowBlock row:
                row.IsRightToLeft = true;
                return row;
            case MultiColumnBlock columns:
                columns.IsRightToLeft = true;
                return columns;
            case SectionBlock section:
                section.IsRightToLeft = true;
                return section;
            case TableOfContentsBlock contents:
                contents.IsRightToLeft = true;
                return contents;
            case DeferredTableBlock table:
                table.IsRightToLeft = true;
                return table;
            case TableBlock table:
                PdfTableStyle style = table.Style ?? CompositionOptions.DefaultTableStyleSnapshot ?? PdfTableStyles.Light();
                return table.ToRightToLeft(style);
            default:
                return block;
        }
    }

    private RichParagraphBlock DirectParagraph(RichParagraphBlock paragraph) {
        if (paragraph.Source?.BaseDirection == OfficeTextDirection.LeftToRight) return paragraph;
        PdfParagraphStyle? style = paragraph.Style ?? CompositionOptions.DefaultParagraphStyleSnapshot;
        if (style != null) {
            style = style.Clone();
            style.IndentsFromRight = true;
        }
        return paragraph.WithStyle(style).InheritRightToLeft();
    }
}
