using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    internal void AddColumnBreak() => AddBlock(new ColumnBreakBlock());

    /// <summary>Flows common block content across equal-width columns in reading order.</summary>
    internal PdfDocument Columns(Action<PdfContentBuilder> compose, PdfMultiColumnOptions? options = null) {
        Guard.NotNull(compose, nameof(compose));
        AddBlock(new MultiColumnBlock(BuildFlowBlocks(compose), options));
        return this;
    }

    /// <summary>Groups common flow blocks inside a padded, styled, one-page container.</summary>
    internal PdfDocument Container(Action<PdfContentBuilder> compose, PdfPanelStyle? style = null) {
        Guard.NotNull(compose, nameof(compose));
        AddBlock(new ContainerBlock(BuildFlowBlocks(compose), Directed(style)));
        return this;
    }

    internal void AddElement(
        Action<PdfContentBuilder> compose,
        PdfPanelStyle? style,
        PdfSemanticRole? semanticRole,
        string? alternativeText,
        double rotation = 0D,
        double scale = 1D,
        double? minimumFitScale = null,
        OfficeTextDirection? contentDirection = null) {
        Guard.NotNull(compose, nameof(compose));
        System.Collections.Generic.IReadOnlyList<IPdfBlock> blocks = WithContentDirection(contentDirection, () => BuildFlowBlocks(compose));
        style = Directed(style);
        bool transformed = rotation != 0D || scale != 1D || minimumFitScale.HasValue;
        // Repeated content needs a fragment that knows where the element continues, even without decoration.
        if (style == null && !transformed && blocks.Any(ContainsOwnRepeat)) style = PdfElementBuilder.CreatePlainStyle();

        if (style == null && !semanticRole.HasValue && !transformed) {
            foreach (IPdfBlock block in blocks) {
                // Already added once, inside this element and in its own direction.
                CurrentBlockSink(block);
            }

            return;
        }

        IPdfBlock element = transformed ? CreateTransform(blocks, style, rotation, scale, minimumFitScale)
            : style == null ? new FlowBlock(blocks, options: null, capture: null)
            : new ContainerBlock(blocks, style);
        if (semanticRole.HasValue) {
            element = new SemanticBlock(semanticRole.Value, new[] { element }, alternativeText);
        }

        AddBlock(element);
    }

    /// <summary>Decoration and padding turn with the content; outer spacing, alignment and keeps apply to the transformed box.</summary>
    private TransformBlock CreateTransform(System.Collections.Generic.IReadOnlyList<IPdfBlock> blocks, PdfPanelStyle? style,
        double rotation, double scale, double? minimumFitScale) {
        PdfPanelStyle outer = style ?? PdfElementBuilder.CreatePlainStyle();
        PdfPanelStyle inner = outer.Clone();
        inner.MaxWidth = null;
        inner.Alignment = OfficeAlignment.Left;
        inner.SpacingBefore = inner.SpacingAfter = OfficeLength.Zero;
        inner.KeepTogether = inner.KeepWithNext = false;
        return new TransformBlock(new[] { new ContainerBlock(CollapseTrailingPanelSpacing(blocks), inner) },
            rotation, scale, minimumFitScale, outer);
    }

    private static bool ContainsOwnRepeat(IPdfBlock block) => block switch {
        FlowBlock { Options.Occurrence: PdfFlowOccurrence.Repeat } => true,
        FlowBlock { StaticBlocks: { } blocks } => blocks.Any(ContainsOwnRepeat),
        SemanticBlock semantic => semantic.Blocks.Any(ContainsOwnRepeat),
        LayerBlock layer => layer.Blocks.Any(ContainsOwnRepeat),
        _ => false
    };
}
