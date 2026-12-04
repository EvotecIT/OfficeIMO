namespace OfficeIMO.Pdf;

internal static class PdfPageGraphicsEffectTimelineParser {
    public static IReadOnlyList<PdfPageDrawingEffectTransition> Parse(
        PdfContentSource content,
        IReadOnlyDictionary<string, PdfPageGraphicsStateResource>? graphicsStates,
        PdfPageDrawingEffect initialEffect,
        Matrix2D initialTransform,
        PdfContentOrderKey? contentOrderPrefix = null,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        int maxOperations = PdfReadLimits.DefaultMaxContentOperations,
        int maxNestingDepth = PdfReadLimits.DefaultMaxContentNestingDepth,
        int maxOperands = PdfReadLimits.DefaultMaxContentOperands,
        Func<string, int>? inlineImageComponentCount = null,
        Func<PdfArray, int>? inlineImageArrayComponentCount = null,
        int maxGraphicsStateDepth = PdfReadLimits.DefaultMaxGraphicsStateDepth,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (content.IsNullOrEmpty) {
            return Array.Empty<PdfPageDrawingEffectTransition>();
        }
        // The effect changes only through a gs operator naming a resource that sets an effect, or through ri; q and Q
        // alone restore states equal to the initial one. Without either, the timeline is empty.
        if (!AnySetsEffect(graphicsStates) && content.IndexOf("ri") < 0) {
            return Array.Empty<PdfPageDrawingEffectTransition>();
        }

        var transitions = new List<PdfPageDrawingEffectTransition>();
        var stack = new Stack<(PdfPageDrawingEffect Effect, Matrix2D Transform)>();
        PdfPageDrawingEffect state = initialEffect;
        Matrix2D transform = initialTransform;
        PdfContentStreamInterpreter.Interpret(
            content,
            maxOperations,
            operation => {
                cancellationToken.ThrowIfCancellationRequested();
                double paintOrder = paintOrderBase +
                    ((operation.OperatorOffset + paintOrderOffset) * paintOrderScale);
                PdfContentOrderKey? contentOrderKey = contentOrderPrefix?.Append(operation.OperatorOffset);
                switch (operation.Name) {
                    case "q":
                        stack.Push((state, transform));
                        break;
                    case "Q":
                        (PdfPageDrawingEffect Effect, Matrix2D Transform) restored = stack.Count > 0
                            ? stack.Pop()
                            : (initialEffect, initialTransform);
                        transform = restored.Transform;
                        ApplyState(restored.Effect, paintOrder, contentOrderKey);
                        break;
                    case "cm":
                        if (HasExactFiniteNumbers(operation.Operands, 6)) {
                            const int start = 0;
                            var matrix = new Matrix2D(
                                NumberAt(operation.Operands, start),
                                NumberAt(operation.Operands, start + 1),
                                NumberAt(operation.Operands, start + 2),
                                NumberAt(operation.Operands, start + 3),
                                NumberAt(operation.Operands, start + 4),
                                NumberAt(operation.Operands, start + 5));
                            transform = Matrix2D.Multiply(transform, matrix);
                        }
                        break;
                    case "gs":
                        string? resourceName = operation.Operands.Count == 0
                            ? null
                            : operation.Operands[operation.Operands.Count - 1] as string;
                        if (resourceName is not null &&
                            graphicsStates is not null &&
                            graphicsStates.TryGetValue(resourceName, out PdfPageGraphicsStateResource resource)) {
                            PdfPageDrawingEffect updated = state.Apply(resource);
                            if (resource.HasSoftMask && updated.SoftMask != null) {
                                updated = updated.WithSoftMaskTransform(transform);
                            }
                            ApplyState(updated, paintOrder, contentOrderKey);
                        }
                        break;
                    case "ri":
                        if (operation.Operands.Count == 1 && operation.Operands[0] is string renderingIntentName) {
                            ApplyState(state.WithRenderingIntent(PdfRenderingIntentResolver.FromName(renderingIntentName)), paintOrder, contentOrderKey);
                        }
                        break;
                }
            },
            inlineImageComponentCount: inlineImageComponentCount,
            maxNestingDepth: maxNestingDepth,
            maxOperands: maxOperands,
            inlineImageArrayComponentCount: inlineImageArrayComponentCount,
            operandBuffer: new PdfContentOperands(),
            maxGraphicsStateDepth: maxGraphicsStateDepth,
            replayGeometry: true);
        return transitions.Count == 0
            ? Array.Empty<PdfPageDrawingEffectTransition>()
            : transitions.AsReadOnly();

        void ApplyState(PdfPageDrawingEffect updated, double paintOrder, PdfContentOrderKey? contentOrderKey) {
            if (SameEffect(state, updated)) {
                return;
            }

            state = updated;
            transitions.Add(new PdfPageDrawingEffectTransition(paintOrder, state, contentOrderKey));
        }
    }

    /// <summary>
    /// Whether applying any of the resources can change a drawing effect. One without a blend mode, soft mask,
    /// rendering intent or unsupported entry gives back an equal effect (see <see cref="SameEffect"/>).
    /// </summary>
    private static bool AnySetsEffect(IReadOnlyDictionary<string, PdfPageGraphicsStateResource>? graphicsStates) {
        if (graphicsStates is null) return false;
        foreach (KeyValuePair<string, PdfPageGraphicsStateResource> entry in graphicsStates) {
            PdfPageGraphicsStateResource resource = entry.Value;
            if (resource.BlendMode.HasValue || resource.SoftMaskEnabled.HasValue || resource.RenderingIntent.HasValue ||
                resource.HasUnsupportedEntries || resource.HasUnsupportedBlendMode || resource.HasUnsupportedSoftMask) return true;
        }
        return false;
    }

    private static double NumberAt(IReadOnlyList<object> operands, int index) =>
        operands[index] is double value ? value : 0D;

    private static bool HasExactFiniteNumbers(IReadOnlyList<object> operands, int count) {
        if (operands.Count != count) return false;
        for (int index = 0; index < count; index++) {
            if (operands[index] is not double value || double.IsNaN(value) || double.IsInfinity(value)) return false;
        }
        return true;
    }

    private static bool SameEffect(PdfPageDrawingEffect left, PdfPageDrawingEffect right) =>
        left.BlendMode == right.BlendMode &&
        ReferenceEquals(left.SoftMask, right.SoftMask) &&
        left.HasBlendMode == right.HasBlendMode &&
        left.HasSoftMask == right.HasSoftMask &&
        left.HasUnresolvedSoftMask == right.HasUnresolvedSoftMask &&
        left.HasUnsupportedGraphicsState == right.HasUnsupportedGraphicsState &&
        Nullable.Equals(left.SoftMaskTransform, right.SoftMaskTransform) &&
        left.RenderingIntent == right.RenderingIntent &&
        left.HasRenderingIntent == right.HasRenderingIntent;
}
