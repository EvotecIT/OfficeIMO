using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>
    /// Adds a reusable typed component through the canonical flow engine, with optional layout constraints and position capture.
    /// </summary>
    internal PdfDocument Component(
        IPdfComponent component,
        PdfFlowOptions? options = null,
        PdfLayoutPositionCapture? capture = null) {
        Guard.NotNull(component, nameof(component));
        if (options == null && capture == null) {
            component.Compose(new PdfContentBuilder(this));
            return this;
        }

        return Flow(component.Compose, options, capture);
    }

    /// <summary>
    /// Adds a reusable page-aware component through the existing deferred-flow replay path.
    /// </summary>
    /// <remarks>
    /// The component does not introduce a separate measurement or layout engine. It is materialized
    /// by <see cref="Deferred"/> and may be invoked more than once while pagination stabilizes.
    /// </remarks>
    internal PdfDocument Component(
        IPdfContextComponent component,
        PdfFlowOptions? options = null,
        PdfLayoutPositionCapture? capture = null) {
        Guard.NotNull(component, nameof(component));
        return Deferred(
            context => content => component.Compose(content, context),
            options,
            capture);
    }

    /// <summary>Adds a nested flow group with optional constraints and position capture.</summary>
    internal PdfDocument Flow(
        Action<PdfContentBuilder> compose,
        PdfFlowOptions? options = null,
        PdfLayoutPositionCapture? capture = null) {
        Guard.NotNull(compose, nameof(compose));
        AddBlock(new FlowBlock(BuildFlowBlocks(compose), options, capture, TakeOccurrenceKey(options, compose)));
        return this;
    }

    /// <summary>Adds replayable content materialized from the live page context. Identical contexts are reused across layout stabilization passes.</summary>
    internal PdfDocument Deferred(
        Func<PdfFlowContext, Action<PdfContentBuilder>> composeFactory,
        PdfFlowOptions? options = null,
        PdfLayoutPositionCapture? capture = null) {
        Guard.NotNull(composeFactory, nameof(composeFactory));
        var generatedSectionOwner = new object();
        // Retain the owning page's options, including defaults configured after registration.
        PdfCreateOptions owningOptions = CompositionOptions;
        OfficeTextDirection? direction = _contentDirection;
        AddBlock(new FlowBlock(
            context => {
                PdfCreateOptions? previousOptions = _compositionOptions;
                _compositionOptions = owningOptions;
                try {
                    using GeneratedSectionMaterializationScope generatedSections = BeginGeneratedSectionMaterialization(generatedSectionOwner);
                    Action<PdfContentBuilder> compose = composeFactory(context)
                        ?? throw new InvalidOperationException("Deferred PDF flow factory returned null.");
                    return BuildReplayedBlocks(generatedSectionOwner, owningOptions, compose, direction);
                } finally {
                    _compositionOptions = previousOptions;
                }
            },
            options,
            capture,
            TakeOccurrenceKey(options, composeFactory)));
        return this;
    }

    private object? _occurrenceOwner;
    private Dictionary<System.Reflection.MethodInfo, int>? _occurrenceCounts;

    // A factory that runs for every page creates new blocks each time. The code that composes a shown-once,
    // skipped or repeated group identifies it, so a group that another page leaves out does not rename the rest.
    // Groups from the same code are numbered in call order.
    private object? TakeOccurrenceKey(PdfFlowOptions? options, Delegate compose) {
        if (_occurrenceOwner == null || options == null || options.Occurrence == PdfFlowOccurrence.Default) return null;
        _occurrenceCounts ??= new Dictionary<System.Reflection.MethodInfo, int>();
        _occurrenceCounts.TryGetValue(compose.Method, out int number);
        _occurrenceCounts[compose.Method] = number + 1;
        return (_occurrenceOwner, compose.Method, number);
    }

    /// <summary>Builds the blocks of a factory that can run again for another page.</summary>
    internal IReadOnlyList<IPdfBlock> BuildReplayedBlocks(object owner, PdfCreateOptions pageOptions, Action<PdfContentBuilder> compose, OfficeTextDirection? direction) {
        PdfCreateOptions? previousOptions = _compositionOptions;
        object? previousOwner = _occurrenceOwner;
        Dictionary<System.Reflection.MethodInfo, int>? previousCounts = _occurrenceCounts;
        _compositionOptions = pageOptions;
        _occurrenceOwner = owner;
        _occurrenceCounts = null;
        try {
            return WithContentDirection(direction, () => BuildFlowBlocks(compose));
        } finally {
            _occurrenceOwner = previousOwner;
            _occurrenceCounts = previousCounts;
            _compositionOptions = previousOptions;
        }
    }

    internal System.Collections.ObjectModel.ReadOnlyCollection<IPdfBlock> BuildFlowBlocks(Action<PdfContentBuilder> compose) {
        var blocks = new List<IPdfBlock>();
        using (PushBlockScope(blocks.Add)) {
            compose(new PdfContentBuilder(this));
        }

        return blocks.AsReadOnly();
    }
}
