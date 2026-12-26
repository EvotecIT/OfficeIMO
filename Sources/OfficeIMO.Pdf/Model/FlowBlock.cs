namespace OfficeIMO.Pdf;

internal sealed class FlowBlock : IPdfBlock {
    private readonly IReadOnlyList<IPdfBlock>? _blocks;
    private readonly Func<PdfFlowContext, IReadOnlyList<IPdfBlock>>? _factory;

    public FlowBlock(IEnumerable<IPdfBlock> blocks, PdfFlowOptions? options, PdfLayoutPositionCapture? capture, object? occurrenceKey = null) {
        Guard.NotNull(blocks, nameof(blocks));
        _blocks = blocks.ToArray();
        Options = options?.Clone() ?? new PdfFlowOptions();
        Capture = capture;
        OccurrenceKey = occurrenceKey ?? this;
    }

    public FlowBlock(Func<PdfFlowContext, IReadOnlyList<IPdfBlock>> factory, PdfFlowOptions? options, PdfLayoutPositionCapture? capture, object? occurrenceKey = null) {
        Guard.NotNull(factory, nameof(factory));
        _factory = factory;
        Options = options?.Clone() ?? new PdfFlowOptions();
        Capture = capture;
        OccurrenceKey = occurrenceKey ?? this;
    }

    public PdfFlowOptions Options { get; }
    public PdfLayoutPositionCapture? Capture { get; }
    /// <summary>Identifies the group across occurrences. A factory that builds new blocks for every page assigns a stable key.</summary>
    public object OccurrenceKey { get; }
    public bool IsReplayable => _factory != null;
    public IReadOnlyList<IPdfBlock>? StaticBlocks => _blocks;

    public IReadOnlyList<IPdfBlock> Materialize(PdfFlowContext context) {
        return _factory?.Invoke(context) ?? _blocks!;
    }
}
