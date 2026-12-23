namespace OfficeIMO.Pdf;

internal static partial class PdfAnnotationEditor {
    /// <summary>Flattens selected supported visual annotations through a proven full rewrite.</summary>
    public static PdfAnnotationEditResult FlattenAnnotations(byte[] pdf, PdfAnnotationFlattenOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return FlattenAnnotations(pdf, options, readOptions: null, cancellationToken: cancellationToken);
    }

    /// <summary>Flattens selected supported visual annotations using explicit read limits or credentials.</summary>
    public static PdfAnnotationEditResult FlattenAnnotations(byte[] pdf, PdfAnnotationFlattenOptions? options, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken = options?.CancellationToken ?? default;
        cancellationToken.ThrowIfCancellationRequested();
        PdfMutationPlan plan = PdfMutationPlanner.RequireFullRewrite(pdf, PdfMutationOperation.ModifyAnnotations, readOptions, cancellationToken: cancellationToken);
        var undrawnText = new List<PdfTextEncodingDiagnostic>();
        byte[] output = PdfAnnotationFlattener.FlattenVisualAnnotations(
            pdf,
            options,
            readOptions,
            out PdfGeneratedOutputGrowth generatedGrowth,
            out IReadOnlyDictionary<int, int> objectNumberMap,
            out int affected,
            undrawnText);
        PdfLoadOptions outputReadOptions = PdfLoadOptions.ForGeneratedOutput(readOptions, pdf, output, generatedGrowth);
        return CreateFullRewriteResult(pdf, output, affected, plan, annotationsChanged: affected > 0, readOptions: readOptions, rewrittenReadOptions: outputReadOptions, objectNumberMap: objectNumberMap, undrawnText: undrawnText, cancellationToken: cancellationToken);
    }

}
