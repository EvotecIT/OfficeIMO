namespace OfficeIMO.DocBook;

/// <summary>Converts the shared document model to DocBook.</summary>
public static class DocBookDocumentModelExtensions {
    /// <summary>Creates a DocBook article or book from the shared recursive common structure.</summary>
    /// <remarks>
    /// <see cref="DocBookConversionOptions.Kind"/> and <see cref="DocBookConversionOptions.Profile"/> pick the output; by default they follow the model's DocBook metadata.
    /// <see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="DocBookConversionReport"/>, also when nothing was lost and before a refused loss throws.
    /// </remarks>
    public static DocBookDocument ToDocBook(this OfficeDocumentModel model, DocBookConversionOptions? options = null, CancellationToken cancellationToken = default) {
        (DocBookDocument document, DocBookConversionReport report) = DocBookDocument.FromOfficeDocumentModel(model, options, cancellationToken);
        return DocBookConversionDelivery.Complete(options, document, report);
    }
}

internal static class DocBookConversionDelivery {
    internal static T Complete<T>(DocBookConversionOptions? options, T value, DocBookConversionReport report) {
        options?.OnReport?.Invoke(report);
        if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return value;
    }
}
