namespace OfficeIMO.Opml;

/// <summary>Converts the shared document model to OPML.</summary>
public static class OpmlDocumentModelExtensions {
    /// <summary>Creates an OPML outline from the recursive portion of the shared document model.</summary>
    /// <remarks>
    /// <see cref="OpmlConversionOptions.Version"/> picks the OPML version; by default it follows the model's OPML metadata.
    /// <see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="OpmlConversionReport"/>, also when nothing was lost and before a refused loss throws.
    /// </remarks>
    public static OpmlDocument ToOpml(this OfficeDocumentModel model, OpmlConversionOptions? options = null, CancellationToken cancellationToken = default) {
        (OpmlDocument document, OpmlConversionReport report) = OpmlDocument.FromOfficeDocumentModel(model, options, cancellationToken);
        return OpmlConversionDelivery.Complete(options, document, report);
    }
}

internal static class OpmlConversionDelivery {
    internal static T Complete<T>(OpmlConversionOptions? options, T value, OpmlConversionReport report) {
        options?.OnReport?.Invoke(report);
        if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return value;
    }
}
