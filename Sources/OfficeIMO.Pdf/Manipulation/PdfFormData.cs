namespace OfficeIMO.Pdf;

/// <summary>Exports and imports AcroForm values through the shared reader and filler engines.</summary>
internal static class PdfFormData {
    /// <summary>Exports readable named fields, including multi-value choice fields.</summary>
    public static PdfFormDataSet Export(byte[] pdf, PdfLoadOptions? options = null) {
        Guard.NotNull(pdf, nameof(pdf)); PdfReadDocument document = PdfReadDocument.Open(pdf, options); var fields = new List<PdfFormDataField>();
        var exported = new Dictionary<string, IReadOnlyList<string>>(StringComparer.Ordinal);
        foreach (PdfFormField field in document.FormFields) {
            // Exporting an unreadable value as empty would clear the field on import.
            if (field.IsNoExport || field.HasUnreadableValue || string.IsNullOrEmpty(field.Name)) continue;
            IReadOnlyList<string> values = ResolveExportValues(field);
            // An export value from the field's options is text; only the state itself is a name.
            bool isButtonState = field.IsButtonField && string.Equals(values[0], field.Value, StringComparison.Ordinal);
            // Fields that share a name are one field with one value; a file where they differ is still rejected below.
            if (exported.TryGetValue(field.Name!, out IReadOnlyList<string>? earlier) && earlier.SequenceEqual(values, StringComparer.Ordinal)) continue;
            exported[field.Name!] = values;
            fields.Add(new PdfFormDataField(field.Name!, values, isButtonState));
        }
        return new PdfFormDataSet(fields);
    }
    private static IReadOnlyList<string> ResolveExportValues(PdfFormField field) {
        if (field.IsButtonField
            && !string.Equals(field.Value, "Off", StringComparison.Ordinal)
            && field.Options.Count == field.Widgets.Count) {
            for (int index = 0; index < field.Widgets.Count; index++) {
                if (string.Equals(field.Widgets[index].AppearanceState, field.Value, StringComparison.Ordinal)) {
                    return new[] { field.Options[index].ExportValue };
                }
            }
        }
        return field.Values.Count > 0 ? field.Values : new[] { field.Value ?? string.Empty };
    }
    /// <summary>Exports readable fields as XFDF.</summary>
    public static string ExportXfdf(byte[] pdf, PdfLoadOptions? options = null) => Export(pdf, options).ToXfdf();
    /// <summary>Imports typed form data through the validated full-rewrite filler.</summary>
    public static byte[] Import(byte[] pdf, PdfFormDataSet data, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return Import(pdf, data, options, readOptions: null);
    }
    internal static byte[] Import(byte[] pdf, PdfFormDataSet data, PdfFormFillerOptions? options, PdfLoadOptions? readOptions) =>
        Import(pdf, data, options, readOptions, out _);
    internal static byte[] Import(byte[] pdf, PdfFormDataSet data, PdfFormFillerOptions? options,
        PdfLoadOptions? readOptions, out PdfLoadOptions outputReadOptions) {
        Guard.NotNull(data, nameof(data));
        return PdfFormFiller.FillFields(pdf, data.ToFieldValues(), options, readOptions, out outputReadOptions);
    }
    /// <summary>Imports XFDF through the validated full-rewrite filler.</summary>
    public static byte[] ImportXfdf(byte[] pdf, string xfdf, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return ImportXfdf(pdf, xfdf, options, readOptions: null);
    }
    internal static byte[] ImportXfdf(byte[] pdf, string xfdf, PdfFormFillerOptions? options, PdfLoadOptions? readOptions) =>
        ImportXfdf(pdf, xfdf, options, readOptions, out _);
    internal static byte[] ImportXfdf(byte[] pdf, string xfdf, PdfFormFillerOptions? options,
        PdfLoadOptions? readOptions, out PdfLoadOptions outputReadOptions) {
        PdfFormFillerOptions effective = options ?? new PdfFormFillerOptions();
        PdfFormDataSet data = PdfFormDataSet.ParseXfdf(xfdf, effective);
        return Import(pdf, data, effective, readOptions, out outputReadOptions);
    }
}
