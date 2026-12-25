namespace OfficeIMO.Pdf;

/// <summary>Reads the text a document holds beside its page content: annotation contents and form field values.</summary>
internal static class PdfDocumentDataText {
    /// <summary>The spellings of an annotation's text. The plain contents come first; rich contents normally repeat them.</summary>
    internal static IEnumerable<string> GetAnnotationTexts(PdfAnnotation annotation) =>
        Distinct(new[] { annotation.Contents, annotation.RichContentsPlainText });

    /// <summary>The texts of a field value. Each item lists the spellings of one value, the one shown to people first.</summary>
    internal static IEnumerable<IReadOnlyList<string>> GetValueTexts(PdfFormField field) {
        if (!field.IsTextField && !field.IsChoiceField) yield break;
        IReadOnlyList<string> values = field.Values.Count > 0 ? field.Values : new[] { field.Value ?? string.Empty };
        if (field.IsChoiceField) {
            foreach (string value in values) {
                PdfFormFieldOption? option = field.Options.FirstOrDefault(item => string.Equals(item.ExportValue, value, StringComparison.Ordinal));
                yield return Distinct(new[] { option?.DisplayText, value });
            }
        } else {
            yield return Distinct(values.Append(field.RichValuePlainText));
        }
    }

    /// <summary>Everything a field stores as a value or default, for checks that no copy of removed text remains.</summary>
    internal static IEnumerable<string> GetStoredTexts(PdfFormField field) =>
        GetValueTexts(field).SelectMany(static texts => texts)
            .Concat(Distinct(field.Values.Concat(field.DefaultValues).Append(field.Value).Append(field.DefaultValue).Append(field.RichValuePlainText)));

    private static string[] Distinct(IEnumerable<string?> texts) =>
        texts.Where(static text => !string.IsNullOrEmpty(text)).Select(static text => text!).Distinct(StringComparer.Ordinal).ToArray();
}
