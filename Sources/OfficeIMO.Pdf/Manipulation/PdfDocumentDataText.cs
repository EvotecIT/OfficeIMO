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
            for (int index = 0; index < values.Count; index++) {
                string value = values[index];
                // Options can share an export value, so the option the field says is selected comes first.
                PdfFormFieldOption? option = index < field.SelectedOptions.Count && string.Equals(field.SelectedOptions[index].ExportValue, value, StringComparison.Ordinal)
                    ? field.SelectedOptions[index]
                    : field.Options.FirstOrDefault(item => string.Equals(item.ExportValue, value, StringComparison.Ordinal));
                yield return Distinct(new[] { option?.DisplayText, value });
            }
        } else {
            yield return Distinct(values.Append(field.RichValuePlainText));
        }
    }

    /// <summary>
    /// Everything the form stores as a value or default, for checks that no copy of removed text remains. This includes
    /// values of parent fields that their children override, and widgets the form does not list.
    /// Text streams above the decoding limit are missing from the result and counted by <paramref name="textStreams"/>.
    /// </summary>
    internal static IReadOnlyCollection<string> GetStoredFieldTexts(PdfReadDocument document, PdfTextStreamReader textStreams, CancellationToken cancellationToken) {
        var texts = new HashSet<string>(document.GetFormFields(cancellationToken).SelectMany(GetValueTexts).SelectMany(static item => item), StringComparer.Ordinal);
        Dictionary<int, PdfIndirectObject> objects = document.Objects;
        var pending = new Stack<PdfObject>();
        if (Resolve(document.CatalogDictionary, "AcroForm") is PdfDictionary form) AddItems(Resolve(form, "Fields"));
        foreach (PdfReadPage page in document.Pages) {
            if (Resolve(page.PageDictionary, "Annots") is not PdfArray annotations) continue;
            foreach (PdfObject item in annotations.Items) {
                if (PdfObjectLookup.Resolve(objects, item) is PdfDictionary annotation && annotation.Get<PdfName>("Subtype")?.Name == "Widget") pending.Push(annotation);
            }
        }

        var visited = new HashSet<PdfDictionary>();
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            if (PdfObjectLookup.Resolve(objects, pending.Pop()) is not PdfDictionary field || !visited.Add(field)) continue;
            AddText(Resolve(field, "V"), isRich: false);
            AddText(Resolve(field, "DV"), isRich: false);
            AddText(Resolve(field, "RV"), isRich: true);
            AddItems(Resolve(field, "Kids"));
            if (Resolve(field, "Parent") is PdfDictionary parent) pending.Push(parent);
        }
        return texts;

        PdfObject? Resolve(PdfDictionary? owner, string key) => ResolveEntry(document, owner, key);

        void AddItems(PdfObject? value) {
            if (value is PdfArray items) foreach (PdfObject item in items.Items) pending.Push(item);
        }

        void AddText(PdfObject? value, bool isRich) {
            if (value is PdfArray items) {
                foreach (PdfObject item in items.Items) {
                    if (PdfObjectLookup.Resolve(objects, item) is PdfStringObj or PdfName) AddText(PdfObjectLookup.Resolve(objects, item), isRich);
                }
                return;
            }
            string? text = value switch {
                PdfStringObj item => isRich ? PdfFreeTextStyleParser.ExtractPlainText(item.Value, cancellationToken) : item.Value,
                PdfName name => name.Name,
                PdfStream stream => isRich ? textStreams.ReadRich(stream, cancellationToken).PlainText : textStreams.Read(stream, cancellationToken),
                _ => null
            };
            if (!string.IsNullOrEmpty(text)) texts.Add(text!);
        }
    }

    /// <summary>
    /// The contents and rich contents of every annotation, for the same checks. Rich contents can be a string or a stream.
    /// Text streams above the decoding limit are missing from the result and counted by <paramref name="textStreams"/>.
    /// </summary>
    internal static IReadOnlyCollection<string> GetStoredAnnotationTexts(PdfReadDocument document, PdfTextStreamReader textStreams, CancellationToken cancellationToken) {
        var texts = new HashSet<string>(StringComparer.Ordinal);
        foreach (PdfReadPage page in document.Pages) {
            foreach (string text in page.GetAnnotationsForContentSafety(cancellationToken).SelectMany(GetAnnotationTexts)) texts.Add(text);
            if (ResolveEntry(document, page.PageDictionary, "Annots") is not PdfArray annotations) continue;
            foreach (PdfObject item in annotations.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (PdfObjectLookup.Resolve(document.Objects, item) is not PdfDictionary annotation || ResolveEntry(document, annotation, "RC") is not PdfStream rich) continue;
                string? text = textStreams.ReadRich(rich, cancellationToken).PlainText;
                if (!string.IsNullOrEmpty(text)) texts.Add(text!);
            }
        }
        return texts;
    }

    private static PdfObject? ResolveEntry(PdfReadDocument document, PdfDictionary? owner, string key) =>
        owner is not null && owner.Items.TryGetValue(key, out PdfObject? value) ? PdfObjectLookup.Resolve(document.Objects, value) : null;

    private static string[] Distinct(IEnumerable<string?> texts) =>
        texts.Where(static text => !string.IsNullOrEmpty(text)).Select(static text => text!).Distinct(StringComparer.Ordinal).ToArray();
}
