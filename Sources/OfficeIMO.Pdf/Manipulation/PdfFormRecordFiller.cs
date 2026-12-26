using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

/// <summary>Fills copies of one form template from a sequence of records.</summary>
internal static class PdfFormRecordFiller {
    /// <summary>Fills one copy per record, only when the caller asks for the next one.</summary>
    internal static IEnumerable<PdfFormRecordResult> Fill(byte[] template, PdfLoadOptions readOptions, IEnumerable<PdfFormDataSet> records,
        PdfFormFillerOptions options, CancellationToken cancellationToken) {
        IReadOnlyList<PdfFormField>? templateFields = null;
        int index = 0;
        foreach (PdfFormDataSet record in records) {
            cancellationToken.ThrowIfCancellationRequested();
            var report = new PdfConversionReport();
            PdfFormFillerOptions recordOptions = options.ForRecord(report);
            PdfDocument? document = null;
            Exception? error = null;
            try {
                if (record is null) throw new ArgumentException("The record is null.", nameof(records));
                templateFields ??= PdfReadDocument.Open(template, readOptions, cancellationToken).GetFormFields(cancellationToken);
                byte[] output = recordOptions.Flatten
                    ? PdfFormFiller.FillAndFlattenFields(template, record.ToFieldValues(), recordOptions, readOptions, out PdfLoadOptions outputReadOptions)
                    : PdfFormFiller.FillFields(template, record.ToFieldValues(), recordOptions, readOptions, out outputReadOptions, cancellationToken);
                ReportEmptyRequiredFields(templateFields, record, recordOptions);
                document = PdfDocument.LoadOwned(output, outputReadOptions, cancellationToken);
            } catch (Exception exception) when (exception is not OperationCanceledException) {
                error = exception;
            }

            options.AddDiagnostics(report);
            yield return new PdfFormRecordResult(index++, document, error, report.Warnings);
        }
    }

    /// <summary>Fills every record and joins the copies in record order.</summary>
    internal static PdfDocument Merge(IEnumerable<PdfFormRecordResult> results, long maxBytes, Action<PdfFormRecordResult>? onRecord, CancellationToken cancellationToken) {
        var files = new List<byte[]>();
        var readOptions = new List<PdfLoadOptions>();
        long retained = 0;
        foreach (PdfFormRecordResult result in results) {
            // The copies are kept as bytes only, without what reading them leaves in memory.
            using PdfDocument? document = result.Document;
            if (document is null && onRecord is null) {
                throw new InvalidOperationException("Record " + result.RecordIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + ": " + result.Error!.Message, result.Error);
            }
            onRecord?.Invoke(result);
            if (document is null) continue;
            byte[] bytes = document.GetBytesForOperation(cancellationToken);
            retained += bytes.Length;
            if (retained > maxBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, nameof(PdfLoadOptions.MaxInputBytes), maxBytes, retained,
                    "The filled copies together exceed the input size limit. Fill the records one at a time, or raise PdfLoadOptions.MaxInputBytes when loading the template.");
            }
            files.Add(bytes);
            readOptions.Add(document.ReadOptions);
        }

        if (files.Count == 0) throw new InvalidOperationException("No record could be filled, so there is nothing to combine.");
        var options = new PdfMergeOptions {
            // Each copy brings its own fields and link targets; later ones get new names because all copies start out the same.
            Policy = new PdfMergePolicy { Forms = PdfMergeStructureMode.Combine, NamedDestinations = PdfMergeStructureMode.Combine }
        };
        return PdfMerger.MergeResult(options, files, readOptions, cancellationToken).RequireValue();
    }

    private static void ReportEmptyRequiredFields(IReadOnlyList<PdfFormField> fields, PdfFormDataSet record, PdfFormFillerOptions options) {
        Dictionary<string, PdfFormDataField>? values = null;
        foreach (PdfFormField field in fields) {
            if (!field.IsRequired || field.Name is not { Length: > 0 } name || field.IsPushButton || field.IsSignatureField) continue;
            values ??= record.Fields.ToDictionary(static item => item.Name, StringComparer.Ordinal);
            bool keepsTemplateValue = field.IsReadOnly && options.ReadOnlyFields == PdfReadOnlyFieldHandling.Skip;
            bool isEmpty = !keepsTemplateValue && values.TryGetValue(name, out PdfFormDataField? supplied)
                ? supplied.Values.All(value => IsEmpty(field, value))
                : IsEmpty(field, field.Value);
            if (isEmpty) options.AddFieldDiagnostic("form-field-required-empty", name, "The field is required but has no value.", OfficeConversionLossKind.None);
        }
    }

    private static bool IsEmpty(PdfFormField field, string? value) =>
        string.IsNullOrEmpty(value) || field.IsButtonField && PdfButtonFieldValueResolver.IsOffValue(value!)
            // A button can have a state or export value that is spelled like "no", such as 0.
            && !field.Options.Any(option => string.Equals(option.ExportValue, value, StringComparison.Ordinal))
            && !field.Widgets.Any(widget => !string.Equals(value, "Off", StringComparison.Ordinal) && widget.NormalAppearanceStates.Contains(value!, StringComparer.Ordinal));
}
