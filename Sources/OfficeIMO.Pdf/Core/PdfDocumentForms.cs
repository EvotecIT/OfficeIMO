#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

/// <summary>
/// AcroForm operations for a <see cref="PdfDocument"/>. Each edit changes the document in place.
/// </summary>
public sealed class PdfDocumentForms {
    private readonly PdfDocument _document;

    internal PdfDocumentForms(PdfDocument document) {
        _document = document;
    }

    /// <summary>Reads the fields and widgets needed to display and fill a form, without extracting page content.</summary>
    /// <remarks>Requires content-copy, form-filling, or form-authoring authorization. Reading this metadata does not authorize a mutation.</remarks>
    public PdfFormInteractionInfo GetForInteraction() {
        PdfLoadOptions options = _document.ReadOptions;
        PdfReadDocument source = _document.GetReadDocument(options);
        if (!PdfPermissionAuthorization.CanReadFormMetadata(source.Security, options.PermissionPolicy)) {
            throw new PdfPermissionDeniedException(PdfStandardPermissions.FillForms, source.Security.PasswordAuthenticationRole,
                "Reading form fields requires content-copy, form-filling, or form-authoring authorization.");
        }
        return new PdfFormInteractionInfo(source.UncheckedFormFields, source.UncheckedAcroFormXfa is not null);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillResult(IReadOnlyDictionary<string, string> fieldValues, PdfLoadOptions? options = null) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        return _document.TryMutationOperation(
            "Fill form fields",
            PdfPreflightCapability.FillSimpleFormFields,
            PdfMutationOperation.FillFormFields,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? AppendRevisionWithReadOptions(fieldValues, CreateIncrementalOptions(formOptions: null), options ?? _document.ReadOptions)
                : FillWithReadOptions(fieldValues, formOptions: null, options ?? _document.ReadOptions),
            fieldValues.Keys,
            options);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillResult(IReadOnlyDictionary<string, string> fieldValues, PdfFormFillerOptions formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        Guard.NotNull(formOptions, nameof(formOptions));
        return _document.TryMutationOperation(
            "Fill form fields",
            PdfPreflightCapability.FillSimpleFormFields,
            PdfMutationOperation.FillFormFields,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? AppendRevisionWithReadOptions(fieldValues, CreateIncrementalOptions(formOptions), readOptions ?? _document.ReadOptions)
                : FillWithReadOptions(fieldValues, formOptions, readOptions ?? _document.ReadOptions),
            fieldValues.Keys,
            readOptions, cancellationToken: formOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled, including multi-value fields, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillResult(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfLoadOptions? options = null) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        return _document.TryMutationOperation(
            "Fill form fields",
            PdfPreflightCapability.FillSimpleFormFields,
            PdfMutationOperation.FillFormFields,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? AppendRevisionWithReadOptions(fieldValues, CreateIncrementalOptions(formOptions: null), options ?? _document.ReadOptions)
                : FillWithReadOptions(fieldValues, formOptions: null, options ?? _document.ReadOptions),
            fieldValues.Keys,
            options);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled, including multi-value fields, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillResult(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfFormFillerOptions formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        Guard.NotNull(formOptions, nameof(formOptions));
        return _document.TryMutationOperation(
            "Fill form fields",
            PdfPreflightCapability.FillSimpleFormFields,
            PdfMutationOperation.FillFormFields,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? AppendRevisionWithReadOptions(fieldValues, CreateIncrementalOptions(formOptions), readOptions ?? _document.ReadOptions)
                : FillWithReadOptions(fieldValues, formOptions, readOptions ?? _document.ReadOptions),
            fieldValues.Keys,
            readOptions, cancellationToken: formOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to append a simple AcroForm field-value revision, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendRevisionResult(IReadOnlyDictionary<string, string> fieldValues, bool keepNeedAppearances = true, PdfLoadOptions? options = null) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        return _document.TryMutationOperation(
            "Append form field revision",
            PdfPreflightCapability.AppendFormFieldRevision,
            PdfMutationOperation.FillFormFields,
            _ => AppendRevisionWithReadOptions(fieldValues, CreateIncrementalOptions(keepNeedAppearances), options ?? _document.ReadOptions),
            fieldValues.Keys,
            options,
            PdfMutationExecutionPreference.RequireAppendOnly);
    }

    /// <summary>
    /// Attempts to append a simple AcroForm field-value revision, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendRevisionResult(IReadOnlyDictionary<string, string> fieldValues, PdfIncrementalFormFieldUpdateOptions? formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        return _document.TryMutationOperation(
            "Append form field revision",
            PdfPreflightCapability.AppendFormFieldRevision,
            PdfMutationOperation.FillFormFields,
            _ => AppendRevisionWithReadOptions(fieldValues, formOptions, readOptions ?? _document.ReadOptions),
            fieldValues.Keys,
            readOptions,
            PdfMutationExecutionPreference.RequireAppendOnly, cancellationToken: formOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to append a simple AcroForm field-value revision, including multi-value fields, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendRevisionResult(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, bool keepNeedAppearances = true, PdfLoadOptions? options = null) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        return _document.TryMutationOperation(
            "Append form field revision",
            PdfPreflightCapability.AppendFormFieldRevision,
            PdfMutationOperation.FillFormFields,
            _ => AppendRevisionWithReadOptions(fieldValues, CreateIncrementalOptions(keepNeedAppearances), options ?? _document.ReadOptions),
            fieldValues.Keys,
            options,
            PdfMutationExecutionPreference.RequireAppendOnly);
    }

    /// <summary>
    /// Attempts to append a simple AcroForm field-value revision, including multi-value fields, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendRevisionResult(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfIncrementalFormFieldUpdateOptions? formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        return _document.TryMutationOperation(
            "Append form field revision",
            PdfPreflightCapability.AppendFormFieldRevision,
            PdfMutationOperation.FillFormFields,
            _ => AppendRevisionWithReadOptions(fieldValues, formOptions, readOptions ?? _document.ReadOptions),
            fieldValues.Keys,
            readOptions,
            PdfMutationExecutionPreference.RequireAppendOnly, cancellationToken: formOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields flattened, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FlattenResult(PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Flatten form fields", PdfPreflightCapability.FlattenSimpleFormFields, PdfMutationOperation.FlattenFormFields, () => FlattenWithReadOptions(formOptions: null, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields flattened, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FlattenResult(PdfFormFillerOptions formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(formOptions, nameof(formOptions));
        return _document.TryMutationOperation("Flatten form fields", PdfPreflightCapability.FlattenSimpleFormFields, PdfMutationOperation.FlattenFormFields, () => FlattenWithReadOptions(formOptions, readOptions ?? _document.ReadOptions), readOptions, cancellationToken: formOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled and flattened, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillAndFlattenResult(IReadOnlyDictionary<string, string> fieldValues, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Fill and flatten form fields", PdfPreflightCapability.FillAndFlattenSimpleFormFields, PdfMutationOperation.FillAndFlattenFormFields, () => FillAndFlattenWithReadOptions(fieldValues, formOptions: null, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled and flattened, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillAndFlattenResult(IReadOnlyDictionary<string, string> fieldValues, PdfFormFillerOptions formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(formOptions, nameof(formOptions));
        return _document.TryMutationOperation("Fill and flatten form fields", PdfPreflightCapability.FillAndFlattenSimpleFormFields, PdfMutationOperation.FillAndFlattenFormFields, () => FillAndFlattenWithReadOptions(fieldValues, formOptions, readOptions ?? _document.ReadOptions), readOptions, cancellationToken: formOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled and flattened, including multi-value fields, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillAndFlattenResult(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Fill and flatten form fields", PdfPreflightCapability.FillAndFlattenSimpleFormFields, PdfMutationOperation.FillAndFlattenFormFields, () => FillAndFlattenWithReadOptions(fieldValues, formOptions: null, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with simple form fields filled and flattened, including multi-value fields, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FillAndFlattenResult(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfFormFillerOptions formOptions, PdfLoadOptions? readOptions) {
        Guard.NotNull(formOptions, nameof(formOptions));
        return _document.TryMutationOperation("Fill and flatten form fields", PdfPreflightCapability.FillAndFlattenSimpleFormFields, PdfMutationOperation.FillAndFlattenFormFields, () => FillAndFlattenWithReadOptions(fieldValues, formOptions, readOptions ?? _document.ReadOptions), readOptions, cancellationToken: formOptions.CancellationToken);
    }

    /// <summary>Fills form fields. With <see cref="PdfFormFillerOptions.Flatten"/> the filled fields are also painted into page content and removed.</summary>
    /// <param name="fieldValues">Field values by fully qualified field name.</param>
    /// <param name="options">Appearance, flattening and diagnostics settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the edit before the document changes.</param>
    public void Fill(IReadOnlyDictionary<string, string> fieldValues, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(options?.Flatten == true
            ? FillAndFlattenWithReadOptions(fieldValues, options, _document.ReadOptions)
            : FillWithReadOptions(fieldValues, options, _document.ReadOptions));
    }

    /// <summary>Fills form fields with typed values, including check boxes, radio buttons and choice lists.</summary>
    /// <param name="fieldValues">Typed field values by fully qualified field name.</param>
    /// <param name="options">Appearance, flattening and diagnostics settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the edit before the document changes.</param>
    public void Fill(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(options?.Flatten == true
            ? FillAndFlattenWithReadOptions(fieldValues, options, _document.ReadOptions)
            : FillWithReadOptions(fieldValues, options, _document.ReadOptions, cancellationToken));
    }

    /// <summary>Fills form fields as an incremental revision after the existing bytes, keeping earlier revisions and signatures intact.</summary>
    public void AppendRevision(IReadOnlyDictionary<string, string> fieldValues, PdfIncrementalFormFieldUpdateOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(AppendRevisionWithReadOptions(fieldValues, options, _document.ReadOptions));
    }

    /// <summary>Fills typed form field values as an incremental revision after the existing bytes.</summary>
    public void AppendRevision(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues, PdfIncrementalFormFieldUpdateOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(fieldValues, nameof(fieldValues));
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(AppendRevisionWithReadOptions(fieldValues, options, _document.ReadOptions, cancellationToken));
    }

    /// <summary>Paints every form field into page content and removes the fields.</summary>
    public void Flatten(PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(FlattenWithReadOptions(options, _document.ReadOptions));
    }

    /// <summary>Paints the named form fields into page content and removes them; other fields stay interactive.</summary>
    public void Flatten(IReadOnlyCollection<string> fieldNames, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(fieldNames, nameof(fieldNames));
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(FlattenWithReadOptions(fieldNames, options, _document.ReadOptions));
    }

    /// <summary>Exports readable field values as a typed data set.</summary>
    public PdfFormDataSet ExportData() => PdfFormData.Export(_document.GetBytesForOperation(), _document.ReadOptions);

    /// <summary>Exports readable field values as XFDF.</summary>
    public string ExportXfdf() => ExportData().ToXfdf();

    /// <summary>Imports form values from a data set exported by <see cref="ExportData"/>.</summary>
    public void ImportData(PdfFormDataSet data, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        var token = options?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormData.Import(input, data, options, _document.ReadOptions, out PdfLoadOptions outputReadOptions);
        _document.Adopt(AdoptFormMutation(input, output, outputReadOptions, nameof(ImportData), token));
    }

    /// <summary>Imports form values from an XFDF document.</summary>
    public void ImportXfdf(string xfdf, PdfFormFillerOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        var token = options?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormData.ImportXfdf(input, xfdf, options, _document.ReadOptions, out PdfLoadOptions outputReadOptions);
        _document.Adopt(AdoptFormMutation(input, output, outputReadOptions, nameof(ImportXfdf), token));
    }

    /// <summary>Adds, renames, removes or changes form fields and widgets in one edit.</summary>
    /// <param name="edit">Describes the field changes.</param>
    /// <param name="appearanceOptions">Appearance settings for changed fields, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the edit before the document changes.</param>
    /// <returns>The plan and validation evidence of the edit, which is already applied to this document.</returns>
    public PdfAcroFormEditResult Edit(Action<PdfAcroFormEditSession> edit, PdfFormFillerOptions? appearanceOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(edit, nameof(edit));
        appearanceOptions = PdfOperationCancellation.Bind(appearanceOptions, createWhenNull: false, cancellationToken);
        byte[] input = _document.GetBytesForOperation(cancellationToken);
        using PdfThemeColors.Scope themeColors = _document.UseThemeColors();
        PdfAcroFormEditResult result = appearanceOptions is null
            ? PdfAcroFormEditor.Edit(input, edit, _document.ReadOptions, cancellationToken: cancellationToken)
            : PdfAcroFormEditor.Edit(input, edit, _document.ReadOptions, appearanceOptions, cancellationToken: cancellationToken);
        _document.AdoptBytes(input, result.PdfBytes, result.EditReadOptions, nameof(Edit), cancellationToken);
        return result;
    }

    /// <summary>Proposes fields from static page outlines and labels without changing the document.</summary>
    public PdfStaticFormRecognitionReport RecognizeStaticLayout(
        PdfStaticFormRecognitionOptions? options = null,
        IReadOnlyList<PdfStaticFormTextEvidence>? ocrText = null,
        CancellationToken cancellationToken = default) =>
        PdfStaticFormRecognizer.Analyze(_document, options, ocrText, cancellationToken);

    private static PdfIncrementalFormFieldUpdateOptions CreateIncrementalOptions(PdfFormFillerOptions? formOptions) {
        if (formOptions?.HasAppearanceFontFamily == true || formOptions?.HasAppearanceFontFallbacks == true) {
            throw new NotSupportedException("Append-only form updates cannot yet embed custom appearance fonts. Use the default appearance policy or a PDF that permits full rewrite.");
        }

        return new PdfIncrementalFormFieldUpdateOptions {
            KeepNeedAppearances = formOptions?.KeepNeedAppearances ?? false,
            GenerateAppearanceStreams = true,
            CancellationToken = formOptions?.CancellationToken ?? default
        };
    }

    private static PdfIncrementalFormFieldUpdateOptions CreateIncrementalOptions(bool keepNeedAppearances) => new PdfIncrementalFormFieldUpdateOptions {
        KeepNeedAppearances = keepNeedAppearances,
        GenerateAppearanceStreams = !keepNeedAppearances
    };

    private PdfDocument FillWithReadOptions(IReadOnlyDictionary<string, string> fieldValues,
        PdfFormFillerOptions? formOptions, PdfLoadOptions? readOptions) {
        var token = formOptions?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormFiller.FillFields(input, fieldValues, formOptions, readOptions, out PdfLoadOptions outputReadOptions);
        return AdoptFormMutation(input, output, outputReadOptions, "Fill", token);
    }

    /// <summary>Fills reviewed values through the canonical mutation and readback owners with cooperative cancellation.</summary>
    internal PdfDocument FillWithReadOptions(IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues,
        PdfFormFillerOptions? formOptions, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) {
        using var linkedCancellation = PdfFormFiller.LinkCancellation(formOptions?.CancellationToken ?? default, ref cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(cancellationToken);
        byte[] output = PdfFormFiller.FillFields(input, fieldValues, formOptions, readOptions, out PdfLoadOptions outputReadOptions, cancellationToken);
        return AdoptFormMutation(input, output, outputReadOptions, "Fill", cancellationToken);
    }

    private PdfDocument FlattenWithReadOptions(PdfFormFillerOptions? formOptions, PdfLoadOptions? readOptions) {
        var token = formOptions?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormFiller.FlattenFields(input, formOptions, readOptions, out PdfLoadOptions outputReadOptions, token);
        return AdoptFormMutation(input, output, outputReadOptions, "Flatten", token);
    }

    private PdfDocument FlattenWithReadOptions(IReadOnlyCollection<string> fieldNames,
        PdfFormFillerOptions? formOptions, PdfLoadOptions? readOptions) {
        var token = formOptions?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormFiller.FlattenFields(input, fieldNames, formOptions, readOptions, out PdfLoadOptions outputReadOptions);
        return AdoptFormMutation(input, output, outputReadOptions, "Flatten", token);
    }

    private PdfDocument AdoptFormMutation(byte[] input, byte[] output, PdfLoadOptions outputReadOptions,
        string operationName, System.Threading.CancellationToken token) =>
        _document.WithBytes(input, output, outputReadOptions, operationName: operationName, cancellationToken: token);

    private PdfDocument FillAndFlattenWithReadOptions(
        IReadOnlyDictionary<string, string> fieldValues,
        PdfFormFillerOptions? formOptions,
        PdfLoadOptions? readOptions) {
        var token = formOptions?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormFiller.FillAndFlattenFields(input, fieldValues, formOptions, readOptions, out PdfLoadOptions outputReadOptions);
        return AdoptFormMutation(input, output, outputReadOptions, "FillAndFlatten", token);
    }

    private PdfDocument FillAndFlattenWithReadOptions(
        IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues,
        PdfFormFillerOptions? formOptions,
        PdfLoadOptions? readOptions) {
        var token = formOptions?.CancellationToken ?? default;
        token.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(token);
        byte[] output = PdfFormFiller.FillAndFlattenFields(input, fieldValues, formOptions, readOptions, out PdfLoadOptions outputReadOptions);
        return AdoptFormMutation(input, output, outputReadOptions, "FillAndFlatten", token);
    }

    private PdfDocument AppendRevisionWithReadOptions(
        IReadOnlyDictionary<string, string> fieldValues,
        PdfIncrementalFormFieldUpdateOptions? formOptions,
        PdfLoadOptions? readOptions) => _document.ApplyMutation(
            input => PdfIncrementalUpdater.UpdateFormFields(input, fieldValues, formOptions, readOptions),
            readOptions,
            operationName: "AppendRevision",
            cancellationToken: formOptions?.CancellationToken ?? default);

    /// <summary>Appends reviewed values through the canonical mutation and readback owners with cooperative cancellation.</summary>
    internal PdfDocument AppendRevisionWithReadOptions(
        IReadOnlyDictionary<string, PdfFormFieldValue> fieldValues,
        PdfIncrementalFormFieldUpdateOptions? formOptions,
        PdfLoadOptions? readOptions,
        CancellationToken cancellationToken = default) {
        using var linkedCancellation = PdfFormFiller.LinkCancellation(formOptions?.CancellationToken ?? default, ref cancellationToken);
        return _document.ApplyMutation(
            input => PdfIncrementalUpdater.UpdateFormFields(input, fieldValues, formOptions, readOptions, cancellationToken),
            readOptions,
            operationName: "AppendRevision",
            cancellationToken);
    }
}
