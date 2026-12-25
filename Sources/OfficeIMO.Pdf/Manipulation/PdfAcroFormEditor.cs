namespace OfficeIMO.Pdf;

/// <summary>Creates and transactionally edits AcroForm fields in existing PDFs.</summary>
internal static partial class PdfAcroFormEditor {
    /// <summary>Applies field-tree, widget, calculation-order, tab-order, and selective-flatten edits as one validated full rewrite.</summary>
    public static PdfAcroFormEditResult Edit(byte[] pdf, Action<PdfAcroFormEditSession> edit, PdfLoadOptions? readOptions = null,
        PdfFormFillerOptions? appearanceOptions = null, CancellationToken cancellationToken = default) {
        appearanceOptions = PdfOperationCancellation.Bind(appearanceOptions, createWhenNull: false, cancellationToken);
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(edit, nameof(edit));
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadDocument source = PdfReadDocument.Open(pdf, readOptions, cancellationToken);
        if (source.UncheckedAcroFormXfa is not null) throw new NotSupportedException("Transactional AcroForm editing does not modify XFA packets. Remove or convert XFA before editing the AcroForm field tree.");

        var session = new PdfAcroFormEditSession(source.ReadOptions.Limits);
        edit(session);
        cancellationToken.ThrowIfCancellationRequested();
        if (session.Commands.Count == 0) throw new ArgumentException("At least one AcroForm edit command is required.", nameof(edit));
        ValidatePlannedWidgetJavaScriptBudget(source, session.Commands);
        string[] fieldNames = session.Commands.SelectMany(GetCommandFieldNames).Distinct(StringComparer.Ordinal).ToArray();
        PdfMutationPlan plan = PdfMutationPlanner.RequireFullRewriteDocument(pdf, PdfMutationOperation.ModifyAcroForm,
            source, readOptions, fieldNames, cancellationToken).Plan;

        PdfFlattenedContentGrowth.ValidateSourceAppearances(source, cancellationToken);
        PdfGeneratedOutputGrowth generatedGrowth = default;
        var refillValues = new Dictionary<string, string>(StringComparer.Ordinal);
        var flattenNames = new List<string>();
        var operations = new List<string>(session.Commands.Count);
        int[] pageObjectNumbers = source.Pages.Select(static page => page.ObjectNumber).ToArray();
        PdfFileVersion writtenVersion = default;
        byte[] output = PdfDocumentObjectGraphRewriter.Rewrite(pdf, readOptions, null, (objects, security) => {
            int firstGeneratedObject = objects.Keys.Max() + 1;
            ApplyCommands(objects, security, pageObjectNumbers, session.Commands, refillValues, flattenNames, operations,
                appearanceOptions, source.ReadOptions.Limits, cancellationToken);
            generatedGrowth = PdfFormFiller.GetFilledAppearanceGrowth(objects, firstGeneratedObject, cancellationToken);
            return security.InfoObjectNumber.HasValue && objects.ContainsKey(security.InfoObjectNumber.Value) ? security.InfoObjectNumber : null;
        }, cancellationToken: cancellationToken, getGeneratedOutputGrowth: () => generatedGrowth, captureFileVersion: version => writtenVersion = version);

        PdfLoadOptions savedReadOptions = PdfLoadOptions.ForGeneratedOutput(source.ReadOptions, pdf, output, generatedGrowth);
        _ = PdfReadDocument.Open(output, savedReadOptions, cancellationToken).FormWidgetJavaScriptCount;
        if (refillValues.Count > 0) {
            PdfReadDocument rewrittenDocument = PdfReadDocument.Open(output, savedReadOptions, cancellationToken);
            IReadOnlyDictionary<string, PdfFormField> rewrittenFields =
                PdfInspector.Inspect(output, rewrittenDocument, cancellationToken).FormFieldsByName;
            foreach (string fieldName in refillValues.Keys.ToArray()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (rewrittenFields.TryGetValue(fieldName, out PdfFormField? field) && field.IsPushButton) {
                    refillValues.Remove(fieldName);
                }
            }
        }
        if (refillValues.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            output = PdfFormFiller.FillFieldsWithinPlannedRewrite(output, ToFieldValues(refillValues), appearanceOptions,
                savedReadOptions, out savedReadOptions, cancellationToken);
        }
        if (flattenNames.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            output = PdfFormFiller.FlattenFieldsWithinPlannedRewrite(output, flattenNames, options: null,
                savedReadOptions, out savedReadOptions, cancellationToken);
        }

        PdfReadDocument savedDocument = PdfReadDocument.Open(output, savedReadOptions, cancellationToken);
        PdfDocumentInfo saved = PdfInspector.Inspect(output, savedDocument, cancellationToken);
        IReadOnlyList<string> calculationOrder = ReadCalculationOrder(savedDocument, cancellationToken);
        ValidateReadback(saved, calculationOrder, session.Commands);
        bool requiresDocumentVersionUpgrade = RequiresDocumentVersionUpgrade(pdf, savedDocument);
        var preservationOptions = new PdfRewritePreservationOptions {
            WriterFileVersion = writtenVersion,
            OriginalReadOptions = source.ReadOptions,
            RewrittenReadOptions = savedReadOptions,
            PreserveForms = false,
            PreserveAnnotations = false,
            PreserveDocumentVersionState = !requiresDocumentVersionUpgrade,
            PreserveRevisionStructure = false,
            PreserveSecurityState = !session.Commands.Any(static command => command.Options?.Kind == PdfFormFieldCreationKind.Signature)
        };
        PdfRewritePreservationReport preservation = PdfRewritePreservation.AssertPreservedForMutation(pdf, output, preservationOptions, plan, cancellationToken);
        return new PdfAcroFormEditResult(output, plan, preservation, saved.FormFields, calculationOrder, operations.AsReadOnly(), savedReadOptions);
    }

    private static bool RequiresDocumentVersionUpgrade(
        byte[] sourcePdf,
        PdfReadDocument output) {
        PdfFileVersion sourceVersion = PdfFileAssembler.ParseHeaderVersionOrDefault(PdfSyntax.GetHeaderVersion(sourcePdf));
        Dictionary<int, PdfIndirectObject> objects = output.Objects;
        bool hasOpenType = objects.Values.Any(indirect =>
            indirect.Value is PdfStream stream &&
            stream.Dictionary.Get<PdfName>("Subtype")?.Name == "OpenType");
        bool hasPdf15FieldFlag = objects.Values.Any(indirect =>
            indirect.Value is PdfDictionary dictionary &&
            dictionary.Get<PdfNumber>("Ff") is PdfNumber flags &&
            ((int)flags.Value & (FieldFlagComb | FieldFlagRichTextOrRadiosInUnison | FieldFlagCommitOnSelectionChange)) != 0);
        string[] tabOrders = objects.Values
            .Where(indirect => indirect.Value is PdfDictionary dictionary &&
                string.Equals(dictionary.Get<PdfName>("Type")?.Name, "Page", StringComparison.Ordinal))
            .Select(indirect => ((PdfDictionary)indirect.Value).Get<PdfName>("Tabs")?.Name)
            .Where(static value => value is not null)
            .Cast<string>()
            .ToArray();
        bool hasAnnotationTabOrder = tabOrders.Any(static value => string.Equals(value, "A", StringComparison.Ordinal));
        bool hasPageTabOrder = tabOrders.Length > 0;
        return sourceVersion < PdfFileVersion.Pdf16 && hasOpenType ||
            sourceVersion < PdfFileVersion.Pdf15 && hasPdf15FieldFlag ||
            sourceVersion < PdfFileVersion.Pdf15 && hasPageTabOrder ||
            sourceVersion < PdfFileVersion.Pdf20 && hasAnnotationTabOrder;
    }

    private static IEnumerable<string> GetCommandFieldNames(PdfAcroFormEditSession.EditCommand command) {
        if (!string.IsNullOrWhiteSpace(command.Name)) yield return command.Name!;
        if (command.Kind == PdfAcroFormEditSession.EditKind.Rename && !string.IsNullOrWhiteSpace(command.Value)) yield return command.Value!;
        if (command.Options is not null && !string.IsNullOrWhiteSpace(command.Options.Name)) yield return command.Options.Name;
        if (command.Names is not null) for (int i = 0; i < command.Names.Length; i++) if (!string.IsNullOrWhiteSpace(command.Names[i])) yield return command.Names[i];
    }

    private static Dictionary<string, PdfFormFieldValue> ToFieldValues(Dictionary<string, string> values) {
        var result = new Dictionary<string, PdfFormFieldValue>(values.Count, StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> entry in values) result[entry.Key] = PdfFormFieldValue.From(entry.Value);
        return result;
    }
}
