namespace OfficeIMO.Pdf;

internal static partial class PdfAnnotationEditor {
    private static readonly double[] InvisibleLinkBorder = { 0D, 0D, 0D };
    /// <summary>Adds a standard annotation to an existing page and validates readback.</summary>
    public static PdfAnnotationEditResult AddAnnotation(byte[] pdf, PdfAnnotationCreateOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        return AddAnnotation(pdf, options, readOptions: null, cancellationToken: cancellationToken);
    }

    /// <summary>Adds a standard annotation using explicit read limits or credentials and validates readback.</summary>
    public static PdfAnnotationEditResult AddAnnotation(byte[] pdf, PdfAnnotationCreateOptions options, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(pdf, nameof(pdf)); Guard.NotNull(options, nameof(options));
        return AddAnnotations(pdf, new[] { options }, readOptions, options.ExecutionPreference, options.CancellationToken);
    }

    /// <summary>
    /// Adds several standard annotations in one mutation: the PDF is parsed, written and read back once, however many annotations are added.
    /// </summary>
    internal static PdfAnnotationEditResult AddAnnotations(byte[] pdf, IReadOnlyList<PdfAnnotationCreateOptions> annotations, PdfLoadOptions? readOptions,
        PdfMutationExecutionPreference executionPreference, System.Threading.CancellationToken cancellationToken) {
        Guard.NotNull(pdf, nameof(pdf)); Guard.NotNull(annotations, nameof(annotations));
        if (annotations.Count == 0) throw new ArgumentException("At least one annotation is required.", nameof(annotations));
        cancellationToken.ThrowIfCancellationRequested();
        foreach (PdfAnnotationCreateOptions options in annotations) {
            Guard.NotNull(options, nameof(annotations));
            ValidateCreateOptions(options);
        }

        PdfMutationPlan plan = PdfMutationPlanner.Require(pdf, PdfMutationOperation.ModifyAnnotations, readOptions, executionPreference: executionPreference, cancellationToken: cancellationToken);
        var (objects, trailerRaw) = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken); int catalog = FindCatalogObjectNumber(objects, trailerRaw);
        if (catalog == 0) throw new ArgumentException("PDF does not contain a readable catalog.", nameof(pdf));
        List<int> pages = GetPageObjectNumbersInDocumentOrder(objects);
        var created = new List<CreatedAnnotation>(annotations.Count);
        var undrawnText = new List<PdfTextEncodingDiagnostic>();
        var changed = new List<int>();
        var growthObjects = new List<int>();
        var referencesPerPage = new Dictionary<int, int>();
        foreach (PdfAnnotationCreateOptions options in annotations) {
            cancellationToken.ThrowIfCancellationRequested();
            ValidateLinkUriAgainstCatalog(options, objects, catalog);
            if (options.PageNumber > pages.Count) throw new ArgumentOutOfRangeException(nameof(annotations), "Annotation page number exceeds the PDF page count.");
            if (options.LinkPageNumber > pages.Count) throw new ArgumentOutOfRangeException(nameof(annotations), "Link destination page exceeds the PDF page count.");
            CreatedAnnotation annotation = CreateAnnotationObjects(objects, pages, options, undrawnText, cancellationToken);
            created.Add(annotation);
            changed.Add(annotation.Owner);
            changed.Add(annotation.ObjectNumber);
            if (annotation.PopupObjectNumber.HasValue) changed.Add(annotation.PopupObjectNumber.Value);
            changed.AddRange(annotation.GeneratedObjects);
            growthObjects.AddRange(annotation.GeneratedObjects);
            growthObjects.Add(annotation.ObjectNumber);
            if (annotation.PopupObjectNumber.HasValue) growthObjects.Add(annotation.PopupObjectNumber.Value);
            growthObjects.Add(annotation.Owner);
            referencesPerPage.TryGetValue(options.PageNumber, out int count);
            referencesPerPage[options.PageNumber] = count + (annotation.PopupObjectNumber.HasValue ? 2 : 1);
        }

        PdfGeneratedOutputGrowth generatedGrowth = BuildGeneratedOutputGrowth(
            objects,
            growthObjects,
            additionalAnnotationsPerPage: referencesPerPage.Values.Max(),
            additionalRevisions: plan.ExecutionMode == PdfMutationExecutionMode.AppendOnly ? 1 : 0);

        byte[] output;
        if (plan.ExecutionMode == PdfMutationExecutionMode.AppendOnly) {
            output = PdfIncrementalObjectWriter.Append(pdf, objects, plan.Preflight.Probe.Security, trailerRaw, changed.Distinct().ToArray(), encryptionHandler: GetAppendEncryptionHandler(objects, trailerRaw, readOptions, plan.Preflight.Probe.Security), cancellationToken: cancellationToken);
            PdfLoadOptions outputReadOptions = PdfLoadOptions.ForGeneratedOutput(readOptions, pdf, output, generatedGrowth);
            PdfSignatureMutationReport proof = BuildAppendOnlyProof(pdf, output, plan, readOptions, outputReadOptions, cancellationToken);
            ValidateCreatedAnnotations(output, created, static number => number, outputReadOptions, cancellationToken);
            return new PdfAnnotationEditResult(output, created.Count, plan, proof, readOptions: outputReadOptions, textDiagnostics: undrawnText);
        }
        PdfObjectGraphPruner.PruneUnreachableObjects(objects, catalog, cancellationToken); output = RewriteAllObjects(objects, catalog, PdfReadDocument.Open(pdf, readOptions, cancellationToken), pdf, out IReadOnlyDictionary<int, int> numberMap, cancellationToken);
        PdfLoadOptions rewrittenReadOptions = PdfLoadOptions.ForGeneratedOutput(readOptions, pdf, output, generatedGrowth);
        ValidateCreatedAnnotations(output, created, number => numberMap[number], rewrittenReadOptions, cancellationToken);
        return CreateFullRewriteResult(pdf, output, created.Count, plan, annotationsChanged: true, readOptions: readOptions, rewrittenReadOptions: rewrittenReadOptions, objectNumberMap: numberMap, undrawnText: undrawnText, cancellationToken: cancellationToken);
    }

    private static CreatedAnnotation CreateAnnotationObjects(Dictionary<int, PdfIndirectObject> objects, List<int> pages, PdfAnnotationCreateOptions options, List<PdfTextEncodingDiagnostic> undrawnText, System.Threading.CancellationToken cancellationToken) {
        int pageObjectNumber = pages[options.PageNumber - 1]; PdfIndirectObject pageIndirect = objects[pageObjectNumber]; PdfDictionary page = (PdfDictionary)pageIndirect.Value;
        int annotationObjectNumber = NextAnnotationObjectNumber(objects);
        var annotation = new PdfDictionary(); annotation.Items["Type"] = new PdfName("Annot"); annotation.Items["Subtype"] = new PdfName(options.Subtype); annotation.Items["P"] = new PdfReference(pageObjectNumber, pageIndirect.Generation);
        int pageRotation = ReadInheritedPageRotation(objects, page);
        // Free text on a rotated page is written turned with the page, so it reads upright where it is viewed.
        // NoRotate annotations already stay upright, so they keep an unturned appearance.
        const int NoRotateFlag = 16;
        if (options.Subtype == "FreeText" && pageRotation != 0 && (options.Flags & NoRotateFlag) == 0) annotation.Items["Rotate"] = new PdfNumber(pageRotation);
        objects[annotationObjectNumber] = new PdfIndirectObject(annotationObjectNumber, 0, annotation);

        int? popupObjectNumber = null;
        if (options.CreatePopup) {
            popupObjectNumber = annotationObjectNumber + 1;
            var popup = new PdfDictionary(); popup.Items["Type"] = new PdfName("Annot"); popup.Items["Subtype"] = new PdfName("Popup"); popup.Items["Parent"] = new PdfReference(annotationObjectNumber, 0); popup.Items["P"] = new PdfReference(pageObjectNumber, pageIndirect.Generation);
            popup.Items["Rect"] = CreateNumberArray(options.PopupRectangle ?? DefaultPopupRectangle(options.Rectangle)); popup.Items["Open"] = new PdfBoolean(options.PopupOpen);
            objects[popupObjectNumber.Value] = new PdfIndirectObject(popupObjectNumber.Value, 0, popup); annotation.Items["Popup"] = new PdfReference(popupObjectNumber.Value, 0);
        }

        var update = new PdfAnnotationUpdateOptions {
            CancellationToken = cancellationToken,
            Contents = options.Contents, Title = options.Title, Name = options.Name, Flags = options.Flags, Color = options.Color,
            InteriorColor = options.InteriorColor, Opacity = options.Opacity, BorderWidth = options.BorderWidth, BorderStyle = options.BorderStyle, BorderDashPattern = options.BorderDashPattern,
            Rectangle = options.Rectangle, QuadPoints = options.QuadPoints, Vertices = options.Vertices, Line = options.Line, InkPaths = options.InkPaths,
            LineStartEnding = options.LineStartEnding, LineEndEnding = options.LineEndEnding, InReplyToObjectNumber = options.InReplyToObjectNumber,
            ReplyType = options.ReplyType, ReviewState = options.ReviewState, Subject = options.Subject, Intent = options.Intent,
            RegenerateAppearance = options.GenerateAppearance && IsAppearanceSubtype(options.Subtype)
        };
        if (options.LinkUri != null) {
            var action = new PdfDictionary();
            action.Items["S"] = new PdfName("URI");
            action.Items["URI"] = new PdfStringObj(options.LinkUri, useTextStringEncoding: true);
            annotation.Items["A"] = action;
            annotation.Items["Border"] = CreateNumberArray(InvisibleLinkBorder);
        }
        if (options.LinkPageNumber is int destinationPage) {
            int destinationObjectNumber = pages[destinationPage - 1];
            var destination = new PdfArray();
            destination.Items.Add(new PdfReference(destinationObjectNumber, objects[destinationObjectNumber].Generation));
            destination.Items.Add(new PdfName("Fit"));
            annotation.Items["Dest"] = destination;
            annotation.Items["Border"] = CreateNumberArray(InvisibleLinkBorder);
        }
        if (options.IconName != null) annotation.Items["Name"] = new PdfName(options.IconName);
        IReadOnlyList<int> generatedObjects = ApplyUpdates(objects, annotation, update, undrawnText);
        var references = new List<PdfReference> { new PdfReference(annotationObjectNumber, 0) }; if (popupObjectNumber.HasValue) references.Add(new PdfReference(popupObjectNumber.Value, 0));
        int owner = pageObjectNumber; foreach (PdfReference reference in references) owner = AddAnnotationReference(objects, pageObjectNumber, page, reference);
        return new CreatedAnnotation(options, annotationObjectNumber, popupObjectNumber, generatedObjects, owner);
    }

    private static void ValidateCreatedAnnotations(byte[] output, IReadOnlyList<CreatedAnnotation> created, Func<int, int> mapObjectNumber, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken) {
        PdfDocumentInfo info = ReadAnnotationMetadata(output, readOptions, cancellationToken);
        foreach (CreatedAnnotation annotation in created) {
            int? parent = annotation.Options.InReplyToObjectNumber.HasValue ? mapObjectNumber(annotation.Options.InReplyToObjectNumber.Value) : null;
            ValidateCreatedAnnotation(info, annotation.Options, mapObjectNumber(annotation.ObjectNumber), parent);
        }
    }

    private sealed class CreatedAnnotation {
        internal CreatedAnnotation(PdfAnnotationCreateOptions options, int objectNumber, int? popupObjectNumber, IReadOnlyList<int> generatedObjects, int owner) {
            Options = options; ObjectNumber = objectNumber; PopupObjectNumber = popupObjectNumber; GeneratedObjects = generatedObjects; Owner = owner;
        }

        internal PdfAnnotationCreateOptions Options { get; }
        internal int ObjectNumber { get; }
        internal int? PopupObjectNumber { get; }
        internal IReadOnlyList<int> GeneratedObjects { get; }
        internal int Owner { get; }
    }

    private static void ValidateCreateOptions(PdfAnnotationCreateOptions options) {
        if (options.PageNumber <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Annotation page number must be positive.");
        Guard.NotNullOrWhiteSpace(options.Subtype, nameof(options.Subtype));
        if (!IsCreatableSubtype(options.Subtype)) throw new NotSupportedException("This annotation subtype must use a dedicated engine or is not supported for existing-page creation: " + options.Subtype);
        Guard.NonNegative(options.Flags, nameof(options.Flags));
        var update = new PdfAnnotationUpdateOptions { Rectangle = options.Rectangle, Color = options.Color, InteriorColor = options.InteriorColor, Opacity = options.Opacity, BorderWidth = options.BorderWidth, BorderStyle = options.BorderStyle, BorderDashPattern = options.BorderDashPattern, QuadPoints = options.QuadPoints, Vertices = options.Vertices, Line = options.Line, InkPaths = options.InkPaths, LineStartEnding = options.LineStartEnding, LineEndEnding = options.LineEndEnding, InReplyToObjectNumber = options.InReplyToObjectNumber, ReplyType = options.ReplyType, ReviewState = options.ReviewState, Subject = options.Subject, Intent = options.Intent };
        ValidateUpdateOptions(update);
        if (options.CreatePopup) ValidateCoordinateArray(options.PopupRectangle, 4, 4, nameof(options.PopupRectangle));
        ValidatePdfName(options.IconName, nameof(options.IconName));
        if (options.Subtype == "Line" && options.Line is null) throw new ArgumentException("Line annotations require endpoint coordinates.", nameof(options));
        if ((options.Subtype == "Polygon" || options.Subtype == "PolyLine") && options.Vertices is null) throw new ArgumentException("Path annotations require vertices.", nameof(options));
        if (options.Subtype == "Ink" && options.InkPaths is null) throw new ArgumentException("Ink annotations require ink paths.", nameof(options));
        if (options.Subtype == "Link") {
            if ((options.LinkUri is null) == (options.LinkPageNumber is null))
                throw new ArgumentException("Link annotations require exactly one target: LinkUri or LinkPageNumber.", nameof(options));
            if (options.LinkPageNumber is int destinationPage) Guard.PositiveInteger(destinationPage, nameof(options.LinkPageNumber));
            else {
                Guard.NotNullOrWhiteSpace(options.LinkUri, nameof(options.LinkUri));
                Guard.UriAction(options.LinkUri!, nameof(options.LinkUri));
            }
            if (options.Title != null ||
                options.IconName != null ||
                options.InReplyToObjectNumber.HasValue ||
                options.ReplyType != null ||
                options.ReviewState.HasValue ||
                options.Subject != null ||
                options.Intent != null ||
                options.CreatePopup ||
                options.PopupRectangle != null ||
                options.PopupOpen) {
                throw new ArgumentException(
                    "Link annotations do not support markup-only author, popup, reply, review, subject, intent, or icon options.",
                    nameof(options));
            }
        } else if (options.LinkUri != null || options.LinkPageNumber != null) {
            throw new ArgumentException("Link targets can be used only with Link annotations.", nameof(options));
        }
    }

    private static int ReadInheritedPageRotation(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page) {
        var visited = new HashSet<PdfDictionary>();
        for (PdfDictionary? node = page; node is not null && visited.Add(node);
            node = node.Items.TryGetValue("Parent", out PdfObject? parent) ? PdfObjectLookup.Resolve(objects, parent) as PdfDictionary : null) {
            if (node.Items.TryGetValue("Rotate", out PdfObject? value) && PdfObjectLookup.Resolve(objects, value) is PdfNumber number &&
                !double.IsNaN(number.Value) && !double.IsInfinity(number.Value)) {
                int quarterTurns = (int)(Math.Round(number.Value / 90D) % 4D);
                return (quarterTurns < 0 ? quarterTurns + 4 : quarterTurns) * 90;
            }
        }
        return 0;
    }

    private static bool IsAppearanceSubtype(string subtype) => subtype == "Text" || subtype == "FreeText" || subtype == "Highlight" || subtype == "Underline" || subtype == "Squiggly" || subtype == "StrikeOut" || subtype == "Square" || subtype == "Circle" || subtype == "Line" || subtype == "Ink" || subtype == "Polygon" || subtype == "PolyLine" || subtype == "Stamp" || subtype == "Caret";
    private static bool IsCreatableSubtype(string subtype) => subtype == "Text" || subtype == "Link" || subtype == "Redact" || IsAppearanceSubtype(subtype);

    private static void ValidateLinkUriAgainstCatalog(
        PdfAnnotationCreateOptions options,
        Dictionary<int, PdfIndirectObject> objects,
        int catalogObjectNumber) {
        if (options.LinkUri == null ||
            Uri.TryCreate(options.LinkUri, UriKind.Absolute, out _)) return;

        if (objects.TryGetValue(catalogObjectNumber, out PdfIndirectObject? catalogObject) &&
            catalogObject.Value is PdfDictionary catalog &&
            catalog.Items.TryGetValue("URI", out PdfObject? uriObject) &&
            PdfObjectLookup.TryResolveReferenceChain(objects, uriObject, out PdfObject? resolvedUri) &&
            resolvedUri is PdfDictionary uriDictionary &&
            uriDictionary.Items.TryGetValue("Base", out PdfObject? baseObject) &&
            PdfObjectLookup.TryResolveReferenceChain(objects, baseObject, out PdfObject? resolvedBase) &&
            resolvedBase is PdfStringObj baseString &&
            Uri.TryCreate(baseString.Value, UriKind.Absolute, out _)) return;

        throw new ArgumentException(
            "Relative PDF URI link targets require an existing catalog URI base.",
            nameof(options));
    }

    private static PdfGeneratedOutputGrowth BuildGeneratedOutputGrowth(
        Dictionary<int, PdfIndirectObject> objects,
        IEnumerable<int> generatedObjectNumbers,
        int additionalAnnotationsPerPage = 0,
        int additionalRevisions = 0) {
        return PdfGeneratedOutputGrowth.FromSerializedObjects(
            objects,
            generatedObjectNumbers,
            additionalAnnotationsPerPage,
            additionalRevisions);
    }
    private static double[] DefaultPopupRectangle(IReadOnlyList<double> parent) => new[] { parent[2] + 8D, parent[1], parent[2] + 208D, parent[1] + 120D };
    private static void ValidateCreatedAnnotation(PdfDocumentInfo info, PdfAnnotationCreateOptions options, int expectedObjectNumber, int? expectedParentObjectNumber) {
        PdfAnnotation? found = info.Annotations.FirstOrDefault(annotation => annotation.ObjectNumber == expectedObjectNumber);
        if (found == null || found.Subtype != options.Subtype || found.PageNumber != options.PageNumber) throw new InvalidOperationException("PDF annotation creation readback failed; the artifact was not returned.");
        if (options.GenerateAppearance && IsAppearanceSubtype(options.Subtype) && !found.HasNormalAppearance) throw new InvalidOperationException("PDF annotation appearance readback failed; the artifact was not returned.");
        if (expectedParentObjectNumber.HasValue && found.Review?.InReplyToObjectNumber != expectedParentObjectNumber) throw new InvalidOperationException("PDF annotation reply relationship readback failed; the artifact was not returned.");
        if (options.ReviewState.HasValue && found.Review?.StandardState != options.ReviewState) throw new InvalidOperationException("PDF annotation review state readback failed; the artifact was not returned.");
        if (options.LinkUri != null && !info.GetLinkAnnotationsByUri(options.LinkUri).Any(link => link.PageNumber == options.PageNumber)) throw new InvalidOperationException("PDF link annotation readback failed; the URI target was not returned.");
        if (options.LinkPageNumber is int page && !info.LinkAnnotations.Any(link => link.PageNumber == options.PageNumber && link.DestinationPageNumber == page)) throw new InvalidOperationException("PDF link annotation readback failed; the page destination was not returned.");
        if (options.InteriorColor is { } interiorColor && !NumbersEqual(found.InteriorColorComponents, PdfAnnotationColors.ToComponents(interiorColor))) throw new InvalidOperationException("PDF annotation interior-color readback failed; the artifact was not returned.");
        if (options.Opacity.HasValue && !NumberEquals(found.Opacity, options.Opacity.Value)) throw new InvalidOperationException("PDF annotation opacity readback failed; the artifact was not returned.");
        if (options.BorderWidth.HasValue && !NumberEquals(found.BorderWidth, options.BorderWidth.Value)) throw new InvalidOperationException("PDF annotation border-width readback failed; the artifact was not returned.");
        if (options.BorderStyle.HasValue && !string.Equals(found.BorderStyle, GetAnnotationBorderStyleDisplayName(options.BorderStyle.Value), StringComparison.Ordinal)) throw new InvalidOperationException("PDF annotation border-style readback failed; the artifact was not returned.");
        if (options.BorderDashPattern is not null && !NumbersEqual(found.BorderDashPattern, options.BorderDashPattern)) throw new InvalidOperationException("PDF annotation dash-pattern readback failed; the artifact was not returned.");
    }

    private static void ValidateUpdatedAnnotation(byte[] output, int expectedObjectNumber, PdfAnnotationUpdateOptions options, PdfLoadOptions? readOptions) {
        PdfAnnotation? found = ReadAnnotationMetadata(output, readOptions, options.CancellationToken).Annotations.FirstOrDefault(annotation => annotation.ObjectNumber == expectedObjectNumber);
        if (found is null) throw new InvalidOperationException("PDF annotation update readback failed; the annotation was not returned.");
        if (options.ReviewState.HasValue && found.Review?.StandardState != options.ReviewState) throw new InvalidOperationException("PDF annotation review state readback failed; the artifact was not returned.");
        if (options.InteriorColor is { } interiorColor && !NumbersEqual(found.InteriorColorComponents, PdfAnnotationColors.ToComponents(interiorColor))) throw new InvalidOperationException("PDF annotation interior-color readback failed; the artifact was not returned.");
        if (options.Opacity.HasValue && !NumberEquals(found.Opacity, options.Opacity.Value)) throw new InvalidOperationException("PDF annotation opacity readback failed; the artifact was not returned.");
        if (options.BorderWidth.HasValue && !NumberEquals(found.BorderWidth, options.BorderWidth.Value)) throw new InvalidOperationException("PDF annotation border-width readback failed; the artifact was not returned.");
        if (options.BorderStyle.HasValue && !string.Equals(found.BorderStyle, GetAnnotationBorderStyleDisplayName(options.BorderStyle.Value), StringComparison.Ordinal)) throw new InvalidOperationException("PDF annotation border-style readback failed; the artifact was not returned.");
        if (options.BorderDashPattern is not null && !NumbersEqual(found.BorderDashPattern, options.BorderDashPattern)) throw new InvalidOperationException("PDF annotation dash-pattern readback failed; the artifact was not returned.");
    }

    private static bool NumbersEqual(IReadOnlyList<double> left, IReadOnlyList<double> right) => left.Count == right.Count && left.Zip(right, NumberEquals).All(static equal => equal);
    private static bool NumberEquals(double? left, double right) => left.HasValue && Math.Abs(left.Value - right) <= 0.000001D;
    private static bool NumberEquals(double left, double right) => Math.Abs(left - right) <= 0.000001D;
    private static string GetAnnotationBorderStyleDisplayName(PdfBorderStyle style) => style.ToString();
}
