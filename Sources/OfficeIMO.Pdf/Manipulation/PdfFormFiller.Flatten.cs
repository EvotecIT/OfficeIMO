namespace OfficeIMO.Pdf;

internal static partial class PdfFormFiller {
    private static void CollectFlattenWidgets(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject fieldObject,
        string? inheritedFieldType,
        int inheritedFlags,
        int? inheritedQuadding,
        int? inheritedMaxLength,
        PdfDictionary? inheritedDefaultResources,
        string? inheritedDefaultAppearance,
        string? inheritedDisplayValue,
        IReadOnlyList<PdfFreeTextRichTextRun>? inheritedRichAppearanceRuns,
        string? inheritedName,
        PdfArray? inheritedChoiceOptions,
        PdfFormFillerOptions? options,
        bool regenerateAppearances,
        Dictionary<int, FlattenWidgetState> widgets,
        HashSet<int> removableObjects,
        HashSet<int> visited,
        ref int nextObjectNumber, int maximumMeasurementCharacters, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        int? fieldObjectNumber = null;
        if (fieldObject is PdfReference reference) {
            fieldObjectNumber = reference.ObjectNumber;
            if (!visited.Add(reference.ObjectNumber)) {
                return;
            }
        }

        if (ResolveObject(objects, fieldObject) is not PdfDictionary field) {
            return;
        }

        if (fieldObjectNumber.HasValue) {
            removableObjects.Add(fieldObjectNumber.Value);
        }

        string? partialName = TryReadText(objects, field, "T");
        string? fullName = CombineFieldName(inheritedName, partialName);
        string? fieldType = TryReadName(objects, field, "FT") ?? inheritedFieldType;
        int fieldFlags = ReadFieldFlags(objects, field, inheritedFlags);
        int? fieldQuadding = ReadFieldQuadding(objects, field, inheritedQuadding);
        int? fieldMaxLength = ReadFieldMaxLength(objects, field, inheritedMaxLength);
        PdfDictionary? defaultResources = ReadDefaultResources(objects, field, inheritedDefaultResources);
        string? defaultAppearance = TryReadText(objects, field, "DA") ?? inheritedDefaultAppearance;
        PdfArray? choiceOptions = TryReadChoiceOptions(objects, field) ?? inheritedChoiceOptions;
        IReadOnlyList<string>? values = TryReadSimpleValues(objects, field, "V");
        string? richValue = TryReadText(objects, field, "RV");
        string? richPlainText = PdfFreeTextStyleParser.ExtractPlainText(richValue, cancellationToken);
        IReadOnlyList<PdfFreeTextRichTextRun>? richAppearanceRuns = PdfFreeTextStyleParser.ExtractRichTextRuns(richValue) ?? inheritedRichAppearanceRuns;
        string? value = values is { Count: > 0 } ? values[0] : richPlainText ?? inheritedDisplayValue;
        bool isButtonField = string.Equals(fieldType, "Btn", StringComparison.Ordinal);
        bool isRadioButtonGroup = isButtonField && (fieldFlags & RadioButtonFlag) != 0;
        bool isMultiSelectChoice = string.Equals(fieldType, "Ch", StringComparison.Ordinal) && (fieldFlags & MultiSelectChoiceFlag) != 0;
        string choiceDisplaySeparator = isMultiSelectChoice ? "\n" : ", ";
        string? appearanceValue = string.Equals(fieldType, "Ch", StringComparison.Ordinal)
            ? TryResolveChoiceDisplayValue(objects, choiceOptions, values, choiceDisplaySeparator) ?? JoinSimpleValues(values, choiceDisplaySeparator) ?? inheritedDisplayValue
            : value;

        if (IsWidget(field)) {
            if (fieldObjectNumber.HasValue && IsNeverDisplayedWidget(objects, field)) {
                widgets[fieldObjectNumber.Value] = FlattenWidgetState.NotPainted(fieldObjectNumber.Value);
                return;
            }

            if (!fieldObjectNumber.HasValue ||
                !TryReadRectCoordinates(field, out double x, out double y, out double width, out double height)) {
                throw new NotSupportedException(UnsupportedFlattenWidgetMessage);
            }

            int appearanceObjectNumber;
            if (isButtonField) {
                string appearanceState = GetButtonWidgetFlattenAppearanceState(objects, field, value);
                if (!TryGetButtonAppearanceReference(objects, field, appearanceState, out PdfReference? appearanceReference)) {
                    EnsureButtonWidgetAppearances(objects, field, appearanceState, isRadioButtonGroup, ref nextObjectNumber, cancellationToken);
                    if (!TryGetButtonAppearanceReference(objects, field, appearanceState, out appearanceReference)) {
                        throw new NotSupportedException(UnsupportedFlattenWidgetMessage);
                    }
                }

                appearanceObjectNumber = appearanceReference!.ObjectNumber;
            } else if (!(regenerateAppearances && appearanceValue is not null) && TryGetNormalAppearanceReference(objects, field, out PdfReference? appearanceReference)) {
                appearanceObjectNumber = appearanceReference!.ObjectNumber;
            } else {
                PdfDictionary? widgetAppearanceResources = TryReadNormalAppearanceResources(objects, field);
                PdfDictionary? widgetPageResources = TryReadWidgetPageResources(objects, field);
                PdfFormFieldStyle widgetStyle = ReadWidgetAppearanceStyle(objects, field, fieldFlags, fieldQuadding, fieldMaxLength, defaultAppearance);
                double layoutWidth = width, layoutHeight = height;
                int turn = ReadWidgetRotation(objects, field, ref layoutWidth, ref layoutHeight);
                if (isMultiSelectChoice) {
                    widgetStyle.IsMultiline = true;
                }

                ChoiceAppearanceData? choiceAppearance = string.Equals(fieldType, "Ch", StringComparison.Ordinal)
                    ? ReadChoiceAppearanceData(objects, field, choiceOptions, fieldFlags, maximumMeasurementCharacters, cancellationToken)
                    : null;
                appearanceObjectNumber = nextObjectNumber++;
                objects[appearanceObjectNumber] = new PdfIndirectObject(appearanceObjectNumber, 0, ApplyWidgetRotation(CreateTextAppearanceStream(objects, defaultResources, widgetAppearanceResources, widgetPageResources, appearanceValue ?? string.Empty, layoutWidth, layoutHeight, widgetStyle, defaultAppearance, ReadWidgetAppearanceFontSize(defaultAppearance), options, fullName, ref nextObjectNumber, richAppearanceRuns, choiceAppearance: choiceAppearance, maximumMeasurementCharacters: maximumMeasurementCharacters, cancellationToken: cancellationToken), turn, layoutWidth, layoutHeight));
            }

            // The widget's layer keeps deciding visibility once its appearance is page content.
            if (field.Items.TryGetValue("OC", out PdfObject? optionalContent) && objects.TryGetValue(appearanceObjectNumber, out PdfIndirectObject? painted) && painted.Value is PdfStream paintedAppearance) {
                paintedAppearance.Dictionary.Items["OC"] = optionalContent;
            }

            widgets[fieldObjectNumber.Value] = new FlattenWidgetState(fieldObjectNumber.Value, x, y, width, height, appearanceObjectNumber);
            return;
        }

        if (!field.Items.TryGetValue("Kids", out var kidsObject) ||
            ResolveObject(objects, kidsObject) is not PdfArray kids) {
            throw new NotSupportedException(UnsupportedFlattenWidgetMessage);
        }

        for (int i = 0; i < kids.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            CollectFlattenWidgets(objects, kids.Items[i], fieldType, fieldFlags, fieldQuadding, fieldMaxLength, defaultResources, defaultAppearance, appearanceValue, richAppearanceRuns, fullName, choiceOptions, options, regenerateAppearances, widgets, removableObjects, visited, ref nextObjectNumber, maximumMeasurementCharacters, cancellationToken);
        }
    }

    private static int FlattenPageWidgets(Dictionary<int, PdfIndirectObject> objects, Dictionary<int, FlattenWidgetState> widgets, ref int nextObjectNumber, PdfLoadOptions? readOptions, int firstGeneratedObject, out PdfGeneratedOutputGrowth generatedGrowth, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var growth = new PdfFlattenedContentGrowth(objects, readOptions, firstGeneratedObject, cancellationToken);
        int flattenedWidgetCount = 0;
        foreach (var entry in objects.OrderBy(pair => pair.Key).ToArray()) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.Value.Value is not PdfDictionary page ||
                page.Get<PdfName>("Type")?.Name != "Page" ||
                !page.Items.TryGetValue("Annots", out var annotsObject) ||
                ResolveObject(objects, annotsObject) is not PdfArray annots) {
                continue;
            }

            var pageWidgets = new List<FlattenWidgetState>();
            var remainingAnnots = new PdfArray();
            for (int i = 0; i < annots.Items.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfObject annot = annots.Items[i];
                if (annot is PdfReference annotReference && widgets.TryGetValue(annotReference.ObjectNumber, out var widget)) {
                    pageWidgets.Add(widget);
                    flattenedWidgetCount++;
                } else {
                    remainingAnnots.Items.Add(annot);
                }
            }

            if (pageWidgets.Count == 0) {
                continue;
            }

            if (remainingAnnots.Items.Count == 0) {
                page.Items.Remove("Annots");
            } else {
                page.Items["Annots"] = remainingAnnots;
            }

            string content = BuildFlattenContent(objects, page, pageWidgets, cancellationToken);
            if (content.Length == 0) continue;
            int contentObjectNumber = nextObjectNumber++;
            objects[contentObjectNumber] = new PdfIndirectObject(contentObjectNumber, 0, CreateContentStream(content));
            int isolationBytes = PdfPageContentIsolation.Append(objects, page, contentObjectNumber, ref nextObjectNumber, cancellationToken);
            growth.AddPage(page, (PdfStream)objects[contentObjectNumber].Value, isolationBytes);
        }

        generatedGrowth = growth.ToGrowth();
        return flattenedWidgetCount;
    }

    private static string BuildFlattenContent(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page, List<FlattenWidgetState> widgets, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary xObjects = EnsurePageXObjects(objects, page);
        var builder = new StringBuilder();
        for (int i = 0; i < widgets.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            FlattenWidgetState widget = widgets[i];
            if (widget.IsNotPainted) continue;
            if (!objects.TryGetValue(widget.AppearanceObjectNumber, out var appearanceObject) ||
                appearanceObject.Value is not PdfStream appearanceStream)
                throw new InvalidOperationException("The form appearance stream is missing.");
            // An appearance that encloses no area paints nothing, so the flattened page draws nothing for it.
            if (!PdfAppearancePlacement.TryRead(appearanceStream.Dictionary,
                    value => ResolveObject(objects, value), widget.X, widget.Y, widget.Width, widget.Height, out Matrix2D placement, out _))
                continue;
            string xObjectName = CreateUniqueXObjectName(xObjects, cancellationToken);
            xObjects.Items[xObjectName] = new PdfReference(widget.AppearanceObjectNumber, 0);
            builder.Append("q\n");
            builder.Append(PdfSyntaxEscaper.Number(placement.A)).Append(" 0 0 ").Append(PdfSyntaxEscaper.Number(placement.D)).Append(' ')
                .Append(PdfSyntaxEscaper.Number(placement.E)).Append(' ').Append(PdfSyntaxEscaper.Number(placement.F)).Append(" cm\n");
            builder.Append('/').Append(xObjectName).Append(" Do\n");
            builder.Append("Q\n");
        }

        return builder.ToString();
    }

    // Painting a hidden widget would turn a value no viewer shows into page text. Its annotation still goes with the form.
    private static bool IsNeverDisplayedWidget(Dictionary<int, PdfIndirectObject> objects, PdfDictionary widget) =>
        widget.Items.TryGetValue("F", out PdfObject? flags) && ResolveObject(objects, flags) is PdfNumber number && ((int)number.Value & (HiddenAnnotationFlag | NoViewAnnotationFlag)) != 0;

    private static PdfDictionary EnsurePageXObjects(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page) {
        return PdfPageResourceHelper.EnsurePageXObjects(objects, page, "form flattening");
    }

    private static string CreateUniqueXObjectName(PdfDictionary xObjects, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        int index = 1;
        string name;
        do {
            name = "OfficeIMOForm" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
            index++;
        } while (xObjects.Items.ContainsKey(name));

        return name;
    }

    private static PdfStream CreateContentStream(string content) {
        var dictionary = new PdfDictionary();
        return new PdfStream(dictionary, PdfEncoding.Latin1GetBytes(content));
    }

}
