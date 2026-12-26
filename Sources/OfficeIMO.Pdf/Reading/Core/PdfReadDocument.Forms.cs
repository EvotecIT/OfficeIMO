namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private IReadOnlyList<PdfFormField> ExtractFormFields(out int javaScriptCount, out long javaScriptBytes, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        javaScriptCount = 0;
        javaScriptBytes = 0L;
        PdfDictionary? acroForm = GetAcroFormDictionary();
        if (acroForm is null ||
            !acroForm.Items.TryGetValue("Fields", out var fieldsObject) ||
            ResolveArray(fieldsObject) is not PdfArray fields) {
            return Array.Empty<PdfFormField>();
        }

        var result = new List<PdfFormField>();
        var visited = new HashSet<int>();
        var widgetPageNumbers = BuildWidgetPageNumberLookup(cancellationToken);
        var actionBudget = new PdfFormWidgetActionReadBudget();
        var textStreams = new PdfTextStreamReader(_objects, _decodedStreamBudget);
        int nextDirectValueOwnerKey = -1;
        PdfFormFieldInheritedState inherited = PdfFormFieldInheritedState.FromAcroForm(_acroFormDefaultAppearance, _acroFormQuadding);
        if (fields.Items.Count > _options.Limits.MaxFormFields) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxFormFields), _options.Limits.MaxFormFields, fields.Items.Count);
        }

        for (int i = 0; i < fields.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            ReadFormField(fields.Items[i], null, inherited, result, visited, widgetPageNumbers, actionBudget, textStreams, ref nextDirectValueOwnerKey, depth: 1, cancellationToken);
        }

        javaScriptCount = actionBudget.Count;
        javaScriptBytes = actionBudget.TotalBytes;

        return result.Count == 0 ? Array.Empty<PdfFormField>() : result.AsReadOnly();
    }

    private string? ExtractAcroFormText(string key) {
        PdfDictionary? acroForm = GetAcroFormDictionary();
        if (acroForm is null ||
            !acroForm.Items.TryGetValue(key, out var value) ||
            ResolveObject(value) is not PdfStringObj text ||
            string.IsNullOrEmpty(text.Value)) {
            return null;
        }

        return text.Value;
    }

    private bool? ExtractAcroFormBoolean(string key) {
        PdfDictionary? acroForm = GetAcroFormDictionary();
        if (acroForm is null ||
            !acroForm.Items.TryGetValue(key, out var value) ||
            ResolveObject(value) is not PdfBoolean boolean) {
            return null;
        }

        return boolean.Value;
    }

    private int? ExtractAcroFormInteger(string key) {
        PdfDictionary? acroForm = GetAcroFormDictionary();
        if (acroForm is null ||
            !acroForm.Items.TryGetValue(key, out var value) ||
            ResolveObject(value) is not PdfNumber number ||
            number.Value < int.MinValue ||
            number.Value > int.MaxValue ||
            Math.Truncate(number.Value) != number.Value) {
            return null;
        }

        return (int)number.Value;
    }

    private PdfAcroFormXfaInfo? ExtractAcroFormXfaInfo(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? acroForm = GetAcroFormDictionary();
        if (acroForm is null ||
            !acroForm.Items.TryGetValue("XFA", out var xfaObject)) {
            return null;
        }

        int? objectNumber = xfaObject is PdfReference reference ? reference.ObjectNumber : null;
        PdfObject? resolved = ResolveObject(xfaObject);
        if (resolved is null || resolved is PdfNull) {
            return null;
        }

        return BuildAcroFormXfaInfo(resolved, objectNumber, cancellationToken);
    }

    private PdfAcroFormXfaInfo BuildAcroFormXfaInfo(PdfObject xfaObject, int? objectNumber, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (xfaObject is PdfArray array) {
            var packetNames = new List<string>();
            int streamCount = 0;
            int stringCount = 0;
            int dictionaryCount = 0;
            int totalPayloadBytes = 0;

            for (int i = 0; i < array.Items.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfObject? item = ResolveObject(array.Items[i]);
                if (item is PdfStringObj packetName &&
                    i + 1 < array.Items.Count) {
                    packetNames.Add(packetName.Value);
                    AddXfaPayloadStats(ResolveObject(array.Items[i + 1]), ref streamCount, ref stringCount, ref dictionaryCount, ref totalPayloadBytes);
                    i++;
                    continue;
                }

                AddXfaPayloadStats(item, ref streamCount, ref stringCount, ref dictionaryCount, ref totalPayloadBytes);
            }

            return new PdfAcroFormXfaInfo(
                "array",
                objectNumber,
                packetNames.Count,
                packetNames.AsReadOnly(),
                streamCount,
                stringCount,
                dictionaryCount,
                totalPayloadBytes,
                ContainsXfaPacket(packetNames, "template", cancellationToken),
                ContainsXfaPacket(packetNames, "datasets", cancellationToken));
        }

        int directStreamCount = 0;
        int directStringCount = 0;
        int directDictionaryCount = 0;
        int directPayloadBytes = 0;
        AddXfaPayloadStats(xfaObject, ref directStreamCount, ref directStringCount, ref directDictionaryCount, ref directPayloadBytes);

        return new PdfAcroFormXfaInfo(
            GetXfaObjectKind(xfaObject),
            objectNumber,
            0,
            Array.Empty<string>(),
            directStreamCount,
            directStringCount,
            directDictionaryCount,
            directPayloadBytes,
            false,
            false);
    }

    private static void AddXfaPayloadStats(PdfObject? value, ref int streamCount, ref int stringCount, ref int dictionaryCount, ref int totalPayloadBytes) {
        if (value is PdfStream stream) {
            streamCount++;
            totalPayloadBytes += stream.DataLength;
        } else if (value is PdfStringObj text) {
            stringCount++;
            totalPayloadBytes += text.RawBytes.Length;
        } else if (value is PdfDictionary) {
            dictionaryCount++;
        }
    }

    private static bool ContainsXfaPacket(List<string> packetNames, string packetName, System.Threading.CancellationToken cancellationToken) {
        for (int i = 0; i < packetNames.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (packetNames[i].Length == packetName.Length &&
                string.Equals(packetNames[i], packetName, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    private static string GetXfaObjectKind(PdfObject value) {
        if (value is PdfStream) return "stream";
        if (value is PdfStringObj) return "string";
        if (value is PdfDictionary) return "dictionary";
        if (value is PdfArray) return "array";
        if (value is PdfName) return "name";
        if (value is PdfNumber) return "number";
        if (value is PdfBoolean) return "boolean";
        if (value is PdfNull) return "null";
        return "unknown";
    }

    private PdfDictionary? GetAcroFormDictionary() {
        PdfDictionary? catalog = FindCatalog();
        if (catalog is null ||
            !catalog.Items.TryGetValue("AcroForm", out var acroFormObject) ||
            ResolveObject(acroFormObject) is not PdfDictionary acroForm) {
            return null;
        }

        return acroForm;
    }

    private Dictionary<int, int> BuildWidgetPageNumberLookup(System.Threading.CancellationToken cancellationToken) {
        var widgetPageNumbers = new Dictionary<int, int>();
        for (int i = 0; i < Pages.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<int> annotationObjectNumbers = Pages[i].GetAnnotationObjectNumbers("Widget", cancellationToken);
            for (int j = 0; j < annotationObjectNumbers.Count; j++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!widgetPageNumbers.ContainsKey(annotationObjectNumbers[j])) {
                    widgetPageNumbers.Add(annotationObjectNumbers[j], i + 1);
                }
            }
        }

        return widgetPageNumbers;
    }

    private void ReadFormField(PdfObject fieldObject, string? parentName, PdfFormFieldInheritedState inherited, List<PdfFormField> result, HashSet<int> visited, IReadOnlyDictionary<int, int> widgetPageNumbers, PdfFormWidgetActionReadBudget actionBudget, PdfTextStreamReader textStreams, ref int nextDirectValueOwnerKey, int depth, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.Limits.MaxFormFieldDepth) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxFormFieldDepth), _options.Limits.MaxFormFieldDepth, depth);
        }

        PdfObject? resolved = ResolveObject(fieldObject);
        if (resolved is not PdfDictionary field) {
            return;
        }

        int? objectNumber = null;
        if (fieldObject is PdfReference reference) {
            objectNumber = reference.ObjectNumber;
            if (!visited.Add(reference.ObjectNumber)) {
                return;
            }
        } else {
            int foundObjectNumber = FindExactObjectNumberFor(field, cancellationToken);
            if (foundObjectNumber > 0) {
                objectNumber = foundObjectNumber;
                if (!visited.Add(foundObjectNumber)) {
                    return;
                }
            }
        }

        if (visited.Count > _options.Limits.MaxFormFields) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxFormFields), _options.Limits.MaxFormFields, visited.Count);
        }

        string? partialName = TryReadText(field, "T");
        string? fullName = CombineFieldName(parentName, partialName);
        string? fieldType = TryReadName(field, "FT") ?? inherited.FieldType;
        bool hasOwnValueEntry = field.Items.ContainsKey("V");
        bool hasValueEntry = hasOwnValueEntry || inherited.HasValueEntry;
        string? value = hasOwnValueEntry ? TryReadSimpleFieldValue(field, "V", textStreams, cancellationToken) : inherited.Value;
        IReadOnlyList<string> values = hasOwnValueEntry ? ReadSimpleFieldValues(field, "V", textStreams, cancellationToken) : inherited.Values;
        bool hasUnreadableValue = hasOwnValueEntry ? value is null && ResolveObject(field.Items["V"]) is PdfStream : inherited.HasUnreadableValue;
        int? valueOwnerKey = hasOwnValueEntry ? objectNumber ?? nextDirectValueOwnerKey-- : inherited.ValueOwnerKey;
        bool hasOwnDefaultValueEntry = field.Items.ContainsKey("DV");
        bool hasDefaultValueEntry = hasOwnDefaultValueEntry || inherited.HasDefaultValueEntry;
        string? defaultValue = hasOwnDefaultValueEntry ? TryReadSimpleFieldValue(field, "DV", textStreams, cancellationToken) : inherited.DefaultValue;
        IReadOnlyList<string> defaultValues = hasOwnDefaultValueEntry ? ReadSimpleFieldValues(field, "DV", textStreams, cancellationToken) : inherited.DefaultValues;
        int? defaultValueOwnerKey = hasOwnDefaultValueEntry ? objectNumber ?? nextDirectValueOwnerKey-- : inherited.DefaultValueOwnerKey;
        bool hasOwnRichValueEntry = field.Items.ContainsKey("RV");
        bool hasRichValueEntry = hasOwnRichValueEntry || inherited.HasRichValueEntry;
        PdfStream? richValueStream = hasOwnRichValueEntry ? ResolveObject(field.Items["RV"]) as PdfStream : null;
        (string? Markup, string? PlainText) richStream = richValueStream is null ? default : textStreams.ReadRich(richValueStream, cancellationToken);
        string? richValue = richValueStream is not null ? richStream.Markup
            : hasOwnRichValueEntry ? TryReadText(field, "RV") : inherited.RichValue;
        string? richValuePlainText = richValueStream is not null ? richStream.PlainText
            : hasOwnRichValueEntry ? PdfFreeTextStyleParser.ExtractPlainText(richValue, cancellationToken)
            : inherited.RichValuePlainText;
        int? richValueOwnerKey = hasOwnRichValueEntry ? objectNumber ?? nextDirectValueOwnerKey-- : inherited.RichValueOwnerKey;
        string? alternateName = TryReadText(field, "TU");
        string? mappingName = TryReadText(field, "TM");
        int? flags = field.Items.ContainsKey("Ff") ? TryReadInteger(field, "Ff") : inherited.Flags;
        int? maxLength = field.Items.ContainsKey("MaxLen") ? TryReadPositiveInteger(field, "MaxLen") : inherited.MaxLength;
        string? defaultAppearance = field.Items.ContainsKey("DA") ? TryReadText(field, "DA") : inherited.DefaultAppearance;
        int? quadding = field.Items.ContainsKey("Q") ? TryReadInteger(field, "Q") : inherited.Quadding;
        IReadOnlyList<PdfFormFieldOption> options = field.Items.ContainsKey("Opt") ? ReadFormFieldOptions(field, cancellationToken) : inherited.Options;
        IReadOnlyList<int> selectedIndices = field.Items.ContainsKey("I") ? ReadFormFieldSelectedIndices(field, cancellationToken) : inherited.SelectedIndices;
        bool isWidget = IsWidget(field);
        var widgets = new List<PdfFormWidget>();
        if (TryReadFormWidget(field, fullName, objectNumber, widgetPageNumbers, actionBudget, out PdfFormWidget? widget, cancellationToken) && widget is not null) {
            widgets.Add(widget);
        }

        PdfArray? kids = field.Items.TryGetValue("Kids", out var kidsObject) ? ResolveArray(kidsObject) : null;
        bool hasReadableFieldState = fieldType != null || hasValueEntry || hasDefaultValueEntry || hasRichValueEntry || flags.HasValue;
        var fieldKids = new List<PdfObject>();
        if (kids is not null) {
            for (int i = 0; i < kids.Items.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfObject kidObject = kids.Items[i];
                PdfDictionary? kid = ResolveObject(kidObject) as PdfDictionary;
                if (kid is not null && IsWidget(kid) && !HasOwnFieldName(kid)) {
                    int? kidObjectNumber = TryGetObjectNumber(kidObject, kid, cancellationToken);
                    if (TryReadFormWidget(kid, fullName, kidObjectNumber, widgetPageNumbers, actionBudget, out PdfFormWidget? kidWidget, cancellationToken) && kidWidget is not null) {
                        widgets.Add(kidWidget);
                    }

                    continue;
                }

                fieldKids.Add(kidObject);
            }
        }

        bool hasTerminalShape = isWidget || fieldKids.Count == 0;
        if (hasTerminalShape && (fullName != null || hasReadableFieldState || defaultValues.Count > 0 || alternateName != null || mappingName != null || maxLength.HasValue || defaultAppearance != null || quadding.HasValue || options.Count > 0)) {
            if (result.Count >= _options.Limits.MaxFormFields) {
                throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxFormFields), _options.Limits.MaxFormFields, result.Count + 1L);
            }

            result.Add(new PdfFormField(
                objectNumber: objectNumber,
                name: fullName,
                partialName: partialName,
                fieldType: fieldType,
                value: value,
                alternateName: alternateName,
                mappingName: mappingName,
                flags: flags,
                maxLength: maxLength,
                values: values.Count == 0 ? null : values,
                defaultValue: defaultValue,
                defaultValues: defaultValues.Count == 0 ? null : defaultValues,
                defaultAppearance: defaultAppearance,
                quadding: quadding,
                options: options.Count == 0 ? null : options,
                selectedIndices: selectedIndices.Count == 0 ? null : selectedIndices,
                widgets: widgets.Count == 0 ? null : widgets.AsReadOnly(),
                valueOwnerKey: valueOwnerKey,
                defaultValueOwnerKey: defaultValueOwnerKey,
                hasValueEntry: hasValueEntry,
                hasDefaultValueEntry: hasDefaultValueEntry,
                richValue: richValue,
                richValuePlainText: richValuePlainText,
                richValueOwnerKey: richValueOwnerKey,
                hasRichValueEntry: hasRichValueEntry,
                actions: isWidget ? null : ReadWidgetActions(field, actionBudget, cancellationToken)) { HasUnreadableValue = hasUnreadableValue });
        }

        if (fieldKids.Count == 0) {
            return;
        }

        var childInherited = new PdfFormFieldInheritedState(fieldType, value, values, valueOwnerKey, hasValueEntry, defaultValue, defaultValues, defaultValueOwnerKey, hasDefaultValueEntry, flags, maxLength, defaultAppearance, quadding, options, selectedIndices, richValue, richValuePlainText, richValueOwnerKey, hasRichValueEntry) { HasUnreadableValue = hasUnreadableValue };
        for (int i = 0; i < fieldKids.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            ReadFormField(fieldKids[i], fullName, childInherited, result, visited, widgetPageNumbers, actionBudget, textStreams, ref nextDirectValueOwnerKey, depth + 1, cancellationToken);
        }
    }

    private sealed class PdfFormFieldInheritedState {
        internal static readonly PdfFormFieldInheritedState Empty = new PdfFormFieldInheritedState(null, null, Array.Empty<string>(), null, false, null, Array.Empty<string>(), null, false, null, null, null, null, Array.Empty<PdfFormFieldOption>(), Array.Empty<int>());

        internal static PdfFormFieldInheritedState FromAcroForm(string? defaultAppearance, int? quadding) {
            return string.IsNullOrEmpty(defaultAppearance) && !quadding.HasValue
                ? Empty
                : new PdfFormFieldInheritedState(null, null, Array.Empty<string>(), null, false, null, Array.Empty<string>(), null, false, null, null, defaultAppearance, quadding, Array.Empty<PdfFormFieldOption>(), Array.Empty<int>());
        }

        internal PdfFormFieldInheritedState(string? fieldType, string? value, IReadOnlyList<string> values, int? valueOwnerKey, bool hasValueEntry, string? defaultValue, IReadOnlyList<string> defaultValues, int? defaultValueOwnerKey, bool hasDefaultValueEntry, int? flags, int? maxLength, string? defaultAppearance, int? quadding, IReadOnlyList<PdfFormFieldOption> options, IReadOnlyList<int> selectedIndices, string? richValue = null, string? richValuePlainText = null, int? richValueOwnerKey = null, bool hasRichValueEntry = false) {
            FieldType = fieldType;
            Value = value;
            Values = values;
            ValueOwnerKey = valueOwnerKey;
            HasValueEntry = hasValueEntry;
            DefaultValue = defaultValue;
            DefaultValues = defaultValues;
            DefaultValueOwnerKey = defaultValueOwnerKey;
            HasDefaultValueEntry = hasDefaultValueEntry;
            Flags = flags;
            MaxLength = maxLength;
            DefaultAppearance = defaultAppearance;
            Quadding = quadding;
            Options = options;
            SelectedIndices = selectedIndices;
            RichValue = richValue;
            RichValuePlainText = richValuePlainText;
            RichValueOwnerKey = richValueOwnerKey;
            HasRichValueEntry = hasRichValueEntry;
        }

        internal string? FieldType { get; }

        internal string? Value { get; }

        internal IReadOnlyList<string> Values { get; }

        internal int? ValueOwnerKey { get; }

        internal bool HasValueEntry { get; }

        internal string? DefaultValue { get; }

        internal IReadOnlyList<string> DefaultValues { get; }

        internal int? DefaultValueOwnerKey { get; }

        internal bool HasDefaultValueEntry { get; }

        internal int? Flags { get; }

        internal int? MaxLength { get; }

        internal string? DefaultAppearance { get; }

        internal int? Quadding { get; }

        internal IReadOnlyList<PdfFormFieldOption> Options { get; }

        internal IReadOnlyList<int> SelectedIndices { get; }

        internal string? RichValue { get; }

        internal string? RichValuePlainText { get; }

        internal int? RichValueOwnerKey { get; }

        internal bool HasRichValueEntry { get; }

        internal bool HasUnreadableValue { get; set; }
    }

    private int? TryGetObjectNumber(PdfObject sourceObject, PdfDictionary resolvedDictionary, System.Threading.CancellationToken cancellationToken) {
        if (sourceObject is PdfReference reference) {
            return reference.ObjectNumber;
        }

        int foundObjectNumber = FindExactObjectNumberFor(resolvedDictionary, cancellationToken);
        return foundObjectNumber > 0 ? foundObjectNumber : null;
    }

    private bool TryReadFormWidget(PdfDictionary dictionary, string? fieldName, int? objectNumber, IReadOnlyDictionary<int, int> widgetPageNumbers, PdfFormWidgetActionReadBudget actionBudget, out PdfFormWidget? widget, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        widget = null;
        if (!IsWidget(dictionary)) {
            return false;
        }

        IReadOnlyList<PdfFormWidgetAction> actions = ReadWidgetActions(dictionary, actionBudget, cancellationToken);
        if (!TryReadRectangle(dictionary.Items.TryGetValue("Rect", out var rectObject) ? rectObject : null, out var rect)) {
            return false;
        }

        int? pageNumber = null;
        if (objectNumber.HasValue && widgetPageNumbers.TryGetValue(objectNumber.Value, out int foundPageNumber)) {
            pageNumber = foundPageNumber;
        }

        widget = new PdfFormWidget(
            objectNumber,
            fieldName,
            pageNumber,
            rect.X1,
            rect.Y1,
            rect.X2,
            rect.Y2,
            TryReadName(dictionary, "AS"),
            TryReadInteger(dictionary, "F"),
            ReadWidgetNormalAppearanceStates(dictionary, cancellationToken),
            actions);
        return true;
    }

    private IReadOnlyList<PdfFormWidgetAction> ReadWidgetActions(PdfDictionary widget, PdfFormWidgetActionReadBudget budget, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var actions = new List<PdfFormWidgetAction>();
        if (widget.Items.TryGetValue("A", out PdfObject? primaryAction)) {
            AddWidgetAction("A", primaryAction, actions, budget, new HashSet<int>(), depth: 0, cancellationToken);
        }

        if (widget.Items.TryGetValue("AA", out PdfObject? additionalActionsObject) &&
            ResolveObject(additionalActionsObject) is PdfDictionary additionalActions) {
            foreach (KeyValuePair<string, PdfObject> item in additionalActions.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!string.IsNullOrEmpty(item.Key)) {
                    AddWidgetAction(item.Key, item.Value, actions, budget, new HashSet<int>(), depth: 0, cancellationToken);
                }
            }
        }

        return actions.Count == 0 ? Array.Empty<PdfFormWidgetAction>() : actions.AsReadOnly();
    }

    private void AddWidgetAction(string triggerName, PdfObject actionObject, List<PdfFormWidgetAction> actions, PdfFormWidgetActionReadBudget budget, HashSet<int> visitedReferences, int depth, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.Limits.MaxObjectNestingDepth) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxObjectNestingDepth), _options.Limits.MaxObjectNestingDepth, depth);
        }

        HashSet<int> pathReferences = visitedReferences;
        if (actionObject is PdfReference reference) {
            if (!visitedReferences.Add(reference.ObjectNumber)) return;
            pathReferences = CopyReferencePath(visitedReferences, cancellationToken);
        }

        if (ResolveObject(actionObject) is not PdfDictionary action ||
            TryReadName(action, "S") is not string actionType ||
            string.IsNullOrEmpty(actionType)) {
            return;
        }

        budget.ActionCount++;
        if (budget.ActionCount > _options.Limits.MaxWidgetActions) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxWidgetActions), _options.Limits.MaxWidgetActions, budget.ActionCount);
        }

        string? javaScript = null;
        long sourceBytes = 0L;
        if (string.Equals(actionType, "JavaScript", StringComparison.Ordinal)) {
            budget.Count++;
            if (budget.Count > _options.Limits.MaxJavaScripts) {
                throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxJavaScripts), _options.Limits.MaxJavaScripts, budget.Count);
            }

            bool hasReadableSource = TryReadWidgetJavaScript(action, out javaScript, out sourceBytes, cancellationToken);
            budget.TotalBytes = checked(budget.TotalBytes + sourceBytes);
            if (budget.TotalBytes > _options.Limits.MaxTotalJavaScriptBytes) {
                throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxTotalJavaScriptBytes), _options.Limits.MaxTotalJavaScriptBytes, budget.TotalBytes);
            }
            if (!hasReadableSource) javaScript = null;
        }

        string? uri = string.Equals(actionType, "URI", StringComparison.Ordinal)
            ? TryReadText(action, "URI")
            : null;
        actions.Add(new PdfFormWidgetAction(
            triggerName,
            actionType,
            javaScript,
            uri,
            PdfActionPayloadFingerprint.Create(action, _objects, _options.Limits, cancellationToken),
            string.Equals(actionType, "JavaScript", StringComparison.Ordinal) ? sourceBytes : 0L));
        if (action.Items.TryGetValue("Next", out PdfObject? nextAction)) {
            AddWidgetNextActions(triggerName + ".Next", nextAction, actions, budget, pathReferences, depth + 1, cancellationToken);
        }
    }

    private void AddWidgetNextActions(string actionPath, PdfObject actionObject, List<PdfFormWidgetAction> actions, PdfFormWidgetActionReadBudget budget, HashSet<int> visitedReferences, int depth, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.Limits.MaxObjectNestingDepth) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxObjectNestingDepth), _options.Limits.MaxObjectNestingDepth, depth);
        }

        HashSet<int> pathReferences = visitedReferences;
        if (actionObject is PdfReference reference) {
            if (!visitedReferences.Add(reference.ObjectNumber)) return;
            pathReferences = CopyReferencePath(visitedReferences, cancellationToken);
        }

        PdfObject? resolved = ResolveObject(actionObject);
        if (resolved is PdfArray actionArray) {
            for (int index = 0; index < actionArray.Items.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                AddWidgetAction(
                    actionPath + "." + index.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    actionArray.Items[index],
                    actions,
                    budget,
                    CopyReferencePath(pathReferences, cancellationToken),
                    depth + 1,
                    cancellationToken);
            }
        } else if (resolved is PdfDictionary) {
            // The /Next reference is already present in this path's cycle guard. Pass the
            // resolved dictionary so AddWidgetAction does not reject the same reference twice.
            AddWidgetAction(actionPath, resolved, actions, budget, pathReferences, depth, cancellationToken);
        }
    }

    private bool TryReadWidgetJavaScript(PdfDictionary action, out string? javaScript, out long sourceBytes, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!action.Items.TryGetValue("JS", out PdfObject? sourceObject)) {
            javaScript = null;
            sourceBytes = 0L;
            return false;
        }

        int maximumBytes = _options.Limits.EffectiveJavaScriptBytes;
        PdfObject? source = ResolveObject(sourceObject);
        if (source is PdfStringObj text) {
            if (text.RawBytes.Length > maximumBytes) {
                throw PdfReadLimit.Exceeded(_options.Limits.EffectiveJavaScriptBytesName, maximumBytes, text.RawBytes.Length);
            }

            sourceBytes = text.RawBytes.LongLength;
            bool decoded = PdfJavaScriptStringEncoding.TryDecode(text.RawBytes, out javaScript!, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return decoded;
        }

        if (source is PdfStream stream) {
            try {
                byte[] decoded = _decodedStreamBudget.DecodeRequired(stream, _objects, maximumBytes, _options.Limits.EffectiveJavaScriptBytesName, cancellationToken);
                sourceBytes = decoded.LongLength;
                bool readable = PdfJavaScriptStringEncoding.TryDecode(decoded, out javaScript!, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                return readable;
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                throw;
            } catch (InvalidDataException) {
                javaScript = null;
                sourceBytes = 0L;
                return false;
            }
        }

        javaScript = null;
        sourceBytes = 0L;
        return false;
    }

    private sealed class PdfFormWidgetActionReadBudget {
        internal int ActionCount { get; set; }
        internal int Count { get; set; }
        internal long TotalBytes { get; set; }
    }

    private IReadOnlyList<string> ReadWidgetNormalAppearanceStates(PdfDictionary dictionary, System.Threading.CancellationToken cancellationToken) {
        if (!dictionary.Items.TryGetValue("AP", out var appearancesObject) ||
            ResolveObject(appearancesObject) is not PdfDictionary appearances ||
            !appearances.Items.TryGetValue("N", out var normalObject) ||
            ResolveObject(normalObject) is not PdfDictionary normalAppearances ||
            normalAppearances.Items.Count == 0) {
            return Array.Empty<string>();
        }

        if (normalAppearances.Items.Count > _options.Limits.MaxFormFieldAppearanceStates) {
            throw PdfReadLimit.Exceeded(
                nameof(_options.Limits.MaxFormFieldAppearanceStates),
                _options.Limits.MaxFormFieldAppearanceStates,
                normalAppearances.Items.Count);
        }

        var states = new List<string>();
        foreach (string state in normalAppearances.Items.Keys) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.IsNullOrEmpty(state)) {
                states.Add(state);
            }
        }

        if (states.Count == 0) {
            return Array.Empty<string>();
        }

        try {
            states.Sort((left, right) => {
                cancellationToken.ThrowIfCancellationRequested();
                return PdfStringComparison.CompareOrdinal(left, right, cancellationToken);
            });
        } catch (InvalidOperationException error) when (error.InnerException is OperationCanceledException) {
            cancellationToken.ThrowIfCancellationRequested();
            throw;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return states.AsReadOnly();
    }

    private static bool IsWidget(PdfDictionary dictionary) {
        return dictionary.Items.TryGetValue("Subtype", out var subtype) &&
            subtype is PdfName name &&
            string.Equals(name.Name, "Widget", StringComparison.Ordinal);
    }

    private bool HasOwnFieldName(PdfDictionary dictionary) {
        return TryReadText(dictionary, "T") is not null;
    }

    private bool TryReadRectangle(PdfObject? obj, out (double X1, double Y1, double X2, double Y2) rect) {
        rect = default;
        var array = ResolveArray(obj);
        if (array is null || array.Items.Count < 4) {
            return false;
        }

        if (ResolveObject(array.Items[0]) is not PdfNumber x1 ||
            ResolveObject(array.Items[1]) is not PdfNumber y1 ||
            ResolveObject(array.Items[2]) is not PdfNumber x2 ||
            ResolveObject(array.Items[3]) is not PdfNumber y2) {
            return false;
        }

        double left = Math.Min(x1.Value, x2.Value);
        double right = Math.Max(x1.Value, x2.Value);
        double bottom = Math.Min(y1.Value, y2.Value);
        double top = Math.Max(y1.Value, y2.Value);
        if (double.IsNaN(left) || double.IsInfinity(left) ||
            double.IsNaN(right) || double.IsInfinity(right) ||
            double.IsNaN(bottom) || double.IsInfinity(bottom) ||
            double.IsNaN(top) || double.IsInfinity(top) ||
            right <= left ||
            top <= bottom) {
            return false;
        }

        rect = (left, bottom, right, top);
        return true;
    }
}
