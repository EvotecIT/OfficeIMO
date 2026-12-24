namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    private static readonly System.Threading.AsyncLocal<Action?> HiddenOptionalContentInspectionObserver =
        new System.Threading.AsyncLocal<Action?>();
    private static readonly System.Threading.AsyncLocal<Action?> OptionalContentUsageInspectionObserver =
        new System.Threading.AsyncLocal<Action?>();

    internal static Action? HiddenOptionalContentInspectionObserverForTesting {
        get => HiddenOptionalContentInspectionObserver.Value;
        set => HiddenOptionalContentInspectionObserver.Value = value;
    }

    internal bool IsHiddenOptionalContent(PdfDictionary? sourceDictionary) {
        if (sourceDictionary is null ||
            !sourceDictionary.Items.TryGetValue("OC", out PdfObject? optionalContentObject)) {
            return false;
        }

        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        PdfPageOptionalContentVisibility? visibility = GetOptionalContentVisibility(pageResources);
        return visibility?.HasUnsupportedViewUsageApplications == false &&
            visibility.IsHidden(optionalContentObject);
    }

    internal bool HasUnsupportedOptionalContentViewUsageApplications() {
        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        return GetOptionalContentVisibility(pageResources)?.HasUnsupportedViewUsageApplications == true;
    }

    internal static Action? OptionalContentUsageInspectionObserverForTesting {
        get => OptionalContentUsageInspectionObserver.Value;
        set => OptionalContentUsageInspectionObserver.Value = value;
    }

    internal bool HasOptionalContentUsage(System.Threading.CancellationToken cancellationToken = default) =>
        HasOptionalContentUsage(hiddenOnly: false, cancellationToken);

    internal bool HasOptionalContentUsage(bool hiddenOnly, System.Threading.CancellationToken cancellationToken,
        bool printableAnnotationsOnly = false, bool unsupportedOnly = false) {
        cancellationToken.ThrowIfCancellationRequested();
        OptionalContentUsageInspectionObserverForTesting?.Invoke();
        if (HasRelevantOptionalContentEntry(PageDictionary, hiddenOnly, unsupportedOnly)) return true;

        PdfDictionary? resources = ResolveDictionary(GetInheritedValue("Resources"));
        var activeStreams = new HashSet<PdfStream>();
        var budget = new PageContentBudget(this, cancellationToken);
        var type3GlyphBudget = new Type3GlyphBudget(_limits.MaxType3GlyphInvocationsPerPage);
        PdfContentSource content = GetContentStreamSequence(budget).Source;
        if (!(!hiddenOnly && !unsupportedOnly && CannotReachOptionalContent(content, resources)) &&
            ContentUsesOptionalContent(
                content,
                resources,
                activeStreams,
                budget,
                type3GlyphBudget,
                depth: 0, hiddenOnly, unsupportedOnly)) return true;

        PdfArray? annotations = ResolveArray(
            PageDictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject) ? annotationsObject : null);
        if (annotations == null) return false;
        EnsureAnnotationBudget(annotations);
        for (int index = 0; index < annotations.Items.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? annotation = ResolveDictionary(annotations.Items[index]);
            if (annotation == null) continue;
            if (printableAnnotationsOnly && !IsPrintableAnnotation(annotation)) continue;
            if (HasRelevantOptionalContentEntry(annotation, hiddenOnly, unsupportedOnly)) return true;
            if (TryGetNormalAppearanceStream(annotation, out PdfStream appearanceStream) &&
                AnnotationAppearanceUsesOptionalContent(
                    appearanceStream,
                    resources,
                    activeStreams,
                    budget,
                    type3GlyphBudget, hiddenOnly, unsupportedOnly)) return true;
        }

        return false;
    }

    /// <summary>
    /// True when page content can hold no optional-content usage, without interpreting it: no <c>/OC</c> marked-content
    /// tag can be written (the bytes hold neither <c>OC</c> nor a <c>#</c> name escape), no image resource carries
    /// <c>/OC</c>, and the resources name nothing the content pass would follow into another stream (form or pattern
    /// streams, soft-mask groups, Type 3 glyphs, or a font chosen through a graphics state).
    /// </summary>
    private bool CannotReachOptionalContent(PdfContentSource content, PdfDictionary? resources) {
        if (content.IndexOf("OC") >= 0 || content.IndexOf("#") >= 0) return false;
        if (resources is null) return true;
        if (HasEntries(resources, "Pattern")) return false;
        if (ResolveDictionary(resources.Items.TryGetValue("XObject", out PdfObject? xObjectsObject) ? xObjectsObject : null) is PdfDictionary xObjects) {
            // An invoked image counts only through its own /OC entry; forms would need their content read.
            foreach (KeyValuePair<string, PdfObject> entry in xObjects.Items) {
                if (PdfObjectLookup.ResolveChain(_objects, entry.Value) is not PdfStream xObject ||
                    PdfObjectLookup.ResolveChain(_objects, xObject.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null)
                        is not PdfName { Name: "Image" } ||
                    xObject.Dictionary.Items.ContainsKey("PatternType") ||
                    HasEffectiveOptionalContentEntry(xObject.Dictionary)) return false;
            }
        }
        if (ResolveDictionary(resources.Items.TryGetValue("ExtGState", out PdfObject? statesObject) ? statesObject : null) is PdfDictionary states) {
            foreach (KeyValuePair<string, PdfObject> entry in states.Items) {
                if (ResolveDictionary(entry.Value) is PdfDictionary state &&
                    (state.Items.ContainsKey("SMask") || state.Items.ContainsKey("Font"))) return false;
            }
        }
        if (ResolveDictionary(resources.Items.TryGetValue("Font", out PdfObject? fontsObject) ? fontsObject : null) is PdfDictionary fonts) {
            foreach (KeyValuePair<string, PdfObject> entry in fonts.Items) {
                if (ResolveDictionary(entry.Value) is not PdfDictionary font) continue;
                if (PdfObjectLookup.ResolveChain(_objects, font.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null)
                    is not PdfName { Name: not "Type3" }) return false;
            }
        }
        return true;

        bool HasEntries(PdfDictionary dictionary, string key) =>
            ResolveDictionary(dictionary.Items.TryGetValue(key, out PdfObject? value) ? value : null) is { Items.Count: > 0 };
    }

    private bool IsPrintableAnnotation(PdfDictionary annotation) {
        PdfObject? flagsObject = annotation.Items.TryGetValue("F", out PdfObject? value) ? ResolveObject(value) : null;
        if (flagsObject is not PdfNumber flags) return false;
        int bits = (int)flags.Value;
        return (bits & 4) != 0 && (bits & 2) == 0;
    }

    private bool AnnotationAppearanceUsesOptionalContent(
        PdfStream appearanceStream,
        PdfDictionary? pageResources,
        HashSet<PdfStream> activeStreams,
        PageContentBudget budget,
        Type3GlyphBudget type3GlyphBudget, bool hiddenOnly, bool unsupportedOnly) {
        if (HasRelevantOptionalContentEntry(appearanceStream.Dictionary, hiddenOnly, unsupportedOnly)) return true;
        if (!TryEnterStream(appearanceStream, activeStreams, budget)) return false;
        try {
            PdfDictionary? appearanceResources = ResolveDictionary(
                appearanceStream.Dictionary.Items.TryGetValue("Resources", out PdfObject? resourcesObject)
                    ? resourcesObject
                    : null) ?? pageResources;
            return ContentUsesOptionalContent(
                PdfEncoding.Latin1GetString(budget.Decode(appearanceStream)),
                appearanceResources,
                activeStreams,
                budget,
                type3GlyphBudget,
                depth: 1, hiddenOnly, unsupportedOnly);
        } finally {
            activeStreams.Remove(appearanceStream);
        }
    }

    private bool ContentUsesOptionalContent(
        PdfContentSource content,
        PdfDictionary? resources,
        HashSet<PdfStream> activeStreams,
        PageContentBudget budget,
        Type3GlyphBudget type3GlyphBudget,
        int depth, bool hiddenOnly, bool unsupportedOnly) {
        EnsureContentNestingBudget(depth);
        bool found = false;
        PdfPageOptionalContentVisibility? visibility = hiddenOnly || unsupportedOnly ? GetOptionalContentVisibility(resources) : null;
        string? fontName = null;
        var fontStack = new Stack<string?>();
        var drawnNames = new HashSet<string>(StringComparer.Ordinal);
        PdfFontResourceSet? fontResources = null;
        Dictionary<PdfDictionary, string> declaredFontNames = GetDeclaredFontNames(resources);
        PdfContentStreamInterpreter.Interpret(content, _limits.MaxContentOperations, operation => {
            budget.CancellationToken.ThrowIfCancellationRequested();
            if (found) return;

            if (operation.Name == "BDC") {
                int tagIndex = operation.Operands.Count - 2;
                if (tagIndex >= 0 && operation.Operands[tagIndex] is string tag &&
                    string.Equals(tag, "OC", StringComparison.Ordinal)) {
                    if (unsupportedOnly ? IsUnsupportedMarkedContent(operation, visibility)
                        : !hiddenOnly || IsHiddenMarkedContent(operation, visibility)) found = true;
                }
                return;
            }

            switch (operation.Name) {
                case "q":
                    fontStack.Push(fontName);
                    return;
                case "Q":
                    fontName = fontStack.Count > 0 ? fontStack.Pop() : null;
                    return;
                case "Tf" when operation.Operands.Count == 2 && operation.Operands[0] is string selectedFont:
                    fontName = selectedFont;
                    return;
                case "Tj": case "TJ": case "'": case "\"":
                    if (fontName is string activeFontName &&
                        (fontResources ??= _fontResourceCache.GetOrCreate(resources, _objects)).Fonts
                            .TryGetValue(activeFontName, out PdfFontResource? font) &&
                        font.Type3 is PdfType3FontResource type3) {
                        foreach (byte[] bytes in GetShownTextBytes(operation)) {
                            for (int index = 0; index < bytes.Length && !found; index++) {
                                type3GlyphBudget.Consume(1);
                                if (type3.TryGetGlyph(bytes[index], out PdfStream glyph)) {
                                    found = Type3GlyphUsesOptionalContent(
                                        glyph,
                                        type3.Resources,
                                        activeStreams,
                                        budget,
                                        type3GlyphBudget,
                                        depth + 1, hiddenOnly, unsupportedOnly);
                                }
                            }
                            if (found) break;
                        }
                    }
                    return;
            }

            if (resources == null || operation.Operands.Count == 0) return;
            string? name = operation.Operands[operation.Operands.Count - 1] as string;
            if (name == null) return;
            if (operation.Name == "Do") {
                if (!drawnNames.Add(name)) return;
                PdfDictionary? xObjects = ResolveDictionary(
                    resources.Items.TryGetValue("XObject", out PdfObject? xObjectsObject) ? xObjectsObject : null);
                if (xObjects?.Items.TryGetValue(name, out PdfObject? xObject) == true &&
                    PdfObjectLookup.ResolveChain(_objects, xObject) is PdfStream stream) {
                    found = StreamUsesOptionalContent(stream, resources, activeStreams, budget,
                        type3GlyphBudget, depth + 1, hiddenOnly, unsupportedOnly);
                }
                return;
            }

            if (operation.Name == "gs") {
                PdfDictionary? graphicsStates = ResolveDictionary(
                    resources.Items.TryGetValue("ExtGState", out PdfObject? graphicsStatesObject)
                        ? graphicsStatesObject
                        : null);
                PdfDictionary? graphicsState = ResolveDictionary(
                    graphicsStates?.Items.TryGetValue(name, out PdfObject? graphicsStateObject) == true
                        ? graphicsStateObject
                        : null);
                fontResources ??= _fontResourceCache.GetOrCreate(resources, _objects);
                if (graphicsState != null &&
                    TryReadExtGStateFont(graphicsState, declaredFontNames,
                        fontResources.Decoders, fontResources.WidthProviders, fontResources.Fonts,
                        out string? graphicsStateFont, out _) &&
                    !string.IsNullOrEmpty(graphicsStateFont)) {
                    fontName = graphicsStateFont;
                }
                PdfDictionary? softMask = ResolveDictionary(
                    graphicsState?.Items.TryGetValue("SMask", out PdfObject? softMaskObject) == true
                        ? softMaskObject
                        : null);
                if (PdfObjectLookup.ResolveChain(
                        _objects,
                        softMask?.Items.TryGetValue("G", out PdfObject? groupObject) == true
                            ? groupObject
                            : null) is PdfStream group) {
                    found = StreamUsesOptionalContent(group, resources, activeStreams, budget,
                        type3GlyphBudget, depth + 1, hiddenOnly, unsupportedOnly);
                }
                return;
            }

            if (operation.Name is "scn" or "SCN") {
                PdfDictionary? patterns = ResolveDictionary(
                    resources.Items.TryGetValue("Pattern", out PdfObject? patternsObject) ? patternsObject : null);
                if (patterns?.Items.TryGetValue(name, out PdfObject? patternObject) == true &&
                    PdfObjectLookup.ResolveChain(_objects, patternObject) is PdfStream pattern) {
                    found = StreamUsesOptionalContent(pattern, resources, activeStreams, budget,
                        type3GlyphBudget, depth + 1, hiddenOnly, unsupportedOnly);
                }
            }
        },
        inlineImageComponentCount: name => GetDeclaredColorSpaceComponentCount(resources, name),
        maxNestingDepth: _limits.MaxContentNestingDepth,
        maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
        maxOperands: _limits.MaxContentOperands,
        inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array));
        return found;
    }

    private bool Type3GlyphUsesOptionalContent(
        PdfStream glyph,
        PdfDictionary? resources,
        HashSet<PdfStream> activeStreams,
        PageContentBudget budget,
        Type3GlyphBudget type3GlyphBudget,
        int depth, bool hiddenOnly, bool unsupportedOnly) {
        if (HasRelevantOptionalContentEntry(glyph.Dictionary, hiddenOnly, unsupportedOnly)) return true;
        if (!TryEnterStream(glyph, activeStreams, budget)) return false;
        try {
            return ContentUsesOptionalContent(
                PdfEncoding.Latin1GetString(budget.Decode(glyph)),
                resources,
                activeStreams,
                budget,
                type3GlyphBudget,
                depth, hiddenOnly, unsupportedOnly);
        } finally {
            activeStreams.Remove(glyph);
        }
    }

    private bool StreamUsesOptionalContent(
        PdfStream stream,
        PdfDictionary? inheritedResources,
        HashSet<PdfStream> activeStreams,
        PageContentBudget budget,
        Type3GlyphBudget type3GlyphBudget,
        int depth, bool hiddenOnly, bool unsupportedOnly) {
        if (HasRelevantOptionalContentEntry(stream.Dictionary, hiddenOnly, unsupportedOnly)) return true;
        string? subtype = (PdfObjectLookup.ResolveChain(
            _objects,
            stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtypeObject) ? subtypeObject : null) as PdfName)?.Name;
        int? patternType = TryReadInteger(
            stream.Dictionary.Items.TryGetValue("PatternType", out PdfObject? patternTypeObject)
                ? patternTypeObject
                : null);
        if (subtype != "Form" && patternType != 1) return false;
        if (!TryEnterStream(stream, activeStreams, budget)) return false;
        PdfDictionary? resources = ResolveFormResources(stream, inheritedResources);
        int skippedBefore = budget.StreamsSkippedInsideThemselves;
        bool isNew = false;
        try {
            // The search stops at the first match, so a stream already read with these resources has none.
            isNew = budget.VisitedForms.Add((stream, resources));
            return isNew && ContentUsesOptionalContent(
                PdfEncoding.Latin1GetString(budget.Decode(stream)),
                resources,
                activeStreams,
                budget,
                type3GlyphBudget,
                depth, hiddenOnly, unsupportedOnly);
        } finally {
            activeStreams.Remove(stream);
            // What was skipped here can still be drawn where the outer stream is not active, so read this one again there.
            if (isNew && budget.StreamsSkippedInsideThemselves != skippedBefore) budget.VisitedForms.Remove((stream, resources));
        }
    }

    /// <summary>A stream is not drawn again inside itself, whichever resources its names would be looked up in.</summary>
    private static bool TryEnterStream(PdfStream stream, HashSet<PdfStream> activeStreams, PageContentBudget budget) {
        if (activeStreams.Add(stream)) return true;
        budget.StreamsSkippedInsideThemselves++;
        return false;
    }

    private bool HasEffectiveOptionalContentEntry(PdfDictionary dictionary) =>
        dictionary.Items.TryGetValue("OC", out PdfObject? optionalContentObject) &&
        PdfObjectLookup.ResolveChain(_objects, optionalContentObject) is not null and not PdfNull;

    private bool HasRelevantOptionalContentEntry(PdfDictionary dictionary, bool hiddenOnly, bool unsupportedOnly) =>
        unsupportedOnly ? IsUnsupportedOptionalContent(dictionary) :
        hiddenOnly ? IsHiddenOptionalContent(dictionary) : HasEffectiveOptionalContentEntry(dictionary);

    private bool IsUnsupportedOptionalContent(PdfDictionary dictionary) {
        if (!dictionary.Items.TryGetValue("OC", out PdfObject? value)) return false;
        PdfDictionary? resources = ResolveDictionary(GetInheritedValue("Resources"));
        return GetOptionalContentVisibility(resources)?.IsUnsupported(value) == true;
    }

    private bool IsDefinitelyPrintVisible(PdfDictionary dictionary, PdfDictionary? resources) {
        if (!dictionary.Items.TryGetValue("OC", out PdfObject? value)) return true;
        PdfObject? resolved = PdfObjectLookup.ResolveChain(_objects, value);
        if (resolved is PdfNull) return true;
        if (resolved is null) return false;
        PdfPageOptionalContentVisibility? visibility = GetOptionalContentVisibility(resources);
        return visibility != null && !visibility.HasUnsupportedViewUsageApplications &&
            !visibility.IsUnsupported(value) && !visibility.IsInvalid(value) && !visibility.IsHidden(value);
    }

    private static bool IsDefinitelyPrintVisible(PdfContentOperation operation,
        PdfPageOptionalContentVisibility? visibility) {
        object? property = operation.Operands.Count > 0 ? operation.Operands[operation.Operands.Count - 1] : null;
        if (property is not string and not PdfInlineOptionalContentReferences &&
            property is not PdfContentDictionary { OptionalContentReferences: not null }) return false;
        return visibility != null && !visibility.HasUnsupportedViewUsageApplications &&
            !IsUnsupportedMarkedContent(operation, visibility) && !IsHiddenMarkedContent(operation, visibility);
    }

    internal static bool TryResolveGraphicsStateFont(PdfDictionary graphicsState, PdfDictionary? resources,
        Dictionary<int, PdfIndirectObject> objects, System.Threading.CancellationToken cancellationToken,
        out PdfDictionary? font) {
        font = null;
        if (!graphicsState.Items.TryGetValue("Font", out PdfObject? selection)) return true;
        PdfObject? resolvedSelection = PdfObjectLookup.ResolveChainCancellable(objects, selection, cancellationToken);
        if (resolvedSelection is PdfNull) return true;
        if (resolvedSelection is not PdfArray values || values.Items.Count != 2 ||
            PdfObjectLookup.ResolveChainCancellable(objects, values.Items[1], cancellationToken) is not PdfNumber size ||
            double.IsNaN(size.Value) || double.IsInfinity(size.Value) || size.Value < 0D) return false;
        PdfObject? fontValue = PdfObjectLookup.ResolveChainCancellable(objects, values.Items[0], cancellationToken);
        if (fontValue is PdfName name) {
            if (PdfObjectLookup.ResolveChainCancellable(objects,
                    resources?.Items.TryGetValue("Font", out PdfObject? fontsObject) == true ? fontsObject : null,
                    cancellationToken)
                is not PdfDictionary fonts) return false;
            fontValue = PdfObjectLookup.ResolveChainCancellable(objects,
                fonts.Items.TryGetValue(name.Name, out PdfObject? namedFont) ? namedFont : null,
                cancellationToken);
        }
        font = fontValue as PdfDictionary;
        return font != null;
    }

    internal Dictionary<PdfDictionary, HashSet<int>> GetDefinitePrintVisibleFontResources(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var fonts = new Dictionary<PdfDictionary, HashSet<int>>();
        PdfDictionary? resources = ResolveDictionary(GetInheritedValue("Resources"));
        if (!IsDefinitelyPrintVisible(PageDictionary, resources)) return fonts;
        var budget = new PageContentBudget(this, cancellationToken);
        var activeForms = new HashSet<PdfStream>();
        Scan(GetContentStreamContent(budget), resources, initialFont: null, depth: 0);
        PdfArray? annotations = ResolveArray(
            PageDictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject) ? annotationsObject : null);
        if (annotations != null) {
            EnsureAnnotationBudget(annotations);
            foreach (PdfObject item in annotations.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfDictionary? annotation = ResolveDictionary(item);
                if (annotation == null || !IsPrintableAnnotation(annotation) ||
                    !IsDefinitelyPrintVisible(annotation, resources) ||
                    !TryGetNormalAppearanceStream(annotation, out PdfStream appearanceStream) ||
                    !IsDefinitelyPrintVisible(appearanceStream.Dictionary, resources) ||
                    !activeForms.Add(appearanceStream)) continue;
                try {
                    PdfDictionary? appearanceResources = ResolveDictionary(
                        appearanceStream.Dictionary.Items.TryGetValue("Resources", out PdfObject? appearanceResource)
                            ? appearanceResource : null) ?? resources;
                    Scan(PdfEncoding.Latin1GetString(budget.Decode(appearanceStream)), appearanceResources,
                        initialFont: null, depth: 1);
                } finally { activeForms.Remove(appearanceStream); }
            }
        }
        return fonts;

        void Scan(string content, PdfDictionary? currentResources, PdfDictionary? initialFont, int depth) {
            EnsureContentNestingBudget(depth);
            PdfDictionary? fontResources = ResolveDictionary(currentResources?.Items.TryGetValue("Font", out PdfObject? fontObject) == true
                ? fontObject : null);
            PdfDictionary? graphicsStates = ResolveDictionary(currentResources?.Items.TryGetValue("ExtGState", out PdfObject? statesObject) == true
                ? statesObject : null);
            PdfDictionary? xObjects = ResolveDictionary(currentResources?.Items.TryGetValue("XObject", out PdfObject? xObject) == true
                ? xObject : null);
            PdfDictionary? selectedFont = initialFont;
            var savedFonts = new Stack<PdfDictionary?>();
            var markedContent = new Stack<bool>();
            int layeredDepth = 0;
            bool inText = false;
            PdfPageOptionalContentVisibility? visibility = GetOptionalContentVisibility(currentResources);
            PdfContentStreamInterpreter.Interpret(content, _limits.MaxContentOperations, operation => {
                cancellationToken.ThrowIfCancellationRequested();
                switch (operation.Name) {
                    case "BDC":
                        bool isLayer = operation.Operands.Count > 1 &&
                            operation.Operands[operation.Operands.Count - 2] is string tag && tag == "OC";
                        bool excludedLayer = isLayer && !IsDefinitelyPrintVisible(operation, visibility);
                        markedContent.Push(excludedLayer);
                        if (excludedLayer) layeredDepth++;
                        return;
                    case "BMC": markedContent.Push(false); return;
                    case "EMC":
                        if (markedContent.Count > 0 && markedContent.Pop()) layeredDepth--;
                        return;
                    case "q": savedFonts.Push(selectedFont); return;
                    case "Q": selectedFont = savedFonts.Count > 0 ? savedFonts.Pop() : null; return;
                    case "BT": inText = true; return;
                    case "ET": inText = false; return;
                }
                if (operation.HasInvalidOperands) return;
                if (operation.Name == "Tf" && inText && operation.Operands.Count == 2 &&
                    operation.Operands[0] is string fontName) {
                    selectedFont = ResolveDictionary(fontResources?.Items.TryGetValue(fontName, out PdfObject? font) == true ? font : null);
                    return;
                }
                if (operation.Name == "gs" && operation.Operands.Count == 1 &&
                    operation.Operands[0] is string stateName &&
                    ResolveDictionary(graphicsStates?.Items.TryGetValue(stateName, out PdfObject? stateObject) == true
                        ? stateObject : null) is PdfDictionary state &&
                    TryResolveGraphicsStateFont(state, currentResources, _objects, cancellationToken,
                        out PdfDictionary? graphicsStateFont) &&
                    graphicsStateFont != null) {
                    selectedFont = graphicsStateFont;
                    return;
                }
                if (layeredDepth != 0) return;
                if (inText && operation.Name is "Tj" or "TJ" or "'" or "\"" && selectedFont != null) {
                    if (!PdfPrintProductionColorInspector.TryGetShownTextBytes(operation, out List<byte[]> shownText) ||
                        shownText.All(static bytes => bytes.Length == 0)) return;
                    if (!fonts.TryGetValue(selectedFont, out HashSet<int>? codes)) {
                        codes = new HashSet<int>();
                        fonts.Add(selectedFont, codes);
                    }
                    foreach (byte[] text in shownText) {
                        foreach (byte character in text) codes.Add(character);
                    }
                }
                if (operation.Name != "Do" || operation.Operands.Count != 1 ||
                    operation.Operands[0] is not string name ||
                    PdfObjectLookup.ResolveChain(_objects, xObjects?.Items.TryGetValue(name, out PdfObject? formObject) == true
                        ? formObject : null) is not PdfStream form ||
                    !IsDefinitelyPrintVisible(form.Dictionary, currentResources) ||
                    (ResolveObject(form.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null) as PdfName)?.Name != "Form" ||
                    !activeForms.Add(form)) return;
                try {
                    PdfDictionary? formResources = ResolveDictionary(form.Dictionary.Items.TryGetValue("Resources", out PdfObject? formResource)
                        ? formResource : null) ?? currentResources;
                    Scan(PdfEncoding.Latin1GetString(budget.Decode(form)), formResources,
                        selectedFont, depth + 1);
                } finally { activeForms.Remove(form); }
            }, maxNestingDepth: _limits.MaxContentNestingDepth, maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth, maxOperands: _limits.MaxContentOperands);
        }
    }

    internal HashSet<PdfContentOrderKey> GetDefinitePrintVisibleImageContentOrderKeys(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var keys = new HashSet<PdfContentOrderKey>();
        PdfDictionary? resources = ResolveDictionary(GetInheritedValue("Resources"));
        if (!IsDefinitelyPrintVisible(PageDictionary, resources)) return keys;
        var budget = new PageContentBudget(this, cancellationToken);
        var activeForms = new HashSet<PdfStream>();
        Scan(GetContentStreamContent(budget), resources, PdfContentOrderKey.Root, 0);
        return keys;

        void Scan(string content, PdfDictionary? currentResources, PdfContentOrderKey prefix, int depth) {
            EnsureContentNestingBudget(depth);
            PdfDictionary? xObjects = ResolveDictionary(currentResources?.Items.TryGetValue("XObject", out PdfObject? xObjectsObject) == true
                ? xObjectsObject : null);
            var markedContent = new Stack<bool>();
            int layeredDepth = 0;
            PdfPageOptionalContentVisibility? visibility = GetOptionalContentVisibility(currentResources);
            PdfContentStreamInterpreter.Interpret(content, _limits.MaxContentOperations, operation => {
                cancellationToken.ThrowIfCancellationRequested();
                if (operation.Name == "BDC") {
                    bool isLayer = operation.Operands.Count > 1 &&
                        operation.Operands[operation.Operands.Count - 2] is string tag && tag == "OC";
                    bool excludedLayer = isLayer && !IsDefinitelyPrintVisible(operation, visibility);
                    markedContent.Push(excludedLayer);
                    if (excludedLayer) layeredDepth++;
                    return;
                }
                if (operation.Name == "BMC") { markedContent.Push(false); return; }
                if (operation.Name == "EMC") {
                    if (markedContent.Count > 0 && markedContent.Pop()) layeredDepth--;
                    return;
                }
                if (layeredDepth != 0 || operation.HasInvalidOperands) return;
                PdfContentOrderKey key = prefix.Append(operation.OperatorOffset);
                if (operation.InlineImage is not null) { keys.Add(key); return; }
                if (operation.Name != "Do" || operation.Operands.Count == 0 ||
                    operation.Operands[operation.Operands.Count - 1] is not string name) return;
                if (PdfObjectLookup.ResolveChain(_objects,
                        xObjects?.Items.TryGetValue(name, out PdfObject? xObject) == true ? xObject : null) is not PdfStream stream ||
                    !IsDefinitelyPrintVisible(stream.Dictionary, currentResources)) return;
                string? subtype = (ResolveObject(stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtypeObject)
                    ? subtypeObject : null) as PdfName)?.Name;
                if (subtype == "Image") {
                    keys.Add(key);
                } else if (subtype == "Form" && activeForms.Add(stream)) {
                    try {
                        PdfDictionary? formResources = ResolveDictionary(stream.Dictionary.Items.TryGetValue("Resources", out PdfObject? formResourceObject)
                            ? formResourceObject : null) ?? currentResources;
                        Scan(WrapFormContentWithBoundingBoxClip(PdfEncoding.Latin1GetString(budget.Decode(stream)), stream.Dictionary),
                            formResources, key, depth + 1);
                    } finally { activeForms.Remove(stream); }
                }
            }, maxNestingDepth: _limits.MaxContentNestingDepth, maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth, maxOperands: _limits.MaxContentOperands);
        }
    }

    private static bool IsHiddenMarkedContent(PdfContentOperation operation, PdfPageOptionalContentVisibility? visibility) {
        object? property = operation.Operands.Count > 0 ? operation.Operands[operation.Operands.Count - 1] : null;
        return (property is string name && visibility?.IsHidden(name) == true) ||
            (property is PdfInlineOptionalContentReferences references && visibility?.IsHidden(references) == true) ||
            (property is PdfContentDictionary dictionary && dictionary.OptionalContentReferences is not null &&
                visibility?.IsHidden(dictionary.OptionalContentReferences) == true);
    }

    private static bool IsUnsupportedMarkedContent(PdfContentOperation operation, PdfPageOptionalContentVisibility? visibility) {
        object? property = operation.Operands.Count > 0 ? operation.Operands[operation.Operands.Count - 1] : null;
        return (property is string name && (visibility == null || visibility.HasInvalidProperty(name) || visibility.IsUnsupported(name))) ||
            (property is PdfInlineOptionalContentReferences references &&
                (visibility == null || !references.IsMembershipDictionary ||
                 visibility.HasInvalidMembershipReferences(references) || visibility.IsUnsupported(references))) ||
            (property is PdfContentDictionary dictionary && dictionary.OptionalContentReferences is not null &&
                (visibility == null || !dictionary.OptionalContentReferences.IsMembershipDictionary ||
                 visibility.HasInvalidMembershipReferences(dictionary.OptionalContentReferences) ||
                 visibility.IsUnsupported(dictionary.OptionalContentReferences)));
    }

    internal IReadOnlyList<PdfTextSpan> GetHiddenOptionalContentTextSpans(bool includeArtifactText) {
        HiddenOptionalContentInspectionObserver.Value?.Invoke();
        if (HasUnsupportedOptionalContentViewUsageApplications()) {
            return Array.Empty<PdfTextSpan>();
        }

        IReadOnlyList<PdfTextSpan> visible = GetTextSpans(includeArtifactText, default);
        IReadOnlyList<PdfTextSpan> includingHidden = GetTextSpans(
            includeArtifactText,
            default,
            includeHiddenOptionalContent: true);
        var visibleKeys = new HashSet<PdfContentOrderKey>(visible
            .Select(static span => span.ContentOrderKey)
            .OfType<PdfContentOrderKey>());
        return includingHidden
            .Where(span => span.ContentOrderKey is not null && !visibleKeys.Contains(span.ContentOrderKey))
            .ToArray();
    }

    internal IReadOnlyList<PdfTextSpan> GetTextSpansIncludingHiddenOptionalContent(bool requireMappedText = false, bool ignoreActualText = false) =>
        GetTextSpans(_includeArtifactText, default, includeHiddenOptionalContent: true, requireMappedText: requireMappedText, ignoreActualText: ignoreActualText);
}
