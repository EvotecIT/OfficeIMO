using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class ResourceResolver {
    public static Dictionary<string, PdfFontResource> GetFontsForPage(PdfDictionary page, Dictionary<int, PdfIndirectObject> objects) {
        var dict = GetInheritedDictionary(page, "Resources", objects);
        return GetFontsForResources(dict, objects);
    }

    public static Dictionary<string, PdfFontResource> GetFontsForResources(PdfDictionary? resources, Dictionary<int, PdfIndirectObject> objects) =>
        GetFontsForResources(resources, objects, fontFactory: null);

    internal static PdfFontResourceSet CreateFontResourceSet(
        PdfDictionary resources,
        Dictionary<int, PdfIndirectObject> objects,
        Func<string, PdfDictionary, Dictionary<int, PdfIndirectObject>, PdfFontResource>? fontFactory = null) {
        Dictionary<string, PdfFontResource> fonts = GetFontsForResources(resources, objects, fontFactory);
        return new PdfFontResourceSet(
            fonts,
            GetBudgetedFontDecoders(fonts),
            GetFontWidthProviders(resources, objects, fonts));
    }

    internal static Dictionary<string, PdfFontResource> GetFontsForResources(
        PdfDictionary? resources,
        Dictionary<int, PdfIndirectObject> objects,
        Func<string, PdfDictionary, Dictionary<int, PdfIndirectObject>, PdfFontResource>? fontFactory) {
        var fonts = new Dictionary<string, PdfFontResource>(StringComparer.Ordinal);
        if (resources is null || !resources.Items.TryGetValue("Font", out PdfObject? fontDictionaryObject)) return fonts;
        PdfDictionary? fontDictionary = ResolveDict(fontDictionaryObject, objects);
        if (fontDictionary is null) return fonts;
        foreach (KeyValuePair<string, PdfObject> fontEntry in fontDictionary.Items) {
            string resourceName = fontEntry.Key;
            PdfDictionary? font = ResolveDict(fontEntry.Value, objects);
            if (font is null) continue;
            PdfFontResource created = fontFactory?.Invoke(resourceName, font, objects) ?? CreateFontResource(resourceName, font, objects);
            fonts[resourceName] = created.Type3 is { InheritsResources: true } glyphs ? new PdfFontResource(resourceName, created, type3: glyphs.WithResources(resources)) : created;
        }
        return fonts;
    }

    public static Dictionary<string, System.Func<byte[], string>> GetFontDecoders(
        PdfDictionary page,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedTextCharacters = PdfReadLimits.DefaultMaxDecodedTextCharacters) {
        var map = new Dictionary<string, System.Func<byte[], string>>(System.StringComparer.Ordinal);
        var fonts = GetFontsForPage(page, objects);
        foreach (var kv in fonts) {
            var dec = BuildDecoderForFont(kv.Value, maxDecodedTextCharacters);
            map[kv.Key] = dec;
        }
        return map;
    }

    internal static Dictionary<string, System.Func<byte[], string>> GetFontDecodersForResources(
        PdfDictionary resources,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedTextCharacters = PdfReadLimits.DefaultMaxDecodedTextCharacters) {
        var map = new Dictionary<string, System.Func<byte[], string>>(System.StringComparer.Ordinal);
        foreach (KeyValuePair<string, PdfFontResource> entry in GetFontsForResources(resources, objects)) {
            map[entry.Key] = BuildDecoderForFont(entry.Value, maxDecodedTextCharacters);
        }
        return map;
    }

    public static Dictionary<string, System.Func<byte[], int, string>> GetBudgetedFontDecoders(
        PdfDictionary page,
        Dictionary<int, PdfIndirectObject> objects) {
        return GetBudgetedFontDecoders(GetFontsForPage(page, objects));
    }

    private static Dictionary<string, System.Func<byte[], int, string>> GetBudgetedFontDecoders(
        Dictionary<string, PdfFontResource> fonts) {
        var map = new Dictionary<string, System.Func<byte[], int, string>>(System.StringComparer.Ordinal);
        foreach (var kv in fonts) {
            map[kv.Key] = BuildBudgetedDecoderForFont(kv.Value);
        }
        return map;
    }

    public static Dictionary<string, System.Func<byte[], double>> GetFontWidthProviders(PdfDictionary page, Dictionary<int, PdfIndirectObject> objects) {
        var dict = GetInheritedDictionary(page, "Resources", objects);
        if (dict is null) return new Dictionary<string, System.Func<byte[], double>>(System.StringComparer.Ordinal);
        Dictionary<string, PdfFontResource> fonts = GetFontsForResources(dict, objects);
        return GetFontWidthProviders(dict, objects, fonts);
    }

    internal static Dictionary<string, System.Func<byte[], double>> GetFontWidthProvidersForResources(PdfDictionary resources,
        Dictionary<int, PdfIndirectObject> objects,
        Func<string, PdfDictionary, Dictionary<int, PdfIndirectObject>, PdfFontResource>? fontFactory = null) {
        Dictionary<string, PdfFontResource> fonts = GetFontsForResources(resources, objects, fontFactory);
        return GetFontWidthProviders(resources, objects, fonts);
    }

    private static Dictionary<string, System.Func<byte[], double>> GetFontWidthProviders(
        PdfDictionary resources,
        Dictionary<int, PdfIndirectObject> objects,
        Dictionary<string, PdfFontResource> fonts) {
        var map = new Dictionary<string, System.Func<byte[], double>>(System.StringComparer.Ordinal);
        if (!resources.Items.TryGetValue("Font", out var fontDictObj)) return map;
        var fontDict = ResolveDict(fontDictObj, objects);
        if (fontDict is null) return map;
        foreach (var kv in fontDict.Items) {
            var fontVal = ResolveDict(kv.Value, objects);
            if (fontVal is null) continue;
            PdfFontResource fontResource = fonts.TryGetValue(kv.Key, out PdfFontResource? cachedFont)
                ? cachedFont
                : CreateFontResource(kv.Key, fontVal, objects);
            var subtype = fontVal.Get<PdfName>("Subtype")?.Name ?? string.Empty;
            if (fontResource.Type3 is PdfType3FontResource type3) {
                map[kv.Key] = type3.SumNormalizedWidths;
                continue;
            }
            if (string.Equals(subtype, "Type0", System.StringComparison.Ordinal)) {
                CidWidthMap? cidMap = GetCidWidthMap(fontResource, fontVal, objects);
                if (fontResource.PredefinedCMap is Lazy<PdfPredefinedCMap> predefined) {
                    CidWidthMap? widths = cidMap;
                    map[kv.Key] = bytes => SumPredefinedCidWidths(bytes, widths, predefined, fontResource);
                    continue;
                }
                if (cidMap is not null) {
                    var localMap = cidMap!;
                    map[kv.Key] = bytes => SumWidthsCid(bytes, localMap);
                } else {
                    map[kv.Key] = bytes => bytes != null ? (bytes.Length / 2d) * 1000.0 : 0.0; // conservative default
                }
            } else {
                int firstChar = (int)(fontVal.Get<PdfNumber>("FirstChar")?.Value ?? 0);
                var widths = ResolveArray(fontVal.Items.TryGetValue("Widths", out var wobj) ? wobj : null, objects);
                if (widths is null) {
                    if (CreateStandardWidthProvider(fontResource) is { } standardWidth) {
                        map[kv.Key] = bytes => {
                            double sum = 0D;
                            foreach (byte code in bytes ?? System.Array.Empty<byte>()) sum += standardWidth(code);
                            return sum;
                        };
                    } else if (PdfSymbolicFontEncoding.ForFontName(StripSubsetPrefix(fontResource.BaseFont)) is string symbolic) {
                        map[kv.Key] = bytes => PdfSymbolicFontEncoding.SumWidths1000(symbolic, bytes);
                    } else {
                        map[kv.Key] = bytes => (bytes?.Length ?? 0) * 500.0;
                    }

                    continue;
                } else {
                    var tbl = new double[widths.Items.Count];
                    for (int i = 0; i < widths.Items.Count; i++) tbl[i] = ResolveObject(widths.Items[i], objects) is PdfNumber num ? num.Value : 500.0;
                    PdfDictionary? descriptor = fontVal.Items.TryGetValue("FontDescriptor", out PdfObject? descriptorValue) ? ResolveDict(descriptorValue, objects) : null;
                    double missingWidth = descriptor == null ? 500.0 : (ResolveObject(descriptor.Items.TryGetValue("MissingWidth", out PdfObject? missing) ? missing : null, objects) as PdfNumber)?.Value ?? 0.0;
                    // A font with a standard name keeps the standard widths of codes its own list leaves out.
                    System.Func<byte, double> outside = (missingWidth == 0D && StripSubsetPrefix(fontResource.BaseFont) == fontResource.BaseFont ? CreateStandardWidthProvider(fontResource) : null) ?? (_ => missingWidth);
                    map[kv.Key] = bytes => SumWidthsSimple(bytes, firstChar, tbl, outside);
                }
            }
        }
        return map;
    }

    // The widths of the standard 14 fonts and of the names Windows uses for them, by character code.
    private static System.Func<byte, double>? CreateStandardWidthProvider(PdfFontResource font) {
        if (!TryGetStandardMetrics(font.BaseFont, out PdfStandardFont standardFont)) return null;
        // The encoding names the glyphs a code paints; ToUnicode text can be anything.
        System.Func<byte, string> encoding = CreateSimpleEncodingDecoder(font);
        var widths = new double?[256];
        return code => widths[code] ??= Measure(encoding(code));

        // A code without a glyph paints .notdef, which is as wide as a space in these fonts.
        double Measure(string text) => PdfWriter.EstimateSimpleTextWidth1000(text.Length == 0 ? " " : text, standardFont);
    }

    internal static bool TryGetStandardMetrics(string baseFont, out PdfStandardFont font) {
        if (PdfWriter.TryGetStandardFontByBaseFontName(baseFont, out font)) return true;
        string name = StripSubsetPrefix(baseFont).Replace(" ", string.Empty);
        string? family = name.StartsWith("ArialNarrow", StringComparison.OrdinalIgnoreCase) || name.StartsWith("ArialBlack", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("ArialRounded", StringComparison.OrdinalIgnoreCase) || name.StartsWith("ArialUnicode", StringComparison.OrdinalIgnoreCase) ? null
            : name.StartsWith("Arial", StringComparison.OrdinalIgnoreCase) || name.StartsWith("HelveticaLTStd", StringComparison.OrdinalIgnoreCase) ? "Helvetica"
            : name.StartsWith("TimesNewRoman", StringComparison.OrdinalIgnoreCase) ? "Times"
            : name.StartsWith("CourierNew", StringComparison.OrdinalIgnoreCase) || name.StartsWith("CourierStd", StringComparison.OrdinalIgnoreCase) ? "Courier" : null;
        if (family == null) return false;
        bool bold = name.Contains("Bold", StringComparison.OrdinalIgnoreCase);
        bool italic = name.Contains("Italic", StringComparison.OrdinalIgnoreCase) || name.Contains("Oblique", StringComparison.OrdinalIgnoreCase);
        string slant = family == "Times" ? "Italic" : "Oblique";
        string style = (bold ? "Bold" : string.Empty) + (italic ? slant : string.Empty);
        if (style.Length == 0 && family == "Times") style = "Roman";
        return PdfWriter.TryGetStandardFontByBaseFontName(style.Length == 0 ? family : family + "-" + style, out font);
    }

    private static double SumWidthsSimple(byte[] bytes, int firstChar, double[] widths, System.Func<byte, double> outside) {
        if (bytes == null) return 0.0;
        double sum = 0.0;
        for (int i = 0; i < bytes.Length; i++) {
            int code = bytes[i];
            int idx = code - firstChar;
            if (idx >= 0 && idx < widths.Length) sum += widths[idx]; else sum += outside(bytes[i]);
        }
        return sum;
    }

    public static Dictionary<string, System.Func<byte[], string>> GetFontDecodersForForm(
        PdfDictionary formDict,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedTextCharacters = PdfReadLimits.DefaultMaxDecodedTextCharacters) {
        var map = new Dictionary<string, System.Func<byte[], string>>(System.StringComparer.Ordinal);
        if (!formDict.Items.TryGetValue("Resources", out var resObj)) return map;
        var res = ResolveDict(resObj, objects);
        if (res is null) return map;
        foreach (var kv in GetFontsForResources(res, objects)) {
            map[kv.Key] = BuildDecoderForFont(kv.Value, maxDecodedTextCharacters);
        }

        return map;
    }

    public static Dictionary<string, System.Func<byte[], int, string>> GetBudgetedFontDecodersForForm(
        PdfDictionary formDict,
        Dictionary<int, PdfIndirectObject> objects) {
        var map = new Dictionary<string, System.Func<byte[], int, string>>(System.StringComparer.Ordinal);
        if (!formDict.Items.TryGetValue("Resources", out var resObj)) return map;
        var res = ResolveDict(resObj, objects);
        if (res is null) return map;
        foreach (var kv in GetFontsForResources(res, objects)) {
            map[kv.Key] = BuildBudgetedDecoderForFont(kv.Value);
        }

        return map;
    }

    public static Dictionary<string, byte[]> GetFormXObjectStreams(PdfDictionary page, Dictionary<int, PdfIndirectObject> objects) {
        var result = new Dictionary<string, byte[]>(System.StringComparer.Ordinal);
        var res = GetInheritedDictionary(page, "Resources", objects);
        if (res is null) return result;
        if (!res.Items.TryGetValue("XObject", out var xoObj)) return result;
        var xo = ResolveDict(xoObj, objects);
        if (xo is null) return result;
        foreach (var kv in xo.Items) {
            if (kv.Value is PdfReference r && PdfObjectLookup.TryGet(objects, r, out var ind) && ind.Value is PdfStream s) {
                var subtype = s.Dictionary.Get<PdfName>("Subtype")?.Name;
                if (string.Equals(subtype, "Form", System.StringComparison.Ordinal)) {
                    var data = Filters.StreamDecoder.Decode(s, objects);
                    result[kv.Key] = data;
                }
            }
        }
        return result;
    }

    public static IReadOnlyList<PdfExtractedImage> GetImageXObjectsForPage(PdfDictionary page, Dictionary<int, PdfIndirectObject> objects, int pageNumber, IReadOnlyList<PdfImagePlacement>? imagePlacements = null) {
        var result = new List<PdfExtractedImage>();
        var res = GetInheritedDictionary(page, "Resources", objects);
        if (res is null) return result;
        result.AddRange(GetImageXObjectsForResources(res, objects, pageNumber, imagePlacements));
        return result;
    }

    internal static IReadOnlyList<PdfExtractedImage> GetImageXObjectsForResources(PdfDictionary resources, Dictionary<int, PdfIndirectObject> objects, int pageNumber, IReadOnlyList<PdfImagePlacement>? imagePlacements = null, bool colorizeImageMasks = false, PdfReadLimits? limits = null, PdfOutputIntentColorTransform? outputIntentColorTransform = null, Func<int, long, bool>? colorFunctionEvaluationBudget = null, PdfColorFunctionResolutionContext? functionResolutionContext = null, CancellationToken cancellationToken = default) {
        var result = new List<PdfExtractedImage>();
        VisitImageXObjectsForResources(resources, objects, pageNumber, result.Add, imagePlacements, colorizeImageMasks,
            limits, outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, cancellationToken: cancellationToken);
        return result;
    }

    internal static void VisitImageXObjectsForResources(PdfDictionary resources, Dictionary<int, PdfIndirectObject> objects,
        int pageNumber, Action<PdfExtractedImage> emit, IReadOnlyList<PdfImagePlacement>? imagePlacements = null,
        bool colorizeImageMasks = false, PdfReadLimits? limits = null,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null,
        Func<int, long, bool>? colorFunctionEvaluationBudget = null,
        PdfColorFunctionResolutionContext? functionResolutionContext = null,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        PdfDeferredImagePayloads? deferredPayloads = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(emit, nameof(emit));
        Dictionary<(string Name, int Object, int DirectIdentity, PdfDictionary? Resources), List<PdfImagePlacement>>? placedImagesByKey = null;
        Dictionary<string, List<PdfImagePlacement>>? placedImagesByResourceNameWithoutIdentity = null;
        if (imagePlacements is not null) {
            placedImagesByKey = new Dictionary<(string, int, int, PdfDictionary?), List<PdfImagePlacement>>();
            placedImagesByResourceNameWithoutIdentity = new Dictionary<string, List<PdfImagePlacement>>(System.StringComparer.Ordinal);
            for (int i = 0; i < imagePlacements.Count; i++) {
                PdfImagePlacement placement = imagePlacements[i];
                if (!string.IsNullOrEmpty(placement.ResourceName)) {
                    if (placement.ObjectNumber > 0 || placement.DirectStreamIdentity != 0) {
                        AddPlacedImage(placedImagesByKey, (placement.ResourceName, placement.ObjectNumber, placement.DirectStreamIdentity,
                            colorizeImageMasks ? placement.EffectiveResources : null), placement);
                    } else {
                        AddPlacedImage(placedImagesByResourceNameWithoutIdentity, placement.ResourceName, placement);
                    }
                }
            }
        }

        PdfReadLimits effectiveLimits = limits ?? new PdfReadLimits();
        int traversedObjects = 0;
        CollectImageXObjectsFromResources(resources, objects, pageNumber, emit, new HashSet<(PdfStream Stream, PdfDictionary Resources)>(), new HashSet<(PdfDictionary? Resources, string Variant)>(), placedImagesByKey, placedImagesByResourceNameWithoutIdentity, colorizeImageMasks, effectiveLimits, outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, depth: 0, ref traversedObjects, indexedSoftMaskMemo, deferredPayloads, cancellationToken);
    }

    private static void CollectImageXObjectsFromResources(PdfDictionary resources, Dictionary<int, PdfIndirectObject> objects, int pageNumber, Action<PdfExtractedImage> emit, HashSet<(PdfStream Stream, PdfDictionary Resources)> visitedFormContexts, HashSet<(PdfDictionary? Resources, string Variant)> addedImageKeys, Dictionary<(string Name, int Object, int DirectIdentity, PdfDictionary? Resources), List<PdfImagePlacement>>? placedImagesByKey, Dictionary<string, List<PdfImagePlacement>>? placedImagesByResourceNameWithoutIdentity, bool colorizeImageMasks, PdfReadLimits limits, PdfOutputIntentColorTransform? outputIntentColorTransform, Func<int, long, bool>? colorFunctionEvaluationBudget, PdfColorFunctionResolutionContext? functionResolutionContext, int depth, ref int traversedObjects,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo, PdfDeferredImagePayloads? deferredPayloads, CancellationToken cancellationToken) {
        if (depth > limits.MaxContentNestingDepth) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxContentNestingDepth), limits.MaxContentNestingDepth, depth);
        }

        if (!resources.Items.TryGetValue("XObject", out var xoObj)) return;
        var xo = ResolveDict(xoObj, objects);
        if (xo is null) return;

        // Drawing needs each Form's color bindings. Logical image inventory keeps its document-level identity.
        PdfDictionary? resourceContext = colorizeImageMasks ? resources : null;
        foreach (var kv in xo.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            traversedObjects++;
            if (traversedObjects > limits.MaxContentOperands) {
                throw PdfReadLimit.Exceeded(nameof(limits.MaxContentOperands), limits.MaxContentOperands, traversedObjects);
            }

            int objectNumber = 0;
            PdfStream? stream = null;
            if (kv.Value is PdfReference reference &&
                PdfObjectLookup.TryGet(objects, reference, out var indirect) &&
                indirect.Value is PdfStream referencedStream) {
                objectNumber = reference.ObjectNumber;
                stream = referencedStream;
            } else if (kv.Value is PdfStream directStream) {
                stream = directStream;
            }

            if (stream is null) {
                continue;
            }

            var subtype = stream.Dictionary.Get<PdfName>("Subtype")?.Name;
            if (string.Equals(subtype, "Image", System.StringComparison.Ordinal)) {
                int directStreamIdentity = objectNumber == 0
                    ? PdfDirectStreamIdentity.Compute(stream)
                    : 0;
                IReadOnlyList<PdfImagePlacement>? matchingPlacements = GetPlacedImageMatches(kv.Key, objectNumber, directStreamIdentity, resourceContext, placedImagesByKey, placedImagesByResourceNameWithoutIdentity);
                if (matchingPlacements is { Count: 0 }) {
                    continue;
                }

                bool hasAuthoredImageIntent = PdfRenderingIntentResolver.TryRead(
                    stream.Dictionary,
                    "Intent",
                    objects,
                    out OfficeIccRenderingIntent authoredImageIntent);
                bool isImageMask = PdfImageMaskNormalizer.IsImageMask(stream, objects);
                if (isImageMask && matchingPlacements is not null) {
                    List<PdfImagePlacement> effectivePlacements = GetDistinctImageMaskPlacements(
                        matchingPlacements,
                        hasAuthoredImageIntent,
                        authoredImageIntent);

                    for (int placementIndex = 0; placementIndex < effectivePlacements.Count; placementIndex++) {
                        PdfImagePlacement placement = effectivePlacements[placementIndex];
                        OfficeColor imageMaskColor = placement.ImageMaskColor;
                        OfficeIccRenderingIntent renderingIntent = hasAuthoredImageIntent
                            ? authoredImageIntent
                            : placement.RenderingIntent;
                        string imageKey = BuildImageResourceKey(
                            pageNumber,
                            kv.Key,
                            objectNumber,
                            directStreamIdentity,
                            imageMaskColor,
                            renderingIntent);
                        if (!addedImageKeys.Add((resourceContext, imageKey))) continue;

                        emit(BuildExtractedImage(
                            pageNumber,
                            kv.Key,
                            objectNumber,
                            directStreamIdentity,
                            stream,
                            objects,
                            imageMaskColor,
                            resources,
                            colorizeImageMasks,
                            limits.MaxDecodedStreamBytes,
                            inheritedRenderingIntent: renderingIntent,
                            outputIntentColorTransform: outputIntentColorTransform,
                            colorFunctionEvaluationBudget: colorFunctionEvaluationBudget,
                            functionResolutionContext: functionResolutionContext,
                            inheritedHasAuthoredRenderingIntent: hasAuthoredImageIntent || placement.HasAuthoredRenderingIntent,
                            maxImageReferenceSteps: limits.MaxImageReferenceSteps, deferredPayloads: deferredPayloads, cancellationToken: cancellationToken));
                    }
                } else {
                    if (matchingPlacements is null) {
                        if (!addedImageKeys.Add((resourceContext, BuildImageResourceKey(pageNumber, kv.Key, objectNumber, directStreamIdentity, OfficeIccRenderingIntent.RelativeColorimetric)))) {
                            continue;
                        }

                        emit(BuildExtractedImage(pageNumber, kv.Key, objectNumber, directStreamIdentity, stream, objects, resources: resources, colorizeImageMask: colorizeImageMasks, maxDecodedStreamBytes: limits.MaxDecodedStreamBytes, outputIntentColorTransform: outputIntentColorTransform, colorFunctionEvaluationBudget: colorFunctionEvaluationBudget, functionResolutionContext: functionResolutionContext, maxImageReferenceSteps: limits.MaxImageReferenceSteps, deferredPayloads: deferredPayloads, cancellationToken: cancellationToken));
                    } else {
                        List<EffectiveImageIntent> effectiveIntents = GetDistinctImageIntents(
                            matchingPlacements,
                            hasAuthoredImageIntent,
                            authoredImageIntent);

                        for (int intentIndex = 0; intentIndex < effectiveIntents.Count; intentIndex++) {
                            OfficeIccRenderingIntent renderingIntent = effectiveIntents[intentIndex].RenderingIntent;
                            if (!addedImageKeys.Add((resourceContext, BuildImageResourceKey(pageNumber, kv.Key, objectNumber, directStreamIdentity, renderingIntent)))) {
                                continue;
                            }

                            emit(BuildExtractedImage(
                                pageNumber,
                                kv.Key,
                                objectNumber,
                                directStreamIdentity,
                                stream,
                                objects,
                                resources: resources,
                                colorizeImageMask: colorizeImageMasks,
                                maxDecodedStreamBytes: limits.MaxDecodedStreamBytes,
                                inheritedRenderingIntent: renderingIntent,
                                outputIntentColorTransform: outputIntentColorTransform,
                                colorFunctionEvaluationBudget: colorFunctionEvaluationBudget,
                                functionResolutionContext: functionResolutionContext,
                                inheritedHasAuthoredRenderingIntent: effectiveIntents[intentIndex].HasAuthoredRenderingIntent,
                                maxImageReferenceSteps: limits.MaxImageReferenceSteps,
                                indexedSoftMaskMemo: indexedSoftMaskMemo,
                                deferredPayloads: deferredPayloads,
                                cancellationToken: cancellationToken));
                        }
                    }
                }

                continue;
            }

            if (!string.Equals(subtype, "Form", System.StringComparison.Ordinal)) {
                continue;
            }

            PdfDictionary? formResources = null;
            if (stream.Dictionary.Items.TryGetValue("Resources", out var formResourcesObj)) {
                formResources = ResolveDict(formResourcesObj, objects);
            }

            formResources ??= resources;
            if (!visitedFormContexts.Add((stream, formResources))) {
                continue;
            }

            CollectImageXObjectsFromResources(formResources, objects, pageNumber, emit, visitedFormContexts, addedImageKeys, placedImagesByKey, placedImagesByResourceNameWithoutIdentity, colorizeImageMasks, limits, outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, depth + 1, ref traversedObjects, indexedSoftMaskMemo, deferredPayloads, cancellationToken);
        }
    }

    private static void AddPlacedImage<TKey>(Dictionary<TKey, List<PdfImagePlacement>> placedImages, TKey key, PdfImagePlacement placement) where TKey : notnull {
        if (!placedImages.TryGetValue(key, out List<PdfImagePlacement>? placements)) {
            placements = new List<PdfImagePlacement>();
            placedImages[key] = placements;
        }

        placements.Add(placement);
    }

    private static IReadOnlyList<PdfImagePlacement>? GetPlacedImageMatches(string resourceName, int objectNumber, int directStreamIdentity, PdfDictionary? resources, Dictionary<(string Name, int Object, int DirectIdentity, PdfDictionary? Resources), List<PdfImagePlacement>>? placedImagesByKey, Dictionary<string, List<PdfImagePlacement>>? placedImagesByResourceNameWithoutIdentity) {
        if (placedImagesByKey is null && placedImagesByResourceNameWithoutIdentity is null) {
            return null;
        }

        if (objectNumber > 0 || directStreamIdentity != 0) {
            return placedImagesByKey != null &&
                (placedImagesByKey.TryGetValue((resourceName, objectNumber, directStreamIdentity, resources), out List<PdfImagePlacement>? placements) ||
                 placedImagesByKey.TryGetValue((resourceName, objectNumber, directStreamIdentity, null), out placements))
                    ? placements
                    : Array.Empty<PdfImagePlacement>();
        }

        return placedImagesByResourceNameWithoutIdentity != null &&
            placedImagesByResourceNameWithoutIdentity.TryGetValue(resourceName, out List<PdfImagePlacement>? namePlacements)
                ? namePlacements
                : Array.Empty<PdfImagePlacement>();
    }

    private static string BuildImageResourceKey(int pageNumber, string resourceName, int objectNumber, int directStreamIdentity) {
        return pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            "|" +
            resourceName +
            "|" +
            objectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            "|" +
            directStreamIdentity.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    private static string BuildImageResourceKey(int pageNumber, string resourceName, int objectNumber, int directStreamIdentity, OfficeColor imageMaskColor) =>
        BuildImageResourceKey(pageNumber, resourceName, objectNumber, directStreamIdentity) +
        "|" +
        imageMaskColor.R.ToString(System.Globalization.CultureInfo.InvariantCulture) +
        "," +
        imageMaskColor.G.ToString(System.Globalization.CultureInfo.InvariantCulture) +
        "," +
        imageMaskColor.B.ToString(System.Globalization.CultureInfo.InvariantCulture) +
        "," +
        imageMaskColor.A.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private static string BuildImageResourceKey(int pageNumber, string resourceName, int objectNumber, int directStreamIdentity, OfficeIccRenderingIntent renderingIntent) =>
        BuildImageResourceKey(pageNumber, resourceName, objectNumber, directStreamIdentity) +
        "|intent:" +
        ((int)renderingIntent).ToString(System.Globalization.CultureInfo.InvariantCulture);

    internal static PdfFontResource CreateFontResource(
        string resourceName,
        PdfDictionary fontVal,
        Dictionary<int, PdfIndirectObject> objects,
        Func<PdfStream, byte[]?>? toUnicodeDecoder = null,
        bool includeEmbeddedTrueTypeFont = true) {
        PdfStream? cffStream = ResolveEmbeddedCffStream(fontVal, objects, out string? cffKind);
        string baseFont = (fontVal.Get<PdfName>("BaseFont")?.Name) ?? "";
        string encoding = GetDefaultEncodingForBaseFont(baseFont);
        bool hasDeclaredEncoding = false;
        bool isVerticalWriting = false;
        IReadOnlyDictionary<int, string>? differences = null;
        if (fontVal.Items.TryGetValue("Encoding", out var encodingObj)) {
            PdfObject? resolvedEncoding = ResolveObject(encodingObj, objects);
            // Wingdings and Webdings have no letters, so a Latin encoding declared for them says nothing about their glyphs.
            bool ignoresLatinEncoding = PdfSymbolicFontEncoding.IsCodeOnly(encoding) &&
                !string.Equals(fontVal.Get<PdfName>("Subtype")?.Name, "Type0", System.StringComparison.Ordinal);
            if (resolvedEncoding is PdfName encodingName) {
                if (!ignoresLatinEncoding) {
                    hasDeclaredEncoding = true;
                    encoding = encodingName.Name;
                    isVerticalWriting = IsVerticalCMapName(encoding);
                }
            } else if (resolvedEncoding is PdfStream encodingStream) {
                hasDeclaredEncoding = true;
                encoding = encodingStream.Dictionary.Get<PdfName>("CMapName")?.Name ?? "CustomCMap";
                byte[]? encodingData = toUnicodeDecoder == null
                    ? Filters.StreamDecoder.Decode(encodingStream, objects)
                    : toUnicodeDecoder(encodingStream);
                isVerticalWriting = ResolveObject(
                    encodingStream.Dictionary.Items.TryGetValue("WMode", out PdfObject? writingMode) ? writingMode : null,
                    objects) is PdfNumber { Value: 1D } ||
                    encodingData != null && DeclaresVerticalWritingMode(encodingData);
            } else if (resolvedEncoding is PdfDictionary encodingDict) {
                PdfName? baseEncoding = ignoresLatinEncoding ? null : encodingDict.Get<PdfName>("BaseEncoding");
                hasDeclaredEncoding = baseEncoding is not null;
                encoding = baseEncoding?.Name ?? encoding;
                differences = BuildDifferencesMap(encodingDict.Items.TryGetValue("Differences", out var diffObj) ? diffObj : null, objects, encoding, preserveUnmappedGlyphs: cffStream != null);
                if (baseEncoding is null && cffStream is null && differences is not null && encoding == "WinAnsiEncoding" &&
                    fontVal.Get<PdfName>("Subtype")?.Name is "Type1" or "MMType1") {
                    differences = AddStandardEncodingBase(differences);
                }
            }
        }

        bool hasToUnicode = fontVal.Items.ContainsKey("ToUnicode");
        ToUnicodeCMap? cmap = null;
        if (hasToUnicode) {
            // A stream in a file is always indirect; the fonts of an appearance built for rendering hold it directly.
            if (fontVal.Items.TryGetValue("ToUnicode", out var tu) &&
                PdfObjectLookup.Resolve(objects, tu) is PdfStream s) {
                byte[]? data = toUnicodeDecoder == null
                    ? Filters.StreamDecoder.Decode(s, objects)
                    : toUnicodeDecoder(s);
                // A map without a single entry says nothing about the codes, so the font's encoding decides.
                if (data == null || !ToUnicodeCMap.TryParse(data, out cmap) || cmap!.MappingCount == 0) cmap = null;
            }
        }

        string? embeddedProgramSubtype = null;
        // Deferred work runs while the document is in use. Text spans keep their font, so the work holds the
        // document's objects weakly: a span kept after the document is released must not keep all of them alive.
        var graph = new WeakReference<Dictionary<int, PdfIndirectObject>>(objects);
        // Decoding and loading the program is the costliest part of setting up a font, and text extraction rarely
        // needs it, so it waits until drawing, a family identity or composite text fallback asks for it.
        PdfEmbeddedTrueTypeProgramSource? embeddedProgram = includeEmbeddedTrueTypeFont
            ? CreateEmbeddedTrueTypeProgramSource(fontVal, objects, out embeddedProgramSubtype)
            : null;
        PdfType3FontResource? type3 = string.Equals(fontVal.Get<PdfName>("Subtype")?.Name, "Type3", System.StringComparison.Ordinal)
            ? TryCreateType3FontResource(fontVal, objects)
            : null;
        PdfDictionary? descriptor = ResolveFontDescriptor(fontVal, objects, out _);
        int? fontWeight = TryReadFontDescriptorInteger(descriptor, objects, "FontWeight", 1, 1000);
        int? fontDescriptorFlags = TryReadFontDescriptorInteger(descriptor, objects, "Flags", 0, int.MaxValue);
        embeddedProgramSubtype ??= cffKind;
        var resource = new PdfFontResource(
            resourceName,
            baseFont,
            encoding,
            hasToUnicode,
            cmap,
            differences,
            null,
            fontVal.Get<PdfName>("Subtype")?.Name,
            embeddedProgramSubtype,
            type3,
            isVerticalWriting,
            fontWeight,
            fontDescriptorFlags,
            ResolvePredefinedCMap(fontVal, objects),
            hasDeclaredEncoding,
            embeddedProgram);
        if (string.Equals(resource.FontSubtype, "Type0", StringComparison.Ordinal)) {
            if (isVerticalWriting) resource.VerticalMetrics = PdfVerticalMetrics.Read(fontVal, objects);
            SetCompositeTextSources(resource, fontVal, objects, graph, embeddedProgram);
        }
        if (!hasDeclaredEncoding && cffKind == "Type1" && cffStream != null) {
            resource.SetBuiltinEncoding(() => {
                if (!graph.TryGetTarget(out Dictionary<int, PdfIndirectObject>? current)) return null;
                byte[]? data = TryReadEmbeddedCffProgram(fontVal, current, out _);
                return data == null ? null : PdfType1FontConverter.TryReadBuiltinEncoding(data);
            });
        }
        if (embeddedProgram == null) {
            if (!includeEmbeddedTrueTypeFont || cffStream == null) return resource;
            return resource.WithDeferredDrawing(cancellationToken => DrawWithCffProgram(resource, fontVal, graph, cancellationToken));
        }
        // Drawing scenes carry Unicode text. Programs that select glyphs by character code or CID
        // receive a Unicode cmap so rendering uses the embedded outlines instead of a substitute.
        // Text extraction reads none of it, so the cmap is built only when a drawing caller asks.
        // A program that does not decode leaves the CFF or Type 1 program, if there is one, to draw with.
        return resource.WithDeferredDrawing(cancellationToken => {
            byte[]? program = embeddedProgram.Program;
            if (program == null) return DrawWithCffProgram(resource, fontVal, graph, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (!graph.TryGetTarget(out Dictionary<int, PdfIndirectObject>? current)) return resource;
            PdfDrawingFontProgram? drawingProgram = PdfTrueTypeUnicodeCmap.TryCreate(
                resource,
                program,
                TryReadCidToGlyphMap(fontVal, current),
                ReadDeclaredWidths(resource, fontVal, current));
            if (drawingProgram != null) return resource.WithDrawingProgram(drawingProgram);
            return embeddedProgram.LoadingProgram != null ? resource : DrawWithCffProgram(resource, fontVal, graph, cancellationToken);
        }, embeddedProgram, hasOtherProgram: cffStream != null);
    }

    /// <summary>
    /// Differences without a base encoding change the font's own encoding, which is the standard one for a Type 1 font
    /// that is not embedded (ISO 32000-1, table 114). Codes the standard encoding leaves open keep the Windows characters.
    /// </summary>
    private static Dictionary<int, string> AddStandardEncodingBase(IReadOnlyDictionary<int, string> differences) {
        var result = new Dictionary<int, string>();
        foreach (KeyValuePair<int, string> difference in differences) result[difference.Key] = difference.Value;
        for (int code = 32; code < 256; code++) {
            if (result.ContainsKey(code)) continue;
            string standard = PdfStandardEncoding.Decode(new[] { (byte)code });
            if (standard.Length > 0 && standard != PdfWinAnsiEncoding.Decode(new[] { (byte)code }, int.MaxValue)) result[code] = standard;
        }
        return result;
    }

    private static PdfFontResource DrawWithCffProgram(PdfFontResource resource, PdfDictionary fontVal,
        WeakReference<Dictionary<int, PdfIndirectObject>> graph, CancellationToken cancellationToken) {
        if (!graph.TryGetTarget(out Dictionary<int, PdfIndirectObject>? current)) return resource;
        byte[]? cffProgram = TryReadEmbeddedCffProgram(fontVal, current, out string? cffSubtype, cancellationToken);
        if (cffProgram == null) return resource;
        // CFF and Type 1 outlines are wrapped only when a drawing caller needs them.
        PdfDrawingFontProgram? drawing = TryCreateCffDrawingProgram(resource, fontVal, current, cffProgram, cffSubtype);
        return drawing == null ? resource : resource.WithDrawingProgram(drawing);
    }

    /// <summary>
    /// The embedded TrueType or OpenType program, decoded when first read, or null when the font has none to decode.
    /// Text spans keep their font after the document is released, so the source decodes without the document's objects
    /// and is detached from its bytes before a font is handed out. A program whose filters are named through indirect
    /// objects is decoded now instead, while the document is certainly in use.
    /// </summary>
    private static PdfEmbeddedTrueTypeProgramSource? CreateEmbeddedTrueTypeProgramSource(PdfDictionary font,
        Dictionary<int, PdfIndirectObject> objects, out string? embeddedProgramSubtype) {
        PdfStream? program = ResolveEmbeddedTrueTypeStream(font, objects, out embeddedProgramSubtype, out string? programFontSubtype);
        if (program == null || Filters.StreamDecoder.GetUnsupportedFilters(program.Dictionary, objects).Count != 0) return null;
        string? subtype = embeddedProgramSubtype;
        if (NamesIndirectObject(program.Dictionary.Items.TryGetValue("Filter", out PdfObject? filter) ? filter : null) ||
            NamesIndirectObject(program.Dictionary.Items.TryGetValue("DecodeParms", out PdfObject? parameters) ? parameters : null)) {
            PdfEmbeddedTrueTypeProgramSource.DecodedProgram decoded = DecodeEmbeddedTrueTypeProgram(program, objects, subtype, programFontSubtype);
            return new PdfEmbeddedTrueTypeProgramSource(decoded);
        }
        return new PdfEmbeddedTrueTypeProgramSource(program, encoded => DecodeEmbeddedTrueTypeProgram(encoded, null, subtype, programFontSubtype));
    }

    private static bool NamesIndirectObject(PdfObject? value) => value switch {
        PdfReference => true,
        PdfArray array => array.Items.Any(NamesIndirectObject),
        PdfDictionary dictionary => dictionary.Items.Values.Any(NamesIndirectObject),
        _ => false
    };

    private static bool IsVerticalCMapName(string name) =>
        name.EndsWith("-V", System.StringComparison.Ordinal);

    internal static bool DeclaresVerticalWritingMode(byte[] cmapBytes) {
        string cmap = PdfEncoding.Latin1GetString(cmapBytes);
        int index = 0;
        while (TryReadCMapToken(cmap, ref index, out string token)) {
            if (string.Equals(token, "/WMode", System.StringComparison.Ordinal) &&
                TryReadCMapToken(cmap, ref index, out string value) &&
                string.Equals(value, "1", System.StringComparison.Ordinal)) return true;
        }
        return false;
    }

    private static bool TryReadCMapToken(string cmap, ref int index, out string token) {
        token = string.Empty;
        while (index < cmap.Length) {
            char current = cmap[index];
            if (char.IsWhiteSpace(current)) {
                index++;
                continue;
            }
            if (current == '%') {
                while (index < cmap.Length && cmap[index] != '\r' && cmap[index] != '\n') index++;
                continue;
            }
            if (current == '(') {
                SkipCMapLiteralString(cmap, ref index);
                continue;
            }
            if (current == '<' && (index + 1 >= cmap.Length || cmap[index + 1] != '<')) {
                index++;
                while (index < cmap.Length && cmap[index] != '>') index++;
                if (index < cmap.Length) index++;
                continue;
            }

            int start = index++;
            if (current == '/') {
                while (index < cmap.Length && !char.IsWhiteSpace(cmap[index]) && !IsCMapDelimiter(cmap[index])) index++;
            } else if (IsCMapDelimiter(current)) {
                if (index < cmap.Length && cmap[index] == current && (current == '<' || current == '>')) index++;
            } else {
                while (index < cmap.Length && !char.IsWhiteSpace(cmap[index]) && !IsCMapDelimiter(cmap[index])) index++;
            }
            token = cmap.Substring(start, index - start);
            return true;
        }
        return false;
    }

    private static void SkipCMapLiteralString(string cmap, ref int index) {
        int depth = 0;
        while (index < cmap.Length) {
            char current = cmap[index++];
            if (current == '\\') {
                if (index < cmap.Length) index++;
            } else if (current == '(') {
                depth++;
            } else if (current == ')' && --depth == 0) {
                return;
            }
        }
    }

    private static bool IsCMapDelimiter(char value) =>
        value == '(' || value == ')' || value == '<' || value == '>' ||
        value == '[' || value == ']' || value == '{' || value == '}' ||
        value == '/' || value == '%';

    private static PdfType3FontResource? TryCreateType3FontResource(PdfDictionary font, Dictionary<int, PdfIndirectObject> objects) {
        if (!font.Items.TryGetValue("FontMatrix", out PdfObject? matrixObject) ||
            !TryReadType3Matrix(matrixObject, objects, out Matrix2D fontMatrix) ||
            !font.Items.TryGetValue("CharProcs", out PdfObject? charProcsObject) ||
            ResolveDict(charProcsObject, objects) is not PdfDictionary charProcs ||
            charProcs.Items.Count > 256) return null;

        if (!TryReadType3Integer(font, "FirstChar", objects, out int firstCharacter) ||
            !TryReadType3Integer(font, "LastChar", objects, out int lastCharacter) ||
            firstCharacter < 0 || lastCharacter < firstCharacter || lastCharacter > 255 ||
            !font.Items.TryGetValue("Widths", out PdfObject? widthsObject) ||
            ResolveArray(widthsObject, objects) is not PdfArray widthArray ||
            widthArray.Items.Count < lastCharacter - firstCharacter + 1) return null;
        var widths = new double[lastCharacter - firstCharacter + 1];
        for (int index = 0; index < widths.Length; index++) {
            if (ResolveObject(widthArray.Items[index], objects) is not PdfNumber width ||
                double.IsNaN(width.Value) || double.IsInfinity(width.Value)) return null;
            widths[index] = width.Value;
        }

        var glyphStreams = new Dictionary<string, PdfStream>(System.StringComparer.Ordinal);
        foreach (KeyValuePair<string, PdfObject> entry in charProcs.Items) {
            if (ResolveObject(entry.Value, objects) is not PdfStream stream) continue;
            // A stream that is a form as well keeps its colours for the places that paint the form.
            stream.IsType3Glyph = ResolveObject(stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null, objects) is not PdfName { Name: "Form" };
            glyphStreams[entry.Key] = stream;
        }
        if (glyphStreams.Count == 0) return null;

        if (!font.Items.TryGetValue("Encoding", out PdfObject? encodingObject)) return null;
        string baseEncoding = "StandardEncoding";
        PdfObject? resolvedEncoding = ResolveObject(encodingObject, objects);
        PdfDictionary? encoding = resolvedEncoding as PdfDictionary;
        if (resolvedEncoding is PdfName encodingName) {
            baseEncoding = encodingName.Name;
        } else if (encoding == null) {
            return null;
        }
        if (encoding?.Items.TryGetValue("BaseEncoding", out PdfObject? baseEncodingObject) == true) {
            if (ResolveObject(baseEncodingObject, objects) is not PdfName baseEncodingName) return null;
            baseEncoding = baseEncodingName.Name;
        }
        if (!PdfType3GlyphEncoding.TryCreate(baseEncoding, out Dictionary<int, string> glyphNames)) return null;
        PdfArray? differences = null;
        if (encoding != null && encoding.Items.TryGetValue("Differences", out PdfObject? differencesObject)) {
            differences = ResolveArray(differencesObject, objects);
            if (differences == null) return null;
        }
        if (differences != null) {
            int code = -1;
            foreach (PdfObject item in differences.Items) {
                PdfObject? resolved = ResolveObject(item, objects);
                if (resolved is PdfNumber number) {
                    if (double.IsNaN(number.Value) || double.IsInfinity(number.Value) ||
                        number.Value != Math.Truncate(number.Value) || number.Value < 0D || number.Value > 255D) return null;
                    code = (int)number.Value;
                } else if (resolved is PdfName name && code >= 0 && code <= 255) {
                    glyphNames[code] = name.Name;
                    code++;
                } else {
                    return null;
                }
            }
        }

        PdfDictionary? resources = font.Items.TryGetValue("Resources", out PdfObject? resourcesObject)
            ? ResolveDict(resourcesObject, objects)
            : null;
        int paintType = TryReadType3Integer(font, "PaintType", objects, out int resolvedPaintType) ? resolvedPaintType : 1;
        if (paintType is not 1 and not 2) return null;
        return new PdfType3FontResource(fontMatrix, resources ?? new PdfDictionary(), paintType == 2, glyphNames, glyphStreams,
            firstCharacter, widths, inheritsResources: resources == null, fontBox: ReadType3FontBox(font, objects));
    }

    private static (double X1, double Y1, double X2, double Y2) ReadType3FontBox(PdfDictionary font, Dictionary<int, PdfIndirectObject> objects) {
        if (!font.Items.TryGetValue("FontBBox", out PdfObject? value) || ResolveArray(value, objects) is not PdfArray { Items.Count: 4 } array) return default;
        var box = new double[4];
        for (int index = 0; index < box.Length; index++) {
            if (ResolveObject(array.Items[index], objects) is not PdfNumber number || double.IsNaN(number.Value) || double.IsInfinity(number.Value)) return default;
            box[index] = number.Value;
        }
        return (Math.Min(box[0], box[2]), Math.Min(box[1], box[3]), Math.Max(box[0], box[2]), Math.Max(box[1], box[3]));
    }

    private static bool TryReadType3Integer(PdfDictionary dictionary, string key, Dictionary<int, PdfIndirectObject> objects, out int value) {
        value = 0;
        if (!dictionary.Items.TryGetValue(key, out PdfObject? item) ||
            ResolveObject(item, objects) is not PdfNumber number ||
            double.IsNaN(number.Value) || double.IsInfinity(number.Value) ||
            number.Value != Math.Truncate(number.Value) ||
            number.Value < int.MinValue || number.Value > int.MaxValue) return false;
        value = (int)number.Value;
        return true;
    }

    private static bool TryReadType3Matrix(PdfObject? value, Dictionary<int, PdfIndirectObject> objects, out Matrix2D matrix) {
        matrix = default;
        PdfArray? array = ResolveArray(value, objects);
        if (array == null || array.Items.Count < 6) return false;
        var values = new double[6];
        for (int index = 0; index < values.Length; index++) {
            if (ResolveObject(array.Items[index], objects) is not PdfNumber number ||
                double.IsNaN(number.Value) || double.IsInfinity(number.Value)) return false;
            values[index] = number.Value;
        }
        matrix = new Matrix2D(values[0], values[1], values[2], values[3], values[4], values[5]);
        return Math.Abs((matrix.A * matrix.D) - (matrix.B * matrix.C)) > 0.000000000001D;
    }

    private static PdfEmbeddedTrueTypeProgramSource.DecodedProgram DecodeEmbeddedTrueTypeProgram(PdfStream program,
        Dictionary<int, PdfIndirectObject>? objects, string? embeddedProgramSubtype, string? programFontSubtype) {
        byte[] bytes;
        try {
            bytes = Filters.StreamDecoder.Decode(program, objects);
        } catch (InvalidDataException) {
            return PdfEmbeddedTrueTypeProgramSource.DecodedProgram.None;
        } catch (NotSupportedException) {
            return PdfEmbeddedTrueTypeProgramSource.DecodedProgram.None;
        }
        if ((string.Equals(embeddedProgramSubtype, "TrueType", StringComparison.Ordinal) ||
                string.Equals(embeddedProgramSubtype, "OpenType", StringComparison.Ordinal)) &&
            !PdfFontProgramCompatibility.IsCompatibleOpenTypeProgram(programFontSubtype, bytes) &&
            !(PdfFontProgramCompatibility.RequiresTrueTypeOutlines(programFontSubtype) &&
                PdfFontProgramCompatibility.DetectFormat(bytes) == PdfFontProgramFormat.OpenTypeCff)) return PdfEmbeddedTrueTypeProgramSource.DecodedProgram.None;
        bool loads = OfficeTrueTypeFont.LoadOrNull(bytes) != null;
        // Subsets often omit cmap because glyphs are selected through CIDToGIDMap or glyph names, some carry damaged
        // table records, and some hold CFF outlines. The drawing program is rebuilt from the tables that are there.
        return loads || PdfFontProgramCompatibility.RequiresTrueTypeOutlines(programFontSubtype)
            ? new PdfEmbeddedTrueTypeProgramSource.DecodedProgram(bytes, loads)
            : PdfEmbeddedTrueTypeProgramSource.DecodedProgram.None;
    }

    // Finds the FontFile2, or TrueType or OpenType FontFile3, program and its subtype without decoding it.
    private static PdfStream? ResolveEmbeddedTrueTypeStream(PdfDictionary font, Dictionary<int, PdfIndirectObject> objects,
        out string? embeddedProgramSubtype, out string? programFontSubtype) {
        embeddedProgramSubtype = null;
        PdfDictionary? descriptor = ResolveFontDescriptor(font, objects, out programFontSubtype);
        if (descriptor == null) return null;

        PdfStream? program = ResolveObject(
            descriptor.Items.TryGetValue("FontFile2", out PdfObject? fontFile2) ? fontFile2 : null,
            objects) as PdfStream;
        if (program != null && !PdfFontProgramCompatibility.IsCompatible(programFontSubtype, "FontFile2")) {
            program = null;
        }
        if (program != null) embeddedProgramSubtype = "TrueType";
        if (program == null && descriptor.Items.TryGetValue("FontFile3", out PdfObject? fontFile3)) {
            PdfStream? candidate = ResolveObject(fontFile3, objects) as PdfStream;
            string? subtype = candidate?.Dictionary.Get<PdfName>("Subtype")?.Name;
            if (candidate != null && (subtype is "OpenType" or "TrueType") && PdfFontProgramCompatibility.IsCompatible(programFontSubtype, "FontFile3", subtype)) {
                program = candidate;
                embeddedProgramSubtype = subtype;
            }
        }
        if (program == null && PdfFontProgramCompatibility.RequiresTrueTypeOutlines(programFontSubtype) &&
            FindMisfiledFontProgram(descriptor, objects, PdfFontProgramFormat.TrueType, out _) is { } misfiled) {
            embeddedProgramSubtype = "TrueType";
            return misfiled;
        }
        return program;
    }

    /// <summary>Finds a program stored under the descriptor key or Subtype of another format, as viewers do.</summary>
    private static PdfStream? FindMisfiledFontProgram(PdfDictionary descriptor, Dictionary<int, PdfIndirectObject> objects,
        PdfFontProgramFormat wanted, out PdfFontProgramFormat format) {
        foreach (string key in new[] { "FontFile2", "FontFile3", "FontFile" }) {
            if (!descriptor.Items.TryGetValue(key, out PdfObject? value) || ResolveObject(value, objects) is not PdfStream program ||
                !Filters.StreamDecoder.TryDecode(program, MaxEmbeddedFontProgramBytes, out byte[] data, objects)) continue;
            format = PdfFontProgramCompatibility.DetectFormat(data);
            bool found = wanted == PdfFontProgramFormat.TrueType
                ? format == PdfFontProgramFormat.TrueType
                : format is PdfFontProgramFormat.OpenTypeCff or PdfFontProgramFormat.Cff ||
                    format == PdfFontProgramFormat.Type1 && wanted == PdfFontProgramFormat.Type1;
            if (found) return program;
        }
        format = PdfFontProgramFormat.Unknown;
        return null;
    }

    private static string CffProgramSubtype(PdfFontProgramFormat format, bool composite) => format switch {
        PdfFontProgramFormat.OpenTypeCff => "OpenType",
        PdfFontProgramFormat.Type1 => "Type1",
        _ => composite ? "CIDFontType0C" : "Type1C"
    };

    private const int MaxEmbeddedFontProgramBytes = 32 * 1024 * 1024;

    /// <summary>Reads an embedded Type 1 (FontFile) or CFF-flavoured FontFile3 program.</summary>
    private static byte[]? TryReadEmbeddedCffProgram(PdfDictionary font, Dictionary<int, PdfIndirectObject> objects, out string? programSubtype,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfStream? program = ResolveEmbeddedCffStream(font, objects, out programSubtype);
        if (program == null || Filters.StreamDecoder.GetUnsupportedFilters(program.Dictionary, objects).Count != 0) return null;
        byte[] bytes;
        try { bytes = Filters.StreamDecoder.DecodeRequired(program, objects, MaxEmbeddedFontProgramBytes, cancellationToken); }
        catch (InvalidDataException) { return null; }
        if (bytes.Length < 4) return null;
        ResolveFontDescriptor(font, objects, out string? programFontSubtype);
        PdfFontProgramFormat format = PdfFontProgramCompatibility.DetectFormat(bytes);
        if (format is PdfFontProgramFormat.OpenTypeCff or PdfFontProgramFormat.Cff ||
            format == PdfFontProgramFormat.Type1 && programFontSubtype != "CIDFontType0") {
            programSubtype = CffProgramSubtype(format, programFontSubtype == "CIDFontType0");
        }
        if (programSubtype == "OpenType" &&
            !PdfFontProgramCompatibility.IsCompatibleOpenTypeProgram(programFontSubtype, bytes)) return null;
        return bytes;
    }

    // Inspecting the carrier does not decode, decrypt or convert its embedded program.
    private static PdfStream? ResolveEmbeddedCffStream(PdfDictionary font,
        Dictionary<int, PdfIndirectObject> objects, out string? programSubtype) {
        programSubtype = null;
        PdfDictionary? descriptor = ResolveFontDescriptor(font, objects, out string? fontSubtype);
        if (descriptor == null) return null;
        if (descriptor.Items.TryGetValue("FontFile3", out PdfObject? fontFile3) &&
            ResolveObject(fontFile3, objects) is PdfStream candidate) {
            string? subtype = candidate.Dictionary.Get<PdfName>("Subtype")?.Name;
            if (PdfFontProgramCompatibility.IsCompatible(fontSubtype, "FontFile3", subtype) && IsCffProgramSubtype(subtype)) {
                programSubtype = subtype;
                return candidate;
            }
        }
        if (descriptor.Items.TryGetValue("FontFile", out PdfObject? fontFile) &&
            ResolveObject(fontFile, objects) is PdfStream type1 &&
            PdfFontProgramCompatibility.IsCompatible(fontSubtype, "FontFile")) {
            programSubtype = "Type1";
            return type1;
        }
        if (fontSubtype is "Type1" or "MMType1" or "CIDFontType0" &&
            FindMisfiledFontProgram(descriptor, objects, fontSubtype == "CIDFontType0" ? PdfFontProgramFormat.Cff : PdfFontProgramFormat.Type1,
                out PdfFontProgramFormat format) is { } misfiled) {
            programSubtype = CffProgramSubtype(format, fontSubtype == "CIDFontType0");
            return misfiled;
        }
        return null;
    }

    private static string GetDefaultEncodingForBaseFont(string baseFont) {
        string fontName = StripSubsetPrefix(baseFont);
        if (PdfSymbolicFontEncoding.ForFontName(fontName) is string symbolic) return symbolic;
        switch (fontName) {
            case "Courier":
            case "Courier-Bold":
            case "Courier-Oblique":
            case "Courier-BoldOblique":
            case "Helvetica":
            case "Helvetica-Bold":
            case "Helvetica-Oblique":
            case "Helvetica-BoldOblique":
            case "Times-Roman":
            case "Times-Bold":
            case "Times-Italic":
            case "Times-BoldItalic":
                return "StandardEncoding";
            default:
                return "WinAnsiEncoding";
        }
    }

    private static string StripSubsetPrefix(string baseFont) {
        if (baseFont.Length > 7 && baseFont[6] == '+') {
            for (int i = 0; i < 6; i++) {
                char ch = baseFont[i];
                if (ch < 'A' || ch > 'Z') {
                    return baseFont;
                }
            }

            return baseFont.Substring(7);
        }

        return baseFont;
    }

    private static Dictionary<int, string>? BuildDifferencesMap(PdfObject? differencesObj, Dictionary<int, PdfIndirectObject> objects, string encoding, bool preserveUnmappedGlyphs) {
        var differences = ResolveArray(differencesObj, objects);
        if (differences is null) return null;

        var map = new Dictionary<int, string>();
        int code = -1;
        foreach (var item in differences.Items) {
            if (ResolveObject(item, objects) is PdfNumber number) {
                code = (int)number.Value;
                continue;
            }

            if (code < 0 || code > 255) {
                continue;
            }

            if (ResolveObject(item, objects) is PdfName glyphName) {
                bool mapped = TryDecodeGlyphName(glyphName.Name, out string? value) ||
                    encoding == "ZapfDingbatsEncoding" && TryDecodeDingbatGlyphName(glyphName.Name, out value);
                // An explicit unmapped override cannot silently regain the base encoding's glyph.
                if (mapped || preserveUnmappedGlyphs || glyphName.Name == ".notdef")
                    map[code] = mapped ? value! : string.Empty;
            }

            code++;
        }

        return map.Count == 0 ? null : map;
    }

    private static bool TryDecodeDingbatGlyphName(string glyphName, out string? value) {
        value = PdfFontEncodingNames.TryGetSymbolicUnicode(glyphName, out int scalar) ? char.ConvertFromUtf32(scalar) : null;
        return value != null;
    }

    internal static bool TryDecodeStandardGlyphName(string glyphName, out string? value) => TryDecodeGlyphName(glyphName, out value);

    internal static bool TryDecodeGlyphName(string glyphName, out string? value) {
        value = null;
        if (string.IsNullOrEmpty(glyphName) || string.Equals(glyphName, ".notdef", System.StringComparison.Ordinal)) {
            return false;
        }

        int variantIndex = glyphName.IndexOf('.');
        if (variantIndex > 0) {
            glyphName = glyphName.Substring(0, variantIndex);
        }

        if (glyphName.Length == 1) {
            value = glyphName;
            return true;
        }

        if (TryDecodeUnicodeGlyphName(glyphName, out value)) {
            return true;
        }

        if (TryDecodeCompositeGlyphName(glyphName, out value)) {
            return true;
        }

        switch (glyphName) {
            case "space": value = " "; return true;
            case "exclam": value = "!"; return true;
            case "quotedbl": value = "\""; return true;
            case "numbersign": value = "#"; return true;
            case "dollar": value = "$"; return true;
            case "percent": value = "%"; return true;
            case "ampersand": value = "&"; return true;
            case "quotesingle": value = "'"; return true;
            case "parenleft": value = "("; return true;
            case "parenright": value = ")"; return true;
            case "asterisk": value = "*"; return true;
            case "plus": value = "+"; return true;
            case "comma": value = ","; return true;
            case "hyphen": value = "-"; return true;
            case "period": value = "."; return true;
            case "slash": value = "/"; return true;
            case "colon": value = ":"; return true;
            case "semicolon": value = ";"; return true;
            case "less": value = "<"; return true;
            case "equal": value = "="; return true;
            case "greater": value = ">"; return true;
            case "question": value = "?"; return true;
            case "at": value = "@"; return true;
            case "bracketleft": value = "["; return true;
            case "backslash": value = "\\"; return true;
            case "bracketright": value = "]"; return true;
            case "asciicircum": value = "^"; return true;
            case "underscore": value = "_"; return true;
            case "grave": value = "`"; return true;
            case "circumflex": value = "\u02C6"; return true;
            case "tilde": value = "\u02DC"; return true;
            case "braceleft": value = "{"; return true;
            case "bar": value = "|"; return true;
            case "braceright": value = "}"; return true;
            case "asciitilde": value = "~"; return true;
            case "exclamdown": value = "\u00A1"; return true;
            case "cent": value = "\u00A2"; return true;
            case "sterling": value = "\u00A3"; return true;
            case "currency": value = "\u00A4"; return true;
            case "yen": value = "\u00A5"; return true;
            case "brokenbar": value = "\u00A6"; return true;
            case "section": value = "\u00A7"; return true;
            case "dieresis": value = "\u00A8"; return true;
            case "copyright": value = "\u00A9"; return true;
            case "ordfeminine": value = "\u00AA"; return true;
            case "guillemotleft": value = "\u00AB"; return true;
            case "logicalnot": value = "\u00AC"; return true;
            case "registered": value = "\u00AE"; return true;
            case "macron": value = "\u00AF"; return true;
            case "degree": value = "\u00B0"; return true;
            case "plusminus": value = "\u00B1"; return true;
            case "twosuperior": value = "\u00B2"; return true;
            case "threesuperior": value = "\u00B3"; return true;
            case "acute": value = "\u00B4"; return true;
            case "mu": value = "\u00B5"; return true;
            case "paragraph": value = "\u00B6"; return true;
            case "periodcentered": value = "\u00B7"; return true;
            case "cedilla": value = "\u00B8"; return true;
            case "onesuperior": value = "\u00B9"; return true;
            case "ordmasculine": value = "\u00BA"; return true;
            case "guillemotright": value = "\u00BB"; return true;
            case "onequarter": value = "\u00BC"; return true;
            case "onehalf": value = "\u00BD"; return true;
            case "threequarters": value = "\u00BE"; return true;
            case "questiondown": value = "\u00BF"; return true;
            case "Agrave": value = "\u00C0"; return true;
            case "Aacute": value = "\u00C1"; return true;
            case "Acircumflex": value = "\u00C2"; return true;
            case "Atilde": value = "\u00C3"; return true;
            case "Adieresis": value = "\u00C4"; return true;
            case "Aring": value = "\u00C5"; return true;
            case "AE": value = "\u00C6"; return true;
            case "Ccedilla": value = "\u00C7"; return true;
            case "Egrave": value = "\u00C8"; return true;
            case "Eacute": value = "\u00C9"; return true;
            case "Ecircumflex": value = "\u00CA"; return true;
            case "Edieresis": value = "\u00CB"; return true;
            case "Igrave": value = "\u00CC"; return true;
            case "Iacute": value = "\u00CD"; return true;
            case "Icircumflex": value = "\u00CE"; return true;
            case "Idieresis": value = "\u00CF"; return true;
            case "Eth": value = "\u00D0"; return true;
            case "Ntilde": value = "\u00D1"; return true;
            case "Ograve": value = "\u00D2"; return true;
            case "Oacute": value = "\u00D3"; return true;
            case "Ocircumflex": value = "\u00D4"; return true;
            case "Otilde": value = "\u00D5"; return true;
            case "Odieresis": value = "\u00D6"; return true;
            case "multiply": value = "\u00D7"; return true;
            case "Oslash": value = "\u00D8"; return true;
            case "Ugrave": value = "\u00D9"; return true;
            case "Uacute": value = "\u00DA"; return true;
            case "Ucircumflex": value = "\u00DB"; return true;
            case "Udieresis": value = "\u00DC"; return true;
            case "Yacute": value = "\u00DD"; return true;
            case "Thorn": value = "\u00DE"; return true;
            case "germandbls": value = "\u00DF"; return true;
            case "agrave": value = "\u00E0"; return true;
            case "aacute": value = "\u00E1"; return true;
            case "acircumflex": value = "\u00E2"; return true;
            case "atilde": value = "\u00E3"; return true;
            case "adieresis": value = "\u00E4"; return true;
            case "aring": value = "\u00E5"; return true;
            case "ae": value = "\u00E6"; return true;
            case "ccedilla": value = "\u00E7"; return true;
            case "egrave": value = "\u00E8"; return true;
            case "eacute": value = "\u00E9"; return true;
            case "ecircumflex": value = "\u00EA"; return true;
            case "edieresis": value = "\u00EB"; return true;
            case "igrave": value = "\u00EC"; return true;
            case "iacute": value = "\u00ED"; return true;
            case "icircumflex": value = "\u00EE"; return true;
            case "idieresis": value = "\u00EF"; return true;
            case "eth": value = "\u00F0"; return true;
            case "ntilde": value = "\u00F1"; return true;
            case "ograve": value = "\u00F2"; return true;
            case "oacute": value = "\u00F3"; return true;
            case "ocircumflex": value = "\u00F4"; return true;
            case "otilde": value = "\u00F5"; return true;
            case "odieresis": value = "\u00F6"; return true;
            case "divide": value = "\u00F7"; return true;
            case "oslash": value = "\u00F8"; return true;
            case "ugrave": value = "\u00F9"; return true;
            case "uacute": value = "\u00FA"; return true;
            case "ucircumflex": value = "\u00FB"; return true;
            case "udieresis": value = "\u00FC"; return true;
            case "yacute": value = "\u00FD"; return true;
            case "thorn": value = "\u00FE"; return true;
            case "ydieresis": value = "\u00FF"; return true;
            case "Scaron": value = "\u0160"; return true;
            case "scaron": value = "\u0161"; return true;
            case "Zcaron": value = "\u017D"; return true;
            case "zcaron": value = "\u017E"; return true;
            case "Ydieresis": value = "\u0178"; return true;
            case "florin": value = "\u0192"; return true;
            case "OE": value = "\u0152"; return true;
            case "oe": value = "\u0153"; return true;
            case "Lslash": value = "\u0141"; return true;
            case "lslash": value = "\u0142"; return true;
            case "Euro": value = "\u20AC"; return true;
            case "bullet": value = "\u2022"; return true;
            case "dagger": value = "\u2020"; return true;
            case "daggerdbl": value = "\u2021"; return true;
            case "endash": value = "\u2013"; return true;
            case "emdash": value = "\u2014"; return true;
            case "quoteleft": value = "\u2018"; return true;
            case "quoteright": value = "\u2019"; return true;
            case "quotesinglbase": value = "\u201A"; return true;
            case "quotedblleft": value = "\u201C"; return true;
            case "quotedblright": value = "\u201D"; return true;
            case "quotedblbase": value = "\u201E"; return true;
            case "ellipsis": value = "\u2026"; return true;
            case "perthousand": value = "\u2030"; return true;
            case "guilsinglleft": value = "\u2039"; return true;
            case "guilsinglright": value = "\u203A"; return true;
            case "zero": value = "0"; return true;
            case "one": value = "1"; return true;
            case "two": value = "2"; return true;
            case "three": value = "3"; return true;
            case "four": value = "4"; return true;
            case "five": value = "5"; return true;
            case "six": value = "6"; return true;
            case "seven": value = "7"; return true;
            case "eight": value = "8"; return true;
            case "nine": value = "9"; return true;
            case "dotlessi": value = "\u0131"; return true;
            case "caron": value = "\u02C7"; return true;
            case "breve": value = "\u02D8"; return true;
            case "dotaccent": value = "\u02D9"; return true;
            case "ring": value = "\u02DA"; return true;
            case "ogonek": value = "\u02DB"; return true;
            case "hungarumlaut": value = "\u02DD"; return true;
            case "trademark": value = "\u2122"; return true;
            case "ff": value = "ff"; return true;
            case "fi": value = "fi"; return true;
            case "fl": value = "fl"; return true;
            case "ffi": value = "ffi"; return true;
            case "ffl": value = "ffl"; return true;
            // The glyph list keeps the cedilla letters for these names; composing the comma below would give U+021A/U+021B.
            case "Tcommaaccent": value = "Ţ"; return true;
            case "tcommaaccent": value = "ţ"; return true;
            default:
                // Symbol and ZapfDingbats glyph names (Greek, mathematical and dingbat names).
                if (PdfFontEncodingNames.TryGetSymbolUnicode(glyphName, out int symbolic)) {
                    value = char.ConvertFromUtf32(symbolic);
                    return true;
                }
                return TryDecodeCyrillicGlyphName(glyphName, out value) || TryDecodeAccentedLetterGlyphName(glyphName, out value) ||
                    TryDecodeSizedMathGlyphName(glyphName, out value);
        }
    }

    private static readonly (string Suffix, string Marks)[] AccentGlyphNameSuffixes = {
        ("hungarumlaut", "\u030B"), ("commaaccent", "\u0326\u0327"), ("circumflex", "\u0302"), ("dotaccent", "\u0307"),
        ("dieresis", "\u0308"), ("cedilla", "\u0327"), ("ogonek", "\u0328"), ("macron", "\u0304"), ("acute", "\u0301"),
        ("grave", "\u0300"), ("tilde", "\u0303"), ("breve", "\u0306"), ("caron", "\u030C"), ("ring", "\u030A")
    };

    // Glyph-list names of accented Latin letters are a base letter followed by an accent name ("ccaron", "uring").
    // The letter is the base letter composed with the accent's combining mark, when Unicode has that precomposed letter.
    // "commaaccent" names a comma below, which Unicode encodes as a cedilla for G, K, L, N and R.
    private static bool TryDecodeAccentedLetterGlyphName(string glyphName, out string? value) {
        value = null;
        if (glyphName.Length < 5 || !IsAsciiLetter(glyphName[0])) return false;
        foreach ((string suffix, string marks) in AccentGlyphNameSuffixes) {
            if (glyphName.Length != suffix.Length + 1 || !glyphName.EndsWith(suffix, System.StringComparison.Ordinal)) continue;
            foreach (char mark in marks) {
                string composed;
                try {
                    composed = (glyphName[0].ToString() + mark).Normalize(System.Text.NormalizationForm.FormC);
                } catch (PlatformNotSupportedException) {
                    // Invariant-globalization hosts may not compose non-ASCII text.
                    return false;
                }
                if (composed.Length == 1) {
                    value = composed;
                    return true;
                }
            }
            return false;
        }
        return false;

        static bool IsAsciiLetter(char value) => value is >= 'A' and <= 'Z' or >= 'a' and <= 'z';
    }

    // Fonts for formulas have a sign in several sizes and name each after the sign and its size ("radicalbigg", "summationdisplay").
    private static readonly string[] MathGlyphSizes = { "bigg", "Bigg", "big", "Big", "text", "display" };

    internal static bool TryDecodeSizedMathGlyphName(string glyphName, out string? value) {
        value = null;
        string? size = MathGlyphSizes.FirstOrDefault(suffix => glyphName.EndsWith(suffix, System.StringComparison.Ordinal));
        if (size == null) return false;
        string sign = glyphName.Substring(0, glyphName.Length - size.Length);
        value = sign switch {
            "parenleft" => "(", "parenright" => ")", "bracketleft" => "[", "bracketright" => "]", "braceleft" => "{", "braceright" => "}",
            "slash" => "/", "backslash" => "\\", "angbracketleft" => "\u27E8", "angbracketright" => "\u27E9",
            "floorleft" => "\u230A", "floorright" => "\u230B", "ceilingleft" => "\u2308", "ceilingright" => "\u2309",
            "radical" => "\u221A", "summation" => "\u2211", "product" => "\u220F", "coproduct" => "\u2210",
            "integral" => "\u222B", "contintegral" => "\u222E", "union" => "\u22C3", "intersection" => "\u22C2",
            "logicaland" => "\u22C0", "logicalor" => "\u22C1", "circledot" => "\u2A00", "circleplus" => "\u2A01", "circlemultiply" => "\u2A02",
            _ => null
        };
        return value != null;
    }

    // The glyph list numbers the Cyrillic letters "afii10017" to "afii10193" in the order of their code pages.
    private static bool TryDecodeCyrillicGlyphName(string glyphName, out string? value) {
        value = null;
        if (glyphName.Length != 9 || !glyphName.StartsWith("afii10", System.StringComparison.Ordinal)) return false;
        int number = 0;
        for (int index = 6; index < 9; index++) {
            if (glyphName[index] is < '0' or > '9') return false;
            number = number * 10 + glyphName[index] - '0';
        }
        int letter = number switch {
            23 => 0x0401,
            >= 17 and <= 49 => 0x0410 + number - (number < 23 ? 17 : 18),
            50 => 0x0490,
            >= 51 and <= 61 => 0x0402 + number - 51,
            62 => 0x040E,
            71 => 0x0451,
            >= 65 and <= 97 => 0x0430 + number - (number < 71 ? 65 : 66),
            98 => 0x0491,
            >= 99 and <= 109 => 0x0452 + number - 99,
            110 => 0x045E,
            145 => 0x040F,
            193 => 0x045F,
            _ => 0
        };
        if (letter == 0) return false;
        value = ((char)letter).ToString();
        return true;
    }

    private static bool TryDecodeCompositeGlyphName(string glyphName, out string? value) {
        value = null;
        if (glyphName.IndexOf('_') < 0) {
            return false;
        }

        var builder = new System.Text.StringBuilder(glyphName.Length);
        string[] parts = glyphName.Split('_');
        foreach (string part in parts) {
            if (string.IsNullOrEmpty(part) || !TryDecodeGlyphName(part, out string? partValue)) {
                return false;
            }

            builder.Append(partValue);
        }

        value = builder.ToString();
        return true;
    }

    private static bool TryDecodeUnicodeGlyphName(string glyphName, out string? value) {
        value = null;
        if (glyphName.Length > 3 &&
            glyphName.StartsWith("uni", System.StringComparison.Ordinal) &&
            (glyphName.Length - 3) % 4 == 0) {
            var builder = new System.Text.StringBuilder((glyphName.Length - 3) / 4);
            for (int i = 3; i < glyphName.Length; i += 4) {
                if (!TryParseHexCodePoint(glyphName.Substring(i, 4), out int codePoint) ||
                    !IsValidUnicodeScalar(codePoint)) {
                    return false;
                }

                builder.Append((char)codePoint);
            }

            value = builder.ToString();
            return true;
        }

        if (glyphName.Length >= 5 &&
            glyphName.Length <= 7 &&
            glyphName[0] == 'u' &&
            TryParseHexCodePoint(glyphName.Substring(1), out int scalar) &&
            IsValidUnicodeScalar(scalar)) {
#if NET5_0_OR_GREATER
            value = char.ConvertFromUtf32(scalar);
#else
            value = scalar <= 0xFFFF ? ((char)scalar).ToString() : char.ConvertFromUtf32(scalar);
#endif
            return true;
        }

        return false;
    }

    private static bool IsValidUnicodeScalar(int value) =>
        value >= 0 && value <= 0x10FFFF && (value < 0xD800 || value > 0xDFFF);

    private static bool TryParseHexCodePoint(string text, out int value) {
        value = 0;
        for (int i = 0; i < text.Length; i++) {
            int digit;
            char ch = text[i];
            if (ch >= '0' && ch <= '9') digit = ch - '0';
            else if (ch >= 'A' && ch <= 'F') digit = ch - 'A' + 10;
            else if (ch >= 'a' && ch <= 'f') digit = ch - 'a' + 10;
            else return false;
            value = (value << 4) | digit;
        }

        return true;
    }

    private static PdfDictionary? GetInheritedDictionary(PdfDictionary page, string key, Dictionary<int, PdfIndirectObject> objects) {
        PdfDictionary? current = page;
        // A malformed page tree can make /Parent point back into its own chain.
        var visited = new HashSet<PdfDictionary>();
        while (current is not null && visited.Add(current)) {
            if (current.Items.TryGetValue(key, out var v)) {
                var dict = ResolveDict(v, objects);
                if (dict is not null) return dict;
            }
            if (!current.Items.TryGetValue("Parent", out var p) || p is not PdfReference pr || !PdfObjectLookup.TryGet(objects, pr, out var indr) || indr.Value is not PdfDictionary parent) break;
            current = parent;
        }
        return null;
    }

    private static PdfDictionary? ResolveDict(PdfObject obj, Dictionary<int, PdfIndirectObject> objects) {
        if (obj is PdfDictionary d) return d;
        if (obj is PdfReference r && PdfObjectLookup.TryGet(objects, r, out var ind) && ind.Value is PdfDictionary dd) return dd;
        return null;
    }

    private static PdfArray? ResolveArray(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        if (obj is null) return null;
        if (obj is PdfArray a) return a;
        if (obj is PdfReference r && PdfObjectLookup.TryGet(objects, r, out var ind) && ind.Value is PdfArray aa) return aa;
        return null;
    }

    internal static PdfExtractedImage BuildExtractedImage(
        int pageNumber,
        string resourceName,
        int objectNumber,
        int directStreamIdentity,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        OfficeColor? imageMaskColor = null,
        PdfDictionary? resources = null,
        bool colorizeImageMask = false,
        int maxDecodedStreamBytes = PdfReadLimits.DefaultMaxDecodedStreamBytes,
        OfficeIccRenderingIntent inheritedRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null,
        Func<int, long, bool>? colorFunctionEvaluationBudget = null,
        PdfColorFunctionResolutionContext? functionResolutionContext = null,
        bool inheritedHasAuthoredRenderingIntent = false,
        int maxImageReferenceSteps = PdfReadLimits.DefaultMaxImageReferenceSteps,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        PdfDeferredImagePayloads? deferredPayloads = null,
        bool compositeSoftMasks = false, CancellationToken cancellationToken = default) {
        PreflightImageFilterReferences(stream.Dictionary, objects, maxImageReferenceSteps, cancellationToken);
        int width = ReadImageInteger(stream.Dictionary, "Width", objects);
        int height = ReadImageInteger(stream.Dictionary, "Height", objects);
        int bitsPerComponent = ReadImageInteger(stream.Dictionary, "BitsPerComponent", objects);
        bool isImageMask = PdfImageMaskNormalizer.IsImageMask(stream, objects);
        if (isImageMask && bitsPerComponent == 0) {
            bitsPerComponent = 1;
        }

        PdfObject? colorSpaceObject = stream.Dictionary.Items.TryGetValue("ColorSpace", out var colorSpaceObj) ? colorSpaceObj : null;
        PdfObject? resolvedColorSpaceObject = ResolveColorSpaceResource(colorSpaceObject, resources, objects, out PdfName? deviceFallback);
        PdfObject? effectiveColorSpaceObject = resolvedColorSpaceObject ?? colorSpaceObject;
        string colorSpace = isImageMask ? "ImageMask" : GetNameOrEmpty(effectiveColorSpaceObject, objects);
        string filter = GetFilterName(stream.Dictionary.Items.TryGetValue("Filter", out var filterObj) ? filterObj : null, objects);
        bool hasMalformedFilterDeclaration = Filters.StreamDecoder
            .GetUnsupportedFilters(stream.Dictionary, objects)
            .Contains("MalformedFilterDeclaration");
        bool hasAuthoredRenderingIntent = PdfRenderingIntentResolver.TryRead(
            stream.Dictionary,
            "Intent",
            objects,
            out OfficeIccRenderingIntent authoredRenderingIntent);
        OfficeIccRenderingIntent renderingIntent = hasAuthoredRenderingIntent
            ? authoredRenderingIntent
            : inheritedRenderingIntent;
        bool hasSupportedOutputIntent = !isImageMask && outputIntentColorTransform?.IsSupported == true;

        PdfExtractedImagePayload? payload = null;
        int deferredPayloadIndex = 0;
        if (deferredPayloads is null && functionResolutionContext?.DefersLargeImages == true && (long)width * height >= MinimumDeferredImagePixels &&
            !isImageMask && !hasMalformedFilterDeclaration && deviceFallback == null && IsDctFilterChain(stream.Dictionary, objects) &&
            GetTransparencyMaskKind(stream.Dictionary, objects) == null &&
            (hasSupportedOutputIntent || RequiresDctColorNormalization(stream.Dictionary, colorSpace, transparencyMaskKind: null, objects))) {
            payload = new PdfExtractedImagePayload(new OfficeDeferredImageBytes(() => {
                PdfExtractedImagePayload built;
                try {
                    built = BuildExtractedImagePayload(stream, objects, objectNumber, width, height, bitsPerComponent, isImageMask,
                        colorSpaceObject, effectiveColorSpaceObject, deviceFallback, colorSpace, filter, hasMalformedFilterDeclaration,
                        hasSupportedOutputIntent, imageMaskColor, colorizeImageMask, maxDecodedStreamBytes, renderingIntent,
                        outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, indexedSoftMaskMemo,
                        compositeSoftMasks, cancellationToken);
                } catch (Exception exception) when (exception is not OperationCanceledException) {
                    throw new PdfDeferredImageException(exception);
                }
                return built.Facts.FileExtension == "png" ? built.Bytes : throw new PdfDeferredImageException();
            }), new PdfExtractedImagePayloadFacts("png", OfficeImageInfo.GetContentType(OfficeImageFormat.Png), isImageFile: true,
                transparencyMaskKind: null, transparencyMaskResolved: false));
        } else if (deferredPayloads is null) {
            payload = BuildExtractedImagePayload(stream, objects, objectNumber, width, height, bitsPerComponent, isImageMask,
                colorSpaceObject, effectiveColorSpaceObject, deviceFallback, colorSpace, filter, hasMalformedFilterDeclaration, hasSupportedOutputIntent,
                imageMaskColor, colorizeImageMask, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform,
                colorFunctionEvaluationBudget, functionResolutionContext, indexedSoftMaskMemo, compositeSoftMasks, cancellationToken);
        } else {
            deferredPayloadIndex = deferredPayloads.Add((budget, context, token) => BuildExtractedImagePayload(stream, objects, objectNumber,
                width, height, bitsPerComponent, isImageMask, colorSpaceObject, effectiveColorSpaceObject, deviceFallback, colorSpace, filter,
                hasMalformedFilterDeclaration, hasSupportedOutputIntent, imageMaskColor, colorizeImageMask, maxDecodedStreamBytes,
                renderingIntent, outputIntentColorTransform, budget, context, indexedSoftMaskMemo, compositeSoftMasks, token));
        }

        bool hasDecodeEntry = stream.Dictionary.Items.TryGetValue("Decode", out PdfObject? decodeObject);
        PdfObject? resolvedDecode = PdfObjectLookup.ResolveChain(objects, decodeObject);
        bool hasExplicitDecode = resolvedDecode is PdfArray;
        bool hasMalformedDecode = hasDecodeEntry && resolvedDecode is not (PdfArray or PdfNull);
        int decodeComponentCount = GetDeclaredDeviceColorCount(colorSpace);
        bool hasUnsafePassThroughDecode = hasMalformedDecode ||
            hasExplicitDecode && (decodeComponentCount == 0 ||
             !PdfImageDecodeTransform.IsIdentityColorDecodeOrAbsent(
                 stream.Dictionary,
                 decodeComponentCount,
                 objects));

        return new PdfExtractedImage(
            pageNumber,
            resourceName,
            objectNumber,
            width,
            height,
            bitsPerComponent,
            colorSpace,
            filter,
            payload,
            deferredPayloads,
            deferredPayloadIndex,
            directStreamIdentity,
            isImageMask,
            imageMaskColor ?? OfficeColor.Black,
            renderingIntent,
            hasExplicitDecode: hasExplicitDecode,
            hasDecodeParameters: HasResolvedDecodeParametersEntry(stream.Dictionary, objects, maxImageReferenceSteps, cancellationToken),
            interpolate: stream.Dictionary.Items.TryGetValue("Interpolate", out PdfObject? interpolateObject) &&
                ResolveObject(interpolateObject, objects) is PdfBoolean { Value: true },
            hasAuthoredRenderingIntent: hasAuthoredRenderingIntent || inheritedHasAuthoredRenderingIntent,
            requiresScanDecode: HasScanFilter(filterObj, objects, maxImageReferenceSteps, cancellationToken),
            hasUnsafePassThroughDecode: hasUnsafePassThroughDecode) { ResourceContext = resources };
    }

    // Smaller images cost too little to be worth leaving for later.
    private const long MinimumDeferredImagePixels = 512L * 512L;

    private static PdfExtractedImagePayload BuildExtractedImagePayload(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int objectNumber,
        int width,
        int height,
        int bitsPerComponent,
        bool isImageMask,
        PdfObject? colorSpaceObject,
        PdfObject? effectiveColorSpaceObject,
        PdfName? deviceFallback,
        string colorSpace,
        string filter,
        bool hasMalformedFilterDeclaration,
        bool hasSupportedOutputIntent,
        OfficeColor? imageMaskColor,
        bool colorizeImageMask,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo,
        bool compositeSoftMasks, CancellationToken cancellationToken) {
        byte[] bytes = stream.Data;
        string? extension = null;
        string? mimeType = null;
        bool isImageFile = false;
        bool ownsBytes = false;
        string? transparencyMaskKind = GetTransparencyMaskKind(stream.Dictionary, objects);
        bool transparencyMaskResolved = false;
        // Only drawing combines a mask with an image of another size; extraction reports the image as stored.
        if (colorizeImageMask && !isImageMask && !hasMalformedFilterDeclaration &&
            TryCompositeFineMask(stream, width, height, transparencyMaskKind, objects, maxDecodedStreamBytes,
                unmasked => BuildExtractedImagePayload(unmasked, objects, objectNumber: 0, width, height, bitsPerComponent, isImageMask,
                    colorSpaceObject, effectiveColorSpaceObject, deviceFallback, colorSpace, filter, hasMalformedFilterDeclaration,
                    hasSupportedOutputIntent, imageMaskColor, colorizeImageMask, maxDecodedStreamBytes, renderingIntent,
                    outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, indexedSoftMaskMemo: null,
                    compositeSoftMasks: false, cancellationToken),
                functionResolutionContext, out PdfExtractedImagePayload? composite, cancellationToken)) return composite!;

        // An ICC default can pass structural checks yet have neither a readable
        // profile nor a usable alternate. Resolve it only inside the image budget.
        if (deviceFallback != null && !PdfImageColorSpaceNormalization.TryResolve(effectiveColorSpaceObject, colorSpace,
                objects, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform, colorFunctionEvaluationBudget,
                functionResolutionContext, out _)) {
            effectiveColorSpaceObject = deviceFallback;
            colorSpace = deviceFallback.Name;
        }

        bool hasUnsupportedJpxColorSpaceDeclaration = colorSpaceObject != null &&
            PdfObjectLookup.ResolveChain(objects, effectiveColorSpaceObject) is not PdfName;
        if (!hasMalformedFilterDeclaration && !hasSupportedOutputIntent &&
            !(compositeSoftMasks && transparencyMaskKind == "soft-mask") &&
            TryGetJpxPayload(stream, objects, colorSpace, hasUnsupportedJpxColorSpaceDeclaration, maxDecodedStreamBytes, out byte[] jpxPayload, cancellationToken)) {
            bytes = jpxPayload;
            OfficeIMO.OfficeImageFormat format = OfficeIMO.Drawing.OfficeJpeg2000Header.IsJp2Container(jpxPayload)
                ? OfficeIMO.OfficeImageFormat.Jpeg2000
                : OfficeIMO.OfficeImageFormat.Jpeg2000Codestream;
            extension = OfficeIMO.OfficeImageInfo.GetDefaultExtension(format).TrimStart('.');
            mimeType = OfficeIMO.OfficeImageInfo.GetContentType(format);
            isImageFile = true;
        } else if (!hasMalformedFilterDeclaration && !isImageMask && IsJpxFilterChain(stream.Dictionary, objects)) {
            if (TryBuildJpxPngFile(stream, objects, colorSpaceObject != null ? effectiveColorSpaceObject : null, colorSpace,
                    maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform, colorFunctionEvaluationBudget,
                    functionResolutionContext, out byte[] jpxPngBytes, out string? jpxMaskKind, out bool jpxMaskResolved, cancellationToken)) {
                bytes = jpxPngBytes;
                ownsBytes = true;
                extension = "png";
                mimeType = OfficeImageInfo.GetContentType(OfficeImageFormat.Png);
                isImageFile = true;
                transparencyMaskKind = jpxMaskKind;
                transparencyMaskResolved = jpxMaskResolved;
            }
        } else if (!hasMalformedFilterDeclaration &&
            isImageMask &&
            TryBuildExtractedImageMaskPng(
                stream,
                width,
                height,
                bitsPerComponent,
                objects,
                colorizeImageMask ? imageMaskColor : null,
                maxDecodedStreamBytes,
                out var imageMaskPngBytes, cancellationToken)) {
            bytes = imageMaskPngBytes;
            ownsBytes = true;
            extension = "png";
            mimeType = OfficeImageInfo.GetContentType(OfficeImageFormat.Png);
            isImageFile = true;
        } else if (!hasMalformedFilterDeclaration &&
                   IsDctFilterChain(stream.Dictionary, objects) &&
                   (RequiresDctColorNormalization(stream.Dictionary, colorSpace, transparencyMaskKind, objects) || hasSupportedOutputIntent)) {
            if (TryBuildPngFile(stream, width, height, bitsPerComponent, effectiveColorSpaceObject, colorSpace, filter, objects, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, out var colorManagedJpegPngBytes, cancellationToken: cancellationToken)) {
                bytes = colorManagedJpegPngBytes;
                ownsBytes = true;
                extension = "png";
                mimeType = OfficeImageInfo.GetContentType(OfficeImageFormat.Png);
                isImageFile = true;
                transparencyMaskResolved = IsTransparencyMaskResolvedByPngNormalization(
                    transparencyMaskKind,
                    stream.Dictionary,
                    effectiveColorSpaceObject,
                    colorSpace,
                    bitsPerComponent,
                    objects,
                    maxDecodedStreamBytes);
            } else if (!hasSupportedOutputIntent &&
                       CanPassThroughDctPayload(stream.Dictionary, colorSpace, objects) &&
                       TryGetDctPayload(stream, objects, maxDecodedStreamBytes, out byte[] passThroughJpeg)) {
                bytes = passThroughJpeg;
                extension = "jpg";
                mimeType = OfficeImageInfo.GetContentType(OfficeImageFormat.Jpeg);
                isImageFile = true;
            }
        } else if (!hasMalformedFilterDeclaration &&
                   IsDctFilterChain(stream.Dictionary, objects) &&
                   TryGetDctPayload(stream, objects, maxDecodedStreamBytes, out byte[] jpegPayload)) {
            bytes = jpegPayload;
            extension = "jpg";
            mimeType = OfficeImageInfo.GetContentType(OfficeImageFormat.Jpeg);
            isImageFile = true;
        } else if (!hasMalformedFilterDeclaration &&
                   TryBuildPngFile(stream, width, height, bitsPerComponent, effectiveColorSpaceObject, colorSpace, filter, objects, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, out var pngBytes,
                       objectNumber > 0 ? indexedSoftMaskMemo : null, cancellationToken)) {
            bytes = pngBytes;
            ownsBytes = true;
            extension = "png";
            mimeType = OfficeImageInfo.GetContentType(OfficeImageFormat.Png);
            isImageFile = true;
            transparencyMaskResolved = IsTransparencyMaskResolvedByPngNormalization(
                transparencyMaskKind,
                stream.Dictionary,
                effectiveColorSpaceObject,
                colorSpace,
                bitsPerComponent,
                objects,
                maxDecodedStreamBytes);
        }
        if (compositeSoftMasks && transparencyMaskKind == "soft-mask" && transparencyMaskResolved && extension == "png") {
            bytes = EnsureRgbaPng(bytes, width, height, maxDecodedStreamBytes, cancellationToken);
        }
        return new PdfExtractedImagePayload(bytes, ownsBytes, extension, mimeType, isImageFile, transparencyMaskKind, transparencyMaskResolved);
    }

    private static void PreflightImageFilterReferences(PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject> objects, int maxImageReferenceSteps, CancellationToken cancellationToken) {
        BoundedArrayReferenceResolver? resolver = null;
        string decodeParametersKey = dictionary.Items.ContainsKey("DecodeParms") ? "DecodeParms" : "DP";
        foreach (string key in new[] { "Filter", decodeParametersKey }) {
            if (!dictionary.Items.TryGetValue(key, out PdfObject? value)) continue;
            if (value is not PdfReference &&
                (value is not PdfArray directArray || !directArray.Items.Any(static item => item is PdfReference))) continue;
            resolver ??= new BoundedArrayReferenceResolver(objects, maxImageReferenceSteps, cancellationToken);
            PdfObject? resolved = resolver.Resolve(value);
            if (resolved is not PdfArray array) continue;
            foreach (PdfObject item in array.Items) resolver.Resolve(item);
        }
    }

    private static bool HasResolvedDecodeParametersEntry(
        PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject> objects,
        int maxImageReferenceSteps, CancellationToken cancellationToken) {
        PdfObject? value = dictionary.Items.TryGetValue("DecodeParms", out PdfObject? fullName)
            ? fullName
            : dictionary.Items.TryGetValue("DP", out PdfObject? abbreviation)
                ? abbreviation
                : null;
        var resolver = new BoundedArrayReferenceResolver(objects, maxImageReferenceSteps, cancellationToken);
        PdfObject? resolved = resolver.Resolve(value);
        if (resolved is PdfDictionary) return true;
        if (resolved is not PdfArray array) return false;
        for (int index = 0; index < array.Items.Count; index++) {
            if (resolver.Resolve(array.Items[index]) is PdfDictionary) return true;
        }
        return false;
    }

    private static bool HasScanFilter(PdfObject? filters, Dictionary<int, PdfIndirectObject> objects,
        int maxImageReferenceSteps, CancellationToken cancellationToken) {
        var resolver = new BoundedArrayReferenceResolver(objects, maxImageReferenceSteps, cancellationToken);
        PdfObject? resolved = resolver.Resolve(filters);
        if (resolved is PdfName name) return IsScanFilter(name);
        if (resolved is not PdfArray array) return false;
        for (int index = 0; index < array.Items.Count; index++) {
            if (resolver.Resolve(array.Items[index]) is PdfName entry && IsScanFilter(entry)) return true;
        }
        return false;

        static bool IsScanFilter(PdfName name) => name.Name is "CCITTFaxDecode" or "CCF" or "JPXDecode";
    }

    private sealed class BoundedArrayReferenceResolver {
        private readonly int _maximumReferenceSteps;
        private readonly Dictionary<int, PdfIndirectObject> _objects;
        private readonly CancellationToken _cancellationToken;
        private readonly Dictionary<(int ObjectNumber, int Generation), PdfObject?> _cache = new();
        private int _steps;

        internal BoundedArrayReferenceResolver(Dictionary<int, PdfIndirectObject> objects,
            int maximumReferenceSteps, CancellationToken cancellationToken) {
            _objects = objects;
            _cancellationToken = cancellationToken;
            _maximumReferenceSteps = maximumReferenceSteps;
        }

        internal PdfObject? Resolve(PdfObject? value) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (value is not PdfReference firstReference) return value;
            if (_cache.TryGetValue((firstReference.ObjectNumber, firstReference.Generation), out PdfObject? firstCached))
                return firstCached;
            var visited = new HashSet<(int ObjectNumber, int Generation)>();
            var path = new List<(int ObjectNumber, int Generation)>();
            PdfObject? resolved = value;
            while (resolved is PdfReference reference) {
                var key = (reference.ObjectNumber, reference.Generation);
                if (_cache.TryGetValue(key, out PdfObject? cached)) {
                    resolved = cached;
                    break;
                }
                if (!visited.Add(key) || !PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject indirect)) {
                    resolved = null;
                    break;
                }
                if (++_steps > _maximumReferenceSteps) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxImageReferenceSteps", _maximumReferenceSteps, message: "PDF array reference resolution exceeded the managed work limit.");
                }
                if ((_steps & 255) == 0) _cancellationToken.ThrowIfCancellationRequested();
                path.Add(key);
                resolved = indirect.Value;
            }
            for (int index = 0; index < path.Count; index++) _cache[path[index]] = resolved;
            return resolved;
        }
    }

    private static string? GetTransparencyMaskKind(PdfDictionary dictionary, Dictionary<int, PdfIndirectObject> objects) {
        if (dictionary.Items.TryGetValue("SMaskInData", out PdfObject? embeddedMask) &&
            PdfObjectLookup.ResolveChain(objects, embeddedMask) is not (PdfNull or PdfNumber { Value: 0 })) {
            return "embedded-soft-mask";
        }
        if (dictionary.Items.TryGetValue("SMask", out var softMaskObj)) {
            if (!PdfObjectLookup.TryResolveReferenceChain(objects, softMaskObj, out PdfObject? resolvedSoftMask)) {
                return "soft-mask";
            }
            if (resolvedSoftMask is not PdfNull &&
                (resolvedSoftMask is not PdfName softMaskName ||
                 !string.Equals(softMaskName.Name, "None", System.StringComparison.Ordinal))) {
                return "soft-mask";
            }
        }

        if (!dictionary.Items.TryGetValue("Mask", out var maskObj)) {
            return null;
        }

        if (!PdfObjectLookup.TryResolveReferenceChain(objects, maskObj, out PdfObject? resolvedMask)) {
            return "mask";
        }
        if (resolvedMask is PdfNull) {
            return null;
        }
        if (resolvedMask is PdfArray) {
            return "color-key-mask";
        }

        if (resolvedMask is PdfStream) {
            return "explicit-mask-image";
        }

        if (resolvedMask is PdfName maskName &&
            string.Equals(maskName.Name, "None", System.StringComparison.Ordinal)) {
            return null;
        }

        return "mask";
    }

    private static bool IsTransparencyMaskResolvedByPngNormalization(
        string? transparencyMaskKind,
        PdfDictionary imageDictionary,
        PdfObject? colorSpaceObject,
        string colorSpace,
        int bitsPerComponent,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes) {
        if (string.Equals(transparencyMaskKind, "soft-mask", System.StringComparison.Ordinal)) {
            return true;
        }
        if (!string.Equals(transparencyMaskKind, "color-key-mask", System.StringComparison.Ordinal)) return false;

        int componentCount;
        if (string.Equals(colorSpace, "Indexed", System.StringComparison.Ordinal)) {
            componentCount = 1;
        } else if (PdfImageColorSpaceNormalization.TryResolve(
                colorSpaceObject,
                colorSpace,
                objects,
                maxDecodedStreamBytes,
                out PdfImageColorSpaceNormalization normalization)) {
            componentCount = normalization.SourceColorCount;
        } else {
            return false;
        }

        return PdfImageColorKeyMask.Create(imageDictionary, componentCount, bitsPerComponent, objects) is not null;
    }

    private static string GetFilterName(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        var resolved = PdfObjectLookup.ResolveChain(objects, obj);
        if (resolved is PdfName name) {
            return NormalizeImageFilterName(name.Name);
        }

        if (resolved is PdfArray array) {
            var names = new List<string>();
            foreach (var item in array.Items) {
                var itemResolved = PdfObjectLookup.ResolveChain(objects, item);
                if (itemResolved is PdfName itemName) {
                    names.Add(NormalizeImageFilterName(itemName.Name));
                }
            }

            return string.Join(",", names);
        }

        return string.Empty;
    }

    private static string NormalizeImageFilterName(string name) =>
        string.Equals(name, "DCT", StringComparison.Ordinal) ? "DCTDecode" : name;

    private static string GetNameOrEmpty(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        var resolved = ResolveObject(obj, objects);
        if (resolved is PdfName name) {
            return name.Name;
        }

        if (resolved is PdfArray array && array.Items.Count > 0) {
            var first = ResolveObject(array.Items[0], objects);
            if (first is PdfName firstName) {
                return firstName.Name;
            }
        }

        return string.Empty;
    }

    private static PdfObject? ResolveColorSpaceResource(PdfObject? colorSpaceObject, PdfDictionary? resources, Dictionary<int, PdfIndirectObject> objects) =>
        ResolveColorSpaceResource(colorSpaceObject, resources, objects, out _);

    private static PdfObject? ResolveColorSpaceResource(PdfObject? colorSpaceObject, PdfDictionary? resources,
        Dictionary<int, PdfIndirectObject> objects, out PdfName? deviceFallback) {
        deviceFallback = null;
        if (!PdfObjectLookup.TryResolveReferenceChain(objects, colorSpaceObject, out PdfObject? resolved)) return null;
        if (resolved is not PdfName name || resources == null) {
            return resolved;
        }

        if (!resources.Items.TryGetValue("ColorSpace", out PdfObject? colorSpaceResourcesObject)) {
            return resolved;
        }

        if (!PdfObjectLookup.TryResolveReferenceChain(objects, colorSpaceResourcesObject, out PdfObject? resolvedResources) ||
            resolvedResources is not PdfDictionary colorSpaceResources) return resolved;

        resolved = ResolveNamedColorSpace(name, colorSpaceResources, objects);
        if (resolved is not PdfName device) return resolved;
        string? key = PdfPageColorSpace.DefaultForDevice(device.Name);

        // A bad resource must not change the sample stride or make a readable
        // device image disappear. Diagnostics report the rejected substitution.
        if (key == null || !colorSpaceResources.Items.TryGetValue(key, out var substitute) ||
            ResolveObject(substitute, objects) is not PdfArray { Items.Count: 2 } array) return resolved;
        if (!PdfImageColorSpaceNormalization.IsValidDeviceDefault(array, key, objects)) return resolved;
        if (ResolveObject(array.Items[0], objects) is PdfName { Name: "ICCBased" }) deviceFallback = device;
        return array;
    }

    // Inline image abbreviations are expanded by the content interpreter. In
    // an XObject, RGB, G and CMYK can instead name a palette or another space.
    internal static PdfObject? ResolveNamedColorSpace(PdfName name, PdfDictionary? colorSpaces, Dictionary<int, PdfIndirectObject> objects) {
        if (name.Name is "DeviceGray" or "DeviceRGB" or "DeviceCMYK" ||
            colorSpaces == null || !colorSpaces.Items.TryGetValue(name.Name, out var alias)) return name;
        return PdfObjectLookup.TryResolveReferenceChain(objects, alias, out var resolved) ? resolved : null;
    }

    private static PdfObject? ResolveObject(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        return PdfObjectLookup.Resolve(objects, obj);
    }

    private static bool TryBuildPngFile(
        PdfStream stream,
        int width,
        int height,
        int bitsPerComponent,
        PdfObject? colorSpaceObj,
        string colorSpace,
        string filter,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        out byte[] pngBytes,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = Array.Empty<byte>();
        if (width <= 0 || height <= 0) {
            return false;
        }

        if (IsPackedGray(colorSpace, bitsPerComponent)) {
            if (TryBuildPackedGrayPngFile(stream, width, height, bitsPerComponent, colorSpaceObj, colorSpace, objects,
                    maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform, colorFunctionEvaluationBudget,
                    functionResolutionContext, out bool packedGrayHandled, out pngBytes, cancellationToken)) return true;
            if (packedGrayHandled) return false;
            if (!TryExpandPackedGray(stream, width, height, bitsPerComponent, objects, maxDecodedStreamBytes, out PdfStream expanded, cancellationToken)) return false;
            return TryBuildPngFile(expanded, width, height, 8, colorSpaceObj, colorSpace, string.Empty,
                objects, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform,
                colorFunctionEvaluationBudget, functionResolutionContext, out pngBytes, cancellationToken: cancellationToken);
        }

        if (IsDctFilterChain(stream.Dictionary, objects) &&
            PdfIndexedImageNormalizer.IsIndexedColorSpace(colorSpaceObj, objects)) {
            if (bitsPerComponent != 8 ||
                !TryDecodeDctImage(
                    stream,
                    width,
                    height,
                    expectedColorCount: 1,
                    objects,
                    maxDecodedStreamBytes,
                    out byte[] indexedDctPixels)) {
                return false;
            }

            return PdfIndexedImageNormalizer.TryBuildPngFile(
                colorSpaceObj,
                width,
                height,
                bitsPerComponent,
                stream,
                objects,
                maxDecodedStreamBytes,
                renderingIntent,
                outputIntentColorTransform,
                colorFunctionEvaluationBudget,
                indexedDctPixels,
                functionResolutionContext,
                out pngBytes, cancellationToken: cancellationToken);
        }

        if (PdfIndexedImageNormalizer.TryBuildPngFile(
                colorSpaceObj, width, height, bitsPerComponent, stream, objects,
                maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform,
                colorFunctionEvaluationBudget, decodedPixels: null, functionResolutionContext, out pngBytes,
                indexedSoftMaskMemo, cancellationToken)) {
            return true;
        }

        if (RequiresSampleNormalization(stream, width, height, bitsPerComponent, objects) &&
            !PdfIndexedImageNormalizer.IsIndexedColorSpace(colorSpaceObj, objects)) {
            if (!PdfImageColorSpaceNormalization.TryResolve(colorSpaceObj, colorSpace, objects, maxDecodedStreamBytes, renderingIntent,
                    outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, out var sampleLayout) ||
                !TryNormalizeImageSamples(stream, width, height, bitsPerComponent, sampleLayout, objects,
                    maxDecodedStreamBytes, out PdfStream normalized, cancellationToken)) return false;
            return TryBuildPngFile(normalized, width, height, 8, colorSpaceObj, colorSpace, string.Empty,
                objects, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform,
                colorFunctionEvaluationBudget, functionResolutionContext, out pngBytes, cancellationToken: cancellationToken);
        }

        if (bitsPerComponent != 8) {
            return false;
        }

        if (!PdfImageColorSpaceNormalization.TryResolve(
                colorSpaceObj,
                colorSpace,
                objects,
                maxDecodedStreamBytes,
                renderingIntent,
                outputIntentColorTransform,
                colorFunctionEvaluationBudget,
                functionResolutionContext,
                out var colorNormalization)) {
            return false;
        }
        if (!colorNormalization.TryConsumeEvaluationWork((long)width * height, colorFunctionEvaluationBudget)) {
            return false;
        }

        if (!PdfImageDecodeTransform.TryCreateColorDeclaration(
                stream.Dictionary,
                colorNormalization.SourceColorCount,
                objects,
                out PdfImageDecodeTransform? colorDecodeTransform) ||
            !PdfImageColorKeyMask.TryCreateDeclaration(
                stream.Dictionary,
                colorNormalization.SourceColorCount,
                bitsPerComponent,
                objects,
                out PdfImageColorKeyMask? colorKeyMask)) {
            return false;
        }
        if (IsDctFilterChain(stream.Dictionary, objects)) {
            if (!TryDecodeDctImage(
                    stream,
                    width,
                    height,
                    colorNormalization.SourceColorCount,
                    objects,
                    maxDecodedStreamBytes,
                    out byte[] dctPixels)) {
                return false;
            }

            if (PdfImageMaskSemantics.HasSoftMask(stream.Dictionary, objects)) {
                return TryBuildPngFileWithSoftMask(
                    stream,
                    width,
                    height,
                    bitsPerComponent,
                    colorNormalization,
                    colorDecodeTransform,
                    objects,
                    maxDecodedStreamBytes,
                    dctPixels,
                    out pngBytes, cancellationToken);
            }

            return colorKeyMask is not null
                ? TryBuildPngFileFromDecodedPixelsWithColorKeyMask(
                    width,
                    height,
                    bitsPerComponent,
                    colorNormalization,
                    colorDecodeTransform,
                    colorKeyMask,
                    dctPixels,
                    maxDecodedStreamBytes,
                    out pngBytes, cancellationToken)
                : TryBuildPngFileFromDecodedPixels(
                    width,
                    height,
                    bitsPerComponent,
                    colorNormalization,
                    colorDecodeTransform,
                    dctPixels,
                    maxDecodedStreamBytes,
                    out pngBytes, cancellationToken);
        }

        if (PdfImageMaskSemantics.HasSoftMask(stream.Dictionary, objects)) {
            if (colorNormalization.SourceColorCount != 1 &&
                colorNormalization.SourceColorCount != 3 &&
                colorNormalization.SourceColorCount != 4) {
                return false;
            }

            if (!PdfImageDecodeTransform.TryCreateColor(
                    stream.Dictionary,
                    colorNormalization.SourceColorCount,
                    objects,
                    out PdfImageDecodeTransform? decodeTransform)) {
                return false;
            }
            return TryBuildPngFileWithSoftMask(
                stream,
                width,
                height,
                bitsPerComponent,
                colorNormalization,
                decodeTransform,
                objects,
                maxDecodedStreamBytes,
                decodedBasePixels: null,
                out pngBytes, cancellationToken);
        }

        if (colorKeyMask is not null) {
            if (!TryDecodeImageStream(stream, objects, out byte[] pixels, maxDecodedStreamBytes, cancellationToken)) {
                return false;
            }
            return TryBuildPngFileFromDecodedPixelsWithColorKeyMask(
                width,
                height,
                bitsPerComponent,
                colorNormalization,
                colorDecodeTransform,
                colorKeyMask,
                pixels,
                maxDecodedStreamBytes,
                out pngBytes, cancellationToken);
        }

        if (string.IsNullOrEmpty(filter)) {
            return TryBuildPngFileFromDecodedPixels(width, height, bitsPerComponent, colorNormalization, colorDecodeTransform, stream.Data, maxDecodedStreamBytes, out pngBytes, cancellationToken);
        }

        if (!string.Equals(filter, "FlateDecode", System.StringComparison.Ordinal)) {
            return TryBuildPngFileFromSupportedDecodedStream(stream, width, height, bitsPerComponent, colorNormalization, colorDecodeTransform, objects, maxDecodedStreamBytes, out pngBytes, cancellationToken);
        }

        PdfDictionary? decodeParms = null;
        if (stream.Dictionary.Items.TryGetValue("DecodeParms", out var decodeParmsObj)) {
            decodeParms = ResolveDict(decodeParmsObj, objects);
        }

        int predictor = (int)(decodeParms?.Get<PdfNumber>("Predictor")?.Value ?? 1);
        if (predictor <= 1 || predictor == 2) {
            if (!TryDecodeImageStream(stream, objects, out byte[] pixels, maxDecodedStreamBytes, cancellationToken)) {
                return false;
            }
            return TryBuildPngFileFromDecodedPixels(width, height, bitsPerComponent, colorNormalization, colorDecodeTransform, pixels, maxDecodedStreamBytes, out pngBytes, cancellationToken);
        }

        if (predictor < 10 || predictor > 15) {
            return false;
        }

        if ((colorNormalization.SourceColorCount != 1 && colorNormalization.SourceColorCount != 3) ||
            colorNormalization.RequiresColorConversion ||
            colorDecodeTransform is not null ||
            !CanWrapPngPredictorScanlines(decodeParms, width, bitsPerComponent, colorNormalization.SourceColorCount)) {
            if (!TryDecodeImageStream(stream, objects, out byte[] pixels, maxDecodedStreamBytes, cancellationToken)) {
                return false;
            }
            return TryBuildPngFileFromDecodedPixels(width, height, bitsPerComponent, colorNormalization, colorDecodeTransform, pixels, maxDecodedStreamBytes, out pngBytes, cancellationToken);
        }

        if (!TryDecodeImageStream(stream, objects, out _, maxDecodedStreamBytes, cancellationToken)) {
            return false;
        }

        pngBytes = OfficePngWriter.CreateFromCompressedScanlines(width, height, bitsPerComponent, colorNormalization.PngColorType, stream.Data);
        return true;
    }

    private static bool CanWrapPngPredictorScanlines(PdfDictionary? decodeParms, int width, int bitsPerComponent, int sourceColorCount) {
        if (decodeParms is null) {
            return false;
        }

        int columns = (int)(decodeParms.Get<PdfNumber>("Columns")?.Value ?? 1);
        int colors = (int)(decodeParms.Get<PdfNumber>("Colors")?.Value ?? 1);
        int decodeBitsPerComponent = (int)(decodeParms.Get<PdfNumber>("BitsPerComponent")?.Value ?? 8);
        return columns == width &&
               colors == sourceColorCount &&
               decodeBitsPerComponent == bitsPerComponent;
    }

    private static bool TryBuildPngFileFromSupportedDecodedStream(
        PdfStream stream,
        int width,
        int height,
        int bitsPerComponent,
        PdfImageColorSpaceNormalization colorNormalization,
        PdfImageDecodeTransform? decodeTransform,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        pngBytes = Array.Empty<byte>();
        if (!TryDecodeImageStream(stream, objects, out byte[] pixels, maxDecodedStreamBytes, cancellationToken)) {
            return false;
        }
        return TryBuildPngFileFromDecodedPixels(width, height, bitsPerComponent, colorNormalization, decodeTransform, pixels, maxDecodedStreamBytes, out pngBytes, cancellationToken);
    }

    private static bool TryBuildPngFileFromDecodedPixels(
        int width,
        int height,
        int bitsPerComponent,
        PdfImageColorSpaceNormalization colorNormalization,
        PdfImageDecodeTransform? decodeTransform,
        byte[] pixels,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        pngBytes = Array.Empty<byte>();
        int sourceColorCount = colorNormalization.SourceColorCount;
        int pngColorType = colorNormalization.ProducesTransparency
            ? 6
            : colorNormalization.RequiresColorConversion ? 2 : colorNormalization.PngColorType;
        if (pixels.Length == 0) {
            return false;
        }

        if (!HasSupportedPngSourceColorCount(colorNormalization) ||
            (pngColorType != 0 && pngColorType != 2 && pngColorType != 6)) {
            return false;
        }

        int outputChannels = pngColorType == 0 ? 1 : pngColorType == 6 ? 4 : 3;
        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                outputChannels,
                maxDecodedStreamBytes,
                out _,
                out _)) {
            return false;
        }

        long sourceRowLengthLong = (long)width * sourceColorCount;
        long expectedLengthLong = sourceRowLengthLong * height;
        long outputRowLengthLong = (long)width * outputChannels;
        if (sourceRowLengthLong > int.MaxValue ||
            expectedLengthLong > int.MaxValue ||
            outputRowLengthLong > int.MaxValue) {
            return false;
        }

        int sourceRowLength = (int)sourceRowLengthLong;
        int expectedLength = (int)expectedLengthLong;
        int outputRowLength = (int)outputRowLengthLong;
        if (pixels.Length < expectedLength) {
            return false;
        }

        PdfImageColorConversionBuffer? colorComponents = colorNormalization.RequiresColorConversion
            ? colorNormalization.CreateConversionBuffer()
            : null;
        bool converted = true;
        // The rows go straight into the uncompressed file, so a large picture is not held twice.
        byte[] png = OfficePngWriter.EncodeStoredScanlines(width, height, bitsPerComponent, pngColorType, null, (scanlines, start) => {
            for (int row = 0; row < height; row++) {
                cancellationToken.ThrowIfCancellationRequested();
                int outputRow = start + row * (1 + outputRowLength);
                int sourceRow = row * sourceRowLength;
                scanlines[outputRow] = 0;
                if (colorNormalization.RequiresColorConversion) {
                    for (int pixel = 0; pixel < width; pixel++) {
                        int sourcePixel = sourceRow + pixel * sourceColorCount;
                        int targetPixel = outputRow + 1 + pixel * outputChannels;
                        if (!colorNormalization.TryConvertPixel(pixels, sourcePixel, decodeTransform, colorComponents!, out OfficeColor color)) {
                            converted = false;
                            return;
                        }
                        scanlines[targetPixel] = color.R;
                        scanlines[targetPixel + 1] = color.G;
                        scanlines[targetPixel + 2] = color.B;
                        if (outputChannels == 4) scanlines[targetPixel + 3] = color.A;
                    }
                } else if (sourceColorCount == 4) {
                    CopyDeviceCmykRowAsRgb(pixels, sourceRow, scanlines, outputRow + 1, width, decodeTransform);
                } else if (decodeTransform is not null) {
                    CopyDecodedColorRow(pixels, sourceRow, scanlines, outputRow + 1, width, sourceColorCount, decodeTransform);
                } else {
                    Buffer.BlockCopy(pixels, sourceRow, scanlines, outputRow + 1, outputRowLength);
                }
            }
        });
        if (!converted) return false;
        pngBytes = png;
        return true;
    }

    private static bool TryBuildPngFileFromDecodedPixelsWithColorKeyMask(
        int width,
        int height,
        int bitsPerComponent,
        PdfImageColorSpaceNormalization colorNormalization,
        PdfImageDecodeTransform? decodeTransform,
        PdfImageColorKeyMask colorKeyMask,
        byte[] pixels,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        pngBytes = Array.Empty<byte>();
        int sourceColorCount = colorNormalization.SourceColorCount;
        int pngColorType = colorNormalization.RequiresColorConversion ? 2 : colorNormalization.PngColorType;
        if (pixels.Length == 0) {
            return false;
        }

        if (!HasSupportedPngSourceColorCount(colorNormalization) ||
            (pngColorType != 0 && pngColorType != 2)) {
            return false;
        }

        int outputBaseColors = pngColorType == 0 ? 1 : 3;
        int alphaColorType = pngColorType == 0 ? 4 : 6;
        int outputChannels = outputBaseColors + 1;
        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                outputChannels,
                maxDecodedStreamBytes,
                out _,
                out int scanlineBytes)) {
            return false;
        }
        long sourceRowLengthLong = (long)width * sourceColorCount;
        long expectedLengthLong = sourceRowLengthLong * height;
        long outputRowLengthLong = (long)width * (outputBaseColors + 1);
        if (sourceRowLengthLong > int.MaxValue ||
            expectedLengthLong > int.MaxValue ||
            outputRowLengthLong > int.MaxValue) {
            return false;
        }

        int sourceRowLength = (int)sourceRowLengthLong;
        int expectedLength = (int)expectedLengthLong;
        int outputRowLength = (int)outputRowLengthLong;
        if (pixels.Length < expectedLength) {
            return false;
        }

        byte[] scanlines = new byte[scanlineBytes];
        PdfImageColorConversionBuffer? colorComponents = colorNormalization.RequiresColorConversion
            ? colorNormalization.CreateConversionBuffer()
            : null;
        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int outputRow = row * (1 + outputRowLength);
            int sourceRow = row * sourceRowLength;
            scanlines[outputRow] = 0;

            for (int pixel = 0; pixel < width; pixel++) {
                int sourcePixel = sourceRow + pixel * sourceColorCount;
                int outputPixel = outputRow + 1 + pixel * outputChannels;
                if (colorNormalization.RequiresColorConversion) {
                    if (!colorNormalization.TryConvertPixel(pixels, sourcePixel, decodeTransform, colorComponents!, out OfficeColor color)) return false;
                    scanlines[outputPixel] = color.R;
                    scanlines[outputPixel + 1] = color.G;
                    scanlines[outputPixel + 2] = color.B;
                    scanlines[outputPixel + outputBaseColors] = colorKeyMask.IsTransparent(pixels, sourcePixel)
                        ? (byte)0
                        : color.A;
                } else if (sourceColorCount == 4) {
                    CopyDeviceCmykRowAsRgb(pixels, sourcePixel, scanlines, outputPixel, 1, decodeTransform);
                    scanlines[outputPixel + outputBaseColors] = colorKeyMask.IsTransparent(pixels, sourcePixel)
                        ? (byte)0
                        : (byte)255;
                } else {
                    for (int channel = 0; channel < outputBaseColors; channel++) {
                        scanlines[outputPixel + channel] = TransformColorComponent(pixels[sourcePixel + channel], channel, decodeTransform);
                    }
                    scanlines[outputPixel + outputBaseColors] = colorKeyMask.IsTransparent(pixels, sourcePixel)
                        ? (byte)0
                        : (byte)255;
                }
            }
        }

        pngBytes = OfficePngWriter.EncodeScanlines(
            width,
            height,
            bitsPerComponent,
            alphaColorType,
            scanlines,
            OfficePngCompression.Stored);
        return true;
    }

    private static bool HasSupportedPngSourceColorCount(PdfImageColorSpaceNormalization normalization) =>
        normalization.RequiresColorConversion
            ? normalization.SourceColorCount is >= 1 and <= 32
            : normalization.SourceColorCount is 1 or 3 or 4;

    private static void CopyDecodedColorRow(
        byte[] source,
        int sourceOffset,
        byte[] target,
        int targetOffset,
        int width,
        int sourceColorCount,
        PdfImageDecodeTransform decodeTransform) {
        int rowLength = width * sourceColorCount;
        for (int channel = 0; channel < rowLength; channel++) {
            target[targetOffset + channel] = decodeTransform.TransformColorComponent(source[sourceOffset + channel], channel % sourceColorCount);
        }
    }

    private static void CopyDeviceCmykRowAsRgb(byte[] source, int sourceOffset, byte[] target, int targetOffset, int width, PdfImageDecodeTransform? decodeTransform) {
        for (int pixel = 0; pixel < width; pixel++) {
            int sourcePixel = sourceOffset + pixel * 4;
            int targetPixel = targetOffset + pixel * 3;
            // Neighbouring pixels often repeat.
            if (pixel > 0 && source.AsSpan(sourcePixel, 4).SequenceEqual(source.AsSpan(sourcePixel - 4, 4))) {
                target.AsSpan(targetPixel - 3, 3).CopyTo(target.AsSpan(targetPixel));
                continue;
            }
            byte c = TransformColorComponent(source[sourcePixel], 0, decodeTransform);
            byte m = TransformColorComponent(source[sourcePixel + 1], 1, decodeTransform);
            byte y = TransformColorComponent(source[sourcePixel + 2], 2, decodeTransform);
            byte k = TransformColorComponent(source[sourcePixel + 3], 3, decodeTransform);

            OfficeColorSpaceConverter.FromCmykBytes(c, m, y, k, out target[targetPixel], out target[targetPixel + 1], out target[targetPixel + 2]);
        }
    }

    private static byte TransformColorComponent(byte sample, int componentIndex, PdfImageDecodeTransform? decodeTransform) {
        return decodeTransform is null ? sample : decodeTransform.TransformColorComponent(sample, componentIndex);
    }

    private static bool TryBuildPngFileWithSoftMask(
        PdfStream stream,
        int width,
        int height,
        int bitsPerComponent,
        PdfImageColorSpaceNormalization colorNormalization,
        PdfImageDecodeTransform? decodeTransform,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        byte[]? decodedBasePixels,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        pngBytes = Array.Empty<byte>();
        int sourceColorCount = colorNormalization.SourceColorCount;
        int pngColorType = colorNormalization.PngColorType;
        if (!stream.Dictionary.Items.TryGetValue("SMask", out var softMaskObj)) {
            return false;
        }

        PdfStream? softMask = ResolveStream(softMaskObj, objects);
        if (softMask is null) {
            return false;
        }

        int softMaskWidth = ReadImageInteger(softMask.Dictionary, "Width", objects);
        int softMaskHeight = ReadImageInteger(softMask.Dictionary, "Height", objects);
        int softMaskBitsPerComponent = ReadImageInteger(softMask.Dictionary, "BitsPerComponent", objects);
        string softMaskColorSpace = GetNameOrEmpty(softMask.Dictionary.Items.TryGetValue("ColorSpace", out var softMaskColorSpaceObj) ? softMaskColorSpaceObj : null, objects);
        if (softMaskWidth != width ||
            softMaskHeight != height ||
            softMaskBitsPerComponent != bitsPerComponent ||
            !string.Equals(softMaskColorSpace, "DeviceGray", System.StringComparison.Ordinal) ||
            Filters.StreamDecoder.GetUnsupportedFilters(softMask.Dictionary, objects).Count != 0) {
            return false;
        }

        int outputBaseColors;
        int alphaColorType;
        if (colorNormalization.RequiresColorConversion) {
            outputBaseColors = 3;
            alphaColorType = 6;
        } else if (sourceColorCount == 1 && pngColorType == 0) {
            outputBaseColors = 1;
            alphaColorType = 4;
        } else if (sourceColorCount == 3 && pngColorType == 2) {
            outputBaseColors = 3;
            alphaColorType = 6;
        } else if (sourceColorCount == 4 && pngColorType == 2) {
            outputBaseColors = 3;
            alphaColorType = 6;
        } else {
            return false;
        }

        int outputChannels = outputBaseColors + 1;
        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                outputChannels,
                maxDecodedStreamBytes,
                out _,
                out int scanlineBytes)) {
            return false;
        }

        byte[] basePixels;
        if (decodedBasePixels is null) {
            if (!TryDecodeImageStream(stream, objects, out basePixels, maxDecodedStreamBytes, cancellationToken)) return false;
        } else {
            basePixels = decodedBasePixels;
        }
        if (!TryDecodeImageStream(softMask, objects, out byte[] alphaPixels, maxDecodedStreamBytes, cancellationToken)) {
            return false;
        }
        long baseRowLengthLong = (long)width * sourceColorCount;
        long alphaRowLengthLong = width;
        long expectedBaseLengthLong = baseRowLengthLong * height;
        long expectedAlphaLengthLong = alphaRowLengthLong * height;
        long outputRowLengthLong = (long)width * (outputBaseColors + 1);
        if (baseRowLengthLong > int.MaxValue ||
            expectedBaseLengthLong > int.MaxValue ||
            expectedAlphaLengthLong > int.MaxValue ||
            outputRowLengthLong > int.MaxValue) {
            return false;
        }

        int baseRowLength = (int)baseRowLengthLong;
        int alphaRowLength = (int)alphaRowLengthLong;
        int expectedBaseLength = (int)expectedBaseLengthLong;
        int expectedAlphaLength = (int)expectedAlphaLengthLong;
        int outputRowLength = (int)outputRowLengthLong;
        if (basePixels.Length < expectedBaseLength || alphaPixels.Length < expectedAlphaLength) {
            return false;
        }

        if (!PdfImageDecodeTransform.TryCreateColor(
                softMask.Dictionary,
                1,
                objects,
                out PdfImageDecodeTransform? alphaDecodeTransform)) {
            return false;
        }
        byte[] scanlines = new byte[scanlineBytes];
        PdfImageColorConversionBuffer? colorComponents = colorNormalization.RequiresColorConversion
            ? colorNormalization.CreateConversionBuffer()
            : null;
        // Samples that need neither conversion nor a Decode mapping are interleaved with the mask as they are.
        bool copiesSamples = !colorNormalization.RequiresColorConversion && sourceColorCount != 4 &&
            decodeTransform is null && alphaDecodeTransform is null;
        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int outputRow = row * (1 + outputRowLength);
            int baseRow = row * baseRowLength;
            int alphaRow = row * alphaRowLength;
            scanlines[outputRow] = 0;

            if (copiesSamples) {
                InterleaveAlphaRow(basePixels, baseRow, alphaPixels, alphaRow, scanlines, outputRow + 1, width, outputBaseColors);
                continue;
            }

            for (int pixel = 0; pixel < width; pixel++) {
                int outputPixel = outputRow + 1 + pixel * outputChannels;
                int basePixel = baseRow + pixel * sourceColorCount;
                if (colorNormalization.RequiresColorConversion) {
                    if (!colorNormalization.TryConvertPixel(basePixels, basePixel, decodeTransform, colorComponents!, out OfficeColor color)) return false;
                    scanlines[outputPixel] = color.R;
                    scanlines[outputPixel + 1] = color.G;
                    scanlines[outputPixel + 2] = color.B;
                    byte maskAlpha = TransformColorComponent(alphaPixels[alphaRow + pixel], 0, alphaDecodeTransform);
                    scanlines[outputPixel + outputBaseColors] = (byte)Math.Round(color.A * maskAlpha / 255D);
                } else if (sourceColorCount == 4) {
                    CopyDeviceCmykRowAsRgb(basePixels, basePixel, scanlines, outputPixel, 1, decodeTransform);
                    scanlines[outputPixel + outputBaseColors] = TransformColorComponent(alphaPixels[alphaRow + pixel], 0, alphaDecodeTransform);
                } else {
                    for (int channel = 0; channel < outputBaseColors; channel++) {
                        scanlines[outputPixel + channel] = TransformColorComponent(basePixels[basePixel + channel], channel, decodeTransform);
                    }
                    scanlines[outputPixel + outputBaseColors] = TransformColorComponent(alphaPixels[alphaRow + pixel], 0, alphaDecodeTransform);
                }
            }
        }

        pngBytes = OfficePngWriter.EncodeScanlines(
            width,
            height,
            bitsPerComponent,
            alphaColorType,
            scanlines,
            OfficePngCompression.Stored);
        return true;
    }

    private static void InterleaveAlphaRow(byte[] samples, int sampleOffset, byte[] alpha, int alphaOffset,
        byte[] target, int targetOffset, int width, int colors) {
        if (colors == 3) {
            // Four source bytes hold a pixel and the first sample of the next one, which the alpha value replaces.
            int first = 0;
            for (; first < width - 1; first++) {
                uint color = System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(samples.AsSpan(sampleOffset, 4)) & 0x00FFFFFFU;
                System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(target.AsSpan(targetOffset, 4), color | (uint)alpha[alphaOffset + first] << 24);
                sampleOffset += 3;
                targetOffset += 4;
            }
            for (int pixel = first; pixel < width; pixel++) {
                target[targetOffset] = samples[sampleOffset];
                target[targetOffset + 1] = samples[sampleOffset + 1];
                target[targetOffset + 2] = samples[sampleOffset + 2];
                target[targetOffset + 3] = alpha[alphaOffset + pixel];
                sampleOffset += 3;
                targetOffset += 4;
            }
            return;
        }

        for (int pixel = 0; pixel < width; pixel++) {
            for (int channel = 0; channel < colors; channel++) target[targetOffset++] = samples[sampleOffset++];
            target[targetOffset++] = alpha[alphaOffset + pixel];
        }
    }

    private static bool TryDecodeSoftMask(
        PdfStream stream,
        int width,
        int height,
        int bitsPerComponent,
        Dictionary<int, PdfIndirectObject> objects,
        out byte[] alphaPixels) {
        alphaPixels = Array.Empty<byte>();
        if (!stream.Dictionary.Items.TryGetValue("SMask", out var softMaskObj)) {
            return false;
        }

        PdfStream? softMask = ResolveStream(softMaskObj, objects);
        if (softMask is null) {
            return false;
        }

        int softMaskWidth = ReadImageInteger(softMask.Dictionary, "Width", objects);
        int softMaskHeight = ReadImageInteger(softMask.Dictionary, "Height", objects);
        int softMaskBitsPerComponent = ReadImageInteger(softMask.Dictionary, "BitsPerComponent", objects);
        string softMaskColorSpace = GetNameOrEmpty(softMask.Dictionary.Items.TryGetValue("ColorSpace", out var softMaskColorSpaceObj) ? softMaskColorSpaceObj : null, objects);
        if (softMaskWidth != width ||
            softMaskHeight != height ||
            softMaskBitsPerComponent != bitsPerComponent ||
            !string.Equals(softMaskColorSpace, "DeviceGray", System.StringComparison.Ordinal) ||
            Filters.StreamDecoder.GetUnsupportedFilters(softMask.Dictionary, objects).Count != 0) {
            return false;
        }

        if (!TryDecodeImageStream(softMask, objects, out alphaPixels)) {
            return false;
        }
        ApplySoftMaskDecode(softMask.Dictionary, alphaPixels, objects);
        return true;
    }

    private static void ApplySoftMaskDecode(PdfDictionary softMaskDictionary, byte[] alphaPixels, Dictionary<int, PdfIndirectObject> objects) {
        if (alphaPixels.Length == 0 ||
            !softMaskDictionary.Items.ContainsKey("Decode")) {
            return;
        }

        for (int i = 0; i < alphaPixels.Length; i++) {
            alphaPixels[i] = DecodeImageComponent(softMaskDictionary, 0, alphaPixels[i], objects);
        }
    }

    private static PdfStream? ResolveStream(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        return PdfObjectLookup.TryResolveReferenceChain(objects, obj, out PdfObject? resolved)
            ? resolved as PdfStream
            : null;
    }

}
