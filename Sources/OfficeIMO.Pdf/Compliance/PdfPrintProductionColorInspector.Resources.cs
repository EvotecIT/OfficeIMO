using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal static partial class PdfPrintProductionColorInspector {
    private sealed class ImageContexts : List<ImageContext> {
        private readonly HashSet<ImageContext> _seen = new(new ImageContextEqualityComparer());

        internal void TryAdd(ImageContext context) {
            if (_seen.Add(context)) Add(context);
        }
    }

    private sealed class ShadingContexts : List<ShadingContext> {
        private readonly HashSet<ShadingContext> _seen = new(new ShadingContextEqualityComparer());

        internal void TryAdd(ShadingContext context) {
            if (_seen.Add(context)) Add(context);
        }
    }

    private sealed class ImageContextEqualityComparer : IEqualityComparer<ImageContext> {
        public bool Equals(ImageContext? left, ImageContext? right) => ReferenceEquals(left, right) ||
            left != null && right != null && ReferenceEquals(left.Stream, right.Stream) &&
            (ReferenceEquals(left.Aliases, right.Aliases) || left.Aliases.SetEquals(right.Aliases));

        public int GetHashCode(ImageContext context) => unchecked(
            System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(context.Stream) * 31 + context.Aliases.ValueHashCode);
    }

    private sealed class ShadingContextEqualityComparer : IEqualityComparer<ShadingContext> {
        public bool Equals(ShadingContext? left, ShadingContext? right) => ReferenceEquals(left, right) ||
            left != null && right != null && ReferenceEquals(left.Dictionary, right.Dictionary) &&
            ReferenceEquals(left.Stream, right.Stream) &&
            (ReferenceEquals(left.Aliases, right.Aliases) || left.Aliases.SetEquals(right.Aliases));

        public int GetHashCode(ShadingContext context) => unchecked(
            (System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(context.Dictionary) * 31 +
             (context.Stream == null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(context.Stream))) * 31 +
            context.Aliases.ValueHashCode);
    }

    private static void AddContentStream(
        PdfStream stream,
        ColorSpaceAliases aliases,
        PdfDictionary? resources,
        ContentStreamContexts streams,
        PdfObject? inheritedFontObject = null,
        int? pageSequenceId = null,
        ContentColorStateSnapshot? initialColorState = null,
        bool fromType3Glyph = false) {
        streams.TryAdd(new ContentStreamContext(
            stream,
            aliases,
            resources,
            inheritedFontObject,
            pageSequenceId,
            initialColorState,
            fromType3Glyph));
    }

    private static bool AddResolvedShadingContext(
        PdfObject value,
        int depth,
        ColorSpaceAliases aliases,
        Dictionary<int, PdfIndirectObject> objects,
        ShadingContexts shadings,
        int maximumObjectDepth) {
        PdfObject? resolved = ResolveObject(objects, value, depth, maximumObjectDepth);
        PdfDictionary? shading = resolved switch {
            PdfDictionary dictionary => dictionary,
            PdfStream stream => stream.Dictionary,
            _ => null
        };
        if (shading == null) return false;
        PdfStream? shadingStream = resolved as PdfStream;
        shadings.TryAdd(new ShadingContext(shading, shadingStream, aliases));
        return true;
    }

    private static void AddImageContext(
        PdfStream image,
        ColorSpaceAliases aliases,
        ImageContexts images) {
        images.TryAdd(new ImageContext(image, aliases));
    }

    private static ReachableResourceCollection CollectReachableResourceContexts(
        ContentStreamContexts streams,
        int firstContext,
        Dictionary<int, PdfIndirectObject> objects,
        ImageContexts images,
        ShadingContexts shadings,
        HashSet<PdfDictionary> graphicsStates,
        PdfReadLimits limits,
        System.Threading.CancellationToken cancellationToken) {
        var contentDepths = new List<int>();
        for (int index = firstContext; index < streams.Count; index++) contentDepths.Add(0);

        int transparencyGroups = 0;
        bool hasType3Image = false;
        PdfObject? activePageFontObject = null;
        var pageFontStack = new Stack<PdfObject?>();
        var activePageColorState = new ContentColorState();
        for (int localIndex = 0; localIndex < contentDepths.Count; localIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            ContentStreamContext context = streams[firstContext + localIndex];
            bool isPageContent = contentDepths[localIndex] == 0;
            int nextLocalIndex = localIndex + 1;
            var logicalStreams = new List<PdfStream> { context.Stream };
            if (isPageContent && context.PageSequenceId is int pageSequenceId) {
                while (nextLocalIndex < contentDepths.Count &&
                       contentDepths[nextLocalIndex] == 0 &&
                       streams[firstContext + nextLocalIndex].PageSequenceId == pageSequenceId) {
                    logicalStreams.Add(streams[firstContext + nextLocalIndex].Stream);
                    nextLocalIndex++;
                }
            }
            if (!PdfContentStreamSequenceDecoder.TryDecode(
                    logicalStreams,
                    objects,
                    limits,
                    enforcePageContentLimit: isPageContent,
                    out string decodedContent)) {
                for (int index = localIndex; index < nextLocalIndex; index++) {
                    streams[firstContext + index].ResourceInspectionIncomplete = true;
                }
                localIndex = nextLocalIndex - 1;
                continue;
            }

            bool contextWasUninspectable = false;
            PdfObject? activeFontObject = isPageContent ? activePageFontObject : context.InheritedFontObject;
            Stack<PdfObject?> fontStack = isPageContent ? pageFontStack : new Stack<PdfObject?>();
            ContentColorState colorState = isPageContent
                ? activePageColorState
                : new ContentColorState(context.InitialColorState);
            try {
                PdfContentStreamInterpreter.Interpret(
                    decodedContent,
                    limits.MaxContentOperations,
                    operation => {
                        cancellationToken.ThrowIfCancellationRequested();
                        streams.ChargeOperation();
                        if (context.FromType3Glyph && operation.InlineImage != null && !operation.HasInvalidOperands)
                            hasType3Image = true;
                        if (!TryTrackResourceColorState(operation, context.Aliases, colorState)) {
                            contextWasUninspectable = true;
                        }
                        switch (operation.Name) {
                            case "q":
                                if (operation.HasInvalidOperands || operation.Operands.Count != 0) {
                                    contextWasUninspectable = true;
                                } else {
                                    fontStack.Push(activeFontObject);
                                }
                                break;
                            case "Q":
                                if (operation.HasInvalidOperands || operation.Operands.Count != 0 || fontStack.Count == 0) {
                                    contextWasUninspectable = true;
                                } else {
                                    activeFontObject = fontStack.Pop();
                                }
                                break;
                            case "Do":
                                if (operation.HasInvalidOperands ||
                                    operation.Operands.Count != 1 ||
                                    operation.Operands[0] is not string xObjectName ||
                                    !TryResolveResource(
                                        context.Resources,
                                        "XObject",
                                        xObjectName,
                                        objects,
                                        limits.MaxObjectNestingDepth,
                                        out PdfObject? xObject) ||
                                    ResolveObject(
                                        objects,
                                        xObject,
                                        0,
                                        limits.MaxObjectNestingDepth,
                                        out int xObjectDepth) is not PdfStream xObjectStream) {
                                    contextWasUninspectable = true;
                                    break;
                                }
                                string? subtype = ResolveName(
                                    xObjectStream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtypeObject)
                                        ? subtypeObject
                                        : null,
                                    objects,
                                    limits.MaxObjectNestingDepth);
                                if (!HasValidOptionalDictionaryType(
                                        xObjectStream.Dictionary,
                                        "XObject",
                                        objects,
                                        limits.MaxObjectNestingDepth)) {
                                    contextWasUninspectable = true;
                                } else if (string.Equals(subtype, "Image", StringComparison.Ordinal)) {
                                    AddImageContext(xObjectStream, context.Aliases, images);
                                    hasType3Image |= context.FromType3Glyph;
                                } else if (!string.Equals(subtype, "Form", StringComparison.Ordinal) ||
                                    !IsStructurallyValidFormXObject(
                                        xObjectStream.Dictionary,
                                        xObjectDepth,
                                        objects,
                                        limits.MaxObjectNestingDepth) ||
                                    !AddNestedStream(
                                        xObjectStream,
                                        xObjectDepth,
                                        context.Resources,
                                        context.Aliases,
                                        contentDepths[localIndex] + 1,
                                        streams,
                                        contentDepths,
                                        objects,
                                        limits,
                                        ref transparencyGroups,
                                        activeFontObject,
                                        colorState.Capture(),
                                        context.FromType3Glyph)) {
                                    contextWasUninspectable = true;
                                }
                                break;
                            case "sh":
                                if (operation.HasInvalidOperands ||
                                    operation.Operands.Count != 1 ||
                                    operation.Operands[0] is not string shadingName ||
                                    !TryResolveResource(
                                        context.Resources,
                                        "Shading",
                                        shadingName,
                                        objects,
                                        limits.MaxObjectNestingDepth,
                                        out PdfObject? shadingObject)) {
                                    contextWasUninspectable = true;
                                    break;
                                }
                                if (!AddResolvedShadingContext(
                                        shadingObject!,
                                        0,
                                        context.Aliases,
                                        objects,
                                        shadings,
                                        limits.MaxObjectNestingDepth)) {
                                    contextWasUninspectable = true;
                                }
                                break;
                            case "gs":
                                if (operation.HasInvalidOperands ||
                                    operation.Operands.Count != 1 ||
                                    operation.Operands[0] is not string graphicsStateName ||
                                    !TryResolveResource(
                                        context.Resources,
                                        "ExtGState",
                                        graphicsStateName,
                                        objects,
                                        limits.MaxObjectNestingDepth,
                                        out PdfObject? graphicsStateObject) ||
                                    ResolveObject(
                                        objects,
                                        graphicsStateObject,
                                        0,
                                        limits.MaxObjectNestingDepth,
                                        out int graphicsStateDepth) is not PdfDictionary graphicsState) {
                                    contextWasUninspectable = true;
                                    break;
                                }
                                graphicsStates.Add(graphicsState);
                                if (!TryAddSoftMaskStream(
                                        graphicsState,
                                        graphicsStateDepth,
                                        context,
                                        contentDepths[localIndex] + 1,
                                        streams,
                                        contentDepths,
                                        objects,
                                        limits,
                                        ref transparencyGroups,
                                        colorState.Capture())) {
                                    contextWasUninspectable = true;
                                }
                                break;
                            case "scn":
                            case "SCN":
                                if (operation.Operands.Count > 0 &&
                                    operation.Operands[operation.Operands.Count - 1] is string patternName &&
                                    !TryAddPatternContext(
                                        patternName,
                                        context,
                                        contentDepths[localIndex] + 1,
                                        streams,
                                        contentDepths,
                                        objects,
                                        shadings,
                                        graphicsStates,
                                        limits,
                                        ref transparencyGroups,
                                        colorState.Capture())) {
                                    contextWasUninspectable = true;
                                }
                                break;
                            case "Tf":
                                if (operation.HasInvalidOperands ||
                                    operation.Operands.Count != 2 ||
                                    operation.Operands[0] is not string fontName ||
                                    operation.Operands[1] is not double fontSize ||
                                    double.IsNaN(fontSize) ||
                                    double.IsInfinity(fontSize) ||
                                    !TryResolveResource(
                                        context.Resources,
                                        "Font",
                                        fontName,
                                        objects,
                                        limits.MaxObjectNestingDepth,
                                        out activeFontObject)) {
                                    contextWasUninspectable = true;
                                }
                                break;
                            case "Tj":
                            case "TJ":
                            case "'":
                            case "\"":
                                if (operation.HasInvalidOperands ||
                                    activeFontObject == null ||
                                    !TryAddShownType3CharProcs(
                                        activeFontObject,
                                        operation,
                                        context,
                                        contentDepths[localIndex] + 1,
                                        streams,
                                        contentDepths,
                                        objects,
                                        limits,
                                        ref transparencyGroups,
                                        colorState.Capture())) {
                                    contextWasUninspectable = true;
                                }
                                break;
                        }
                    },
                    inlineImageComponentCount: colorSpaceName => ResolveInlineImageComponentCount(
                        new PdfName(colorSpaceName),
                        objects,
                        limits.MaxObjectNestingDepth,
                        limits.MaxDecodedStreamBytes,
                        context.Aliases),
                    maxNestingDepth: limits.MaxContentNestingDepth,
                    maxGraphicsStateDepth: limits.MaxGraphicsStateDepth,
                    maxOperands: limits.MaxContentOperands,
                    dispatchInvalidOperations: true,
                    inlineImageArrayComponentCount: colorSpace => ResolveInlineImageComponentCount(
                        colorSpace,
                        objects,
                        limits.MaxObjectNestingDepth,
                        limits.MaxDecodedStreamBytes,
                        context.Aliases));
                if (isPageContent) activePageFontObject = activeFontObject;
            } catch (Exception exception) when (
                exception is InvalidDataException ||
                exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf } limit &&
                    limit.LimitName != nameof(PdfReadLimitKind.PrintProductionContexts) &&
                    limit.LimitName != nameof(PdfReadLimitKind.PrintProductionOperations) ||
                exception is FormatException) {
                // Resource traversal owns reachability. If it cannot resolve a referenced
                // resource, the later color pass cannot recover that missing evidence.
                for (int index = localIndex; index < nextLocalIndex; index++) {
                    streams[firstContext + index].ResourceInspectionIncomplete = true;
                }
                localIndex = nextLocalIndex - 1;
                continue;
            }
            if (contextWasUninspectable) {
                for (int index = localIndex; index < nextLocalIndex; index++) {
                    streams[firstContext + index].ResourceInspectionIncomplete = true;
                }
            }
            localIndex = nextLocalIndex - 1;
        }

        return new ReachableResourceCollection(transparencyGroups, hasType3Image);
    }

    private static bool TryTrackResourceColorState(
        PdfContentOperation operation,
        ColorSpaceAliases aliases,
        ContentColorState colorState) {
        if (operation.HasInvalidOperands) return false;
        switch (operation.Name) {
            case "q":
                if (operation.Operands.Count != 0) return false;
                colorState.Stack.Push(colorState.Capture());
                return true;
            case "Q":
                if (operation.Operands.Count != 0 || colorState.Stack.Count == 0) return false;
                colorState.Restore(colorState.Stack.Pop());
                return true;
            case "rg":
                return HasNumericColorOperands(operation, 3) &&
                    SetTrackedColorSpace(colorState, aliases.DefaultRgb ?? ColorSpaceUsage.DeviceRgb, stroke: false);
            case "RG":
                return HasNumericColorOperands(operation, 3) &&
                    SetTrackedColorSpace(colorState, aliases.DefaultRgb ?? ColorSpaceUsage.DeviceRgb, stroke: true);
            case "k":
                return HasNumericColorOperands(operation, 4) &&
                    SetTrackedColorSpace(colorState, aliases.DefaultCmyk ?? ColorSpaceUsage.DeviceCmyk, stroke: false);
            case "K":
                return HasNumericColorOperands(operation, 4) &&
                    SetTrackedColorSpace(colorState, aliases.DefaultCmyk ?? ColorSpaceUsage.DeviceCmyk, stroke: true);
            case "g":
                return HasNumericColorOperands(operation, 1) &&
                    SetTrackedColorSpace(colorState, aliases.DefaultGray ?? ColorSpaceUsage.DeviceGray, stroke: false);
            case "G":
                return HasNumericColorOperands(operation, 1) &&
                    SetTrackedColorSpace(colorState, aliases.DefaultGray ?? ColorSpaceUsage.DeviceGray, stroke: true);
            case "cs":
                return SetTrackedColorSpace(colorState, ClassifySelectedColorSpace(operation, aliases), stroke: false);
            case "CS":
                return SetTrackedColorSpace(colorState, ClassifySelectedColorSpace(operation, aliases), stroke: true);
            default:
                return true;
        }
    }

    private static bool SetTrackedColorSpace(
        ContentColorState state,
        ColorSpaceUsage usage,
        bool stroke) {
        if (stroke) {
            state.StrokeUsesDeviceRgb = usage.UsesDeviceRgb;
            state.StrokeUsesDeviceCmyk = usage.UsesDeviceCmyk;
            state.StrokeUsesDeviceIndependentColor = usage.UsesDeviceIndependent;
            state.StrokeComponentCount = usage.ComponentCount;
            state.StrokeUsesPattern = usage.UsesPattern;
        } else {
            state.FillUsesDeviceRgb = usage.UsesDeviceRgb;
            state.FillUsesDeviceCmyk = usage.UsesDeviceCmyk;
            state.FillUsesDeviceIndependentColor = usage.UsesDeviceIndependent;
            state.FillComponentCount = usage.ComponentCount;
            state.FillUsesPattern = usage.UsesPattern;
        }
        return usage.IsKnown;
    }

    private static bool AddNestedStream(
        PdfStream stream,
        int objectDepth,
        PdfDictionary? inheritedResources,
        ColorSpaceAliases inheritedAliases,
        int contentDepth,
        ContentStreamContexts streams,
        List<int> contentDepths,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        ref int transparencyGroups,
        PdfObject? inheritedFontObject = null,
        ContentColorStateSnapshot? initialColorState = null,
        bool fromType3Glyph = false) {
        if (contentDepth > limits.MaxContentNestingDepth) return false;
        if (!TryResolveNestedStreamResources(
                stream,
                objectDepth,
                inheritedResources,
                inheritedAliases,
                objects,
                limits,
                streams,
                out PdfDictionary? resources,
                out ColorSpaceAliases aliases)) return false;

        int count = streams.Count;
        AddContentStream(
            stream,
            aliases,
            resources,
            streams,
            inheritedFontObject,
            initialColorState: initialColorState,
            fromType3Glyph: fromType3Glyph);
        if (streams.Count == count) return true;
        contentDepths.Add(contentDepth);
        if (IsTransparencyGroup(stream.Dictionary, objects, limits.MaxObjectNestingDepth)) transparencyGroups++;
        return true;
    }

    private static bool TryResolveNestedStreamResources(
        PdfStream stream,
        int objectDepth,
        PdfDictionary? inheritedResources,
        ColorSpaceAliases inheritedAliases,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        ContentStreamContexts streams,
        out PdfDictionary? resources,
        out ColorSpaceAliases aliases) {
        resources = inheritedResources;
        aliases = inheritedAliases;
        if (!stream.Dictionary.Items.TryGetValue("Resources", out PdfObject? resourcesObject)) return true;
        if (ResolveObject(
                objects,
                resourcesObject,
                objectDepth + 1,
                limits.MaxObjectNestingDepth,
                out _) is not PdfDictionary directResources) return false;
        resources = directResources;
        aliases = streams.GetOrCreateAliases(directResources, objects, limits);
        return true;
    }

    private static bool TryAddSoftMaskStream(
        PdfDictionary graphicsState,
        int graphicsStateDepth,
        ContentStreamContext context,
        int contentDepth,
        ContentStreamContexts streams,
        List<int> contentDepths,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        ref int transparencyGroups,
        ContentColorStateSnapshot initialColorState) {
        if (!graphicsState.Items.TryGetValue("SMask", out PdfObject? softMaskObject)) return true;
        if (string.Equals(
                ResolveName(softMaskObject, objects, limits.MaxObjectNestingDepth),
                "None",
                StringComparison.Ordinal)) return true;
        if (ResolveObject(
                objects,
                softMaskObject,
                graphicsStateDepth + 1,
                limits.MaxObjectNestingDepth,
                out int softMaskDepth) is not PdfDictionary softMask ||
            ResolveName(
                softMask.Items.TryGetValue("S", out PdfObject? softMaskSubtypeObject)
                    ? softMaskSubtypeObject
                    : null,
                objects,
                limits.MaxObjectNestingDepth) is not string softMaskSubtype ||
            softMaskSubtype is not ("Alpha" or "Luminosity") ||
            !softMask.Items.TryGetValue("G", out PdfObject? groupObject) ||
            ResolveObject(
                objects,
                groupObject,
                softMaskDepth + 1,
                limits.MaxObjectNestingDepth,
                out int groupDepth) is not PdfStream group) return false;
        if (!TryResolveNestedStreamResources(
                group,
                groupDepth,
                context.Resources,
                context.Aliases,
                objects,
                limits,
                streams,
                out PdfDictionary? groupResources,
                out ColorSpaceAliases groupAliases) ||
            !string.Equals(
                ResolveName(
                    group.Dictionary.Items.TryGetValue("Subtype", out PdfObject? groupSubtypeObject)
                        ? groupSubtypeObject
                        : null,
                    objects,
                    limits.MaxObjectNestingDepth),
                "Form",
                StringComparison.Ordinal) ||
            !IsStructurallyValidFormXObject(
                group.Dictionary,
                groupDepth,
                objects,
                limits.MaxObjectNestingDepth) ||
            !TryClassifyTransparencyGroup(
                group.Dictionary,
                groupAliases,
                objects,
                limits.MaxObjectNestingDepth,
                limits.MaxDecodedStreamBytes,
                out bool isTransparencyGroup,
                out ColorSpaceUsage? groupColorSpace) ||
            !isTransparencyGroup ||
            !HasValidSoftMaskOptions(
                softMask,
                softMaskSubtype,
                groupColorSpace,
                objects,
                limits.MaxObjectNestingDepth,
                limits.MaxDecodedStreamBytes)) return false;
        return AddNestedStream(
            group,
            groupDepth,
            groupResources,
            groupAliases,
            contentDepth,
            streams,
            contentDepths,
            objects,
            limits,
            ref transparencyGroups,
            initialColorState: initialColorState,
            fromType3Glyph: context.FromType3Glyph);
    }

    private static bool HasValidSoftMaskOptions(
        PdfDictionary softMask,
        string softMaskSubtype,
        ColorSpaceUsage? groupColorSpace,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth,
        int maximumDecodedStreamBytes) {
        if (softMask.Items.TryGetValue("TR", out PdfObject? transferObject)) {
            PdfObject? transfer = ResolveObject(objects, transferObject, 0, maximumObjectDepth);
            if (transfer is not PdfNull &&
                transfer is not PdfName { Name: "Identity" } &&
                !PdfColorSpaceFunctionResolver.TryCreateFunction(
                    transferObject,
                    inputCount: 1,
                    outputCount: 1,
                    objects,
                    maximumDecodedStreamBytes,
                    out _)) return false;
        }

        if (string.Equals(softMaskSubtype, "Luminosity", StringComparison.Ordinal) &&
            groupColorSpace is not { IsKnown: true, ComponentCount: > 0 }) return false;
        if (!string.Equals(softMaskSubtype, "Luminosity", StringComparison.Ordinal) ||
            !softMask.Items.TryGetValue("BC", out PdfObject? backdropObject)) return true;
        PdfObject? backdrop = ResolveObject(objects, backdropObject, 0, maximumObjectDepth);
        if (backdrop is PdfNull) return true;
        if (groupColorSpace is not { IsKnown: true, ComponentCount: > 0 } ||
            backdrop is not PdfArray values ||
            values.Items.Count != groupColorSpace.ComponentCount) return false;
        foreach (PdfObject value in values.Items) {
            if (ResolveObject(objects, value, 0, maximumObjectDepth) is not PdfNumber number ||
                double.IsNaN(number.Value) ||
                double.IsInfinity(number.Value)) return false;
        }
        return true;
    }

    private static bool TryAddPatternContext(
        string patternName,
        ContentStreamContext context,
        int contentDepth,
        ContentStreamContexts streams,
        List<int> contentDepths,
        Dictionary<int, PdfIndirectObject> objects,
        ShadingContexts shadings,
        HashSet<PdfDictionary> graphicsStates,
        PdfReadLimits limits,
        ref int transparencyGroups,
        ContentColorStateSnapshot initialColorState) {
        if (!TryResolveResource(
                context.Resources,
                "Pattern",
                patternName,
                objects,
                limits.MaxObjectNestingDepth,
                out PdfObject? patternObject)) return false;
        PdfObject? resolved = ResolveObject(
            objects,
            patternObject,
            0,
            limits.MaxObjectNestingDepth,
            out int patternDepth);
        PdfDictionary? pattern = resolved switch {
            PdfDictionary dictionary => dictionary,
            PdfStream stream => stream.Dictionary,
            _ => null
        };
        if (pattern == null ||
            !pattern.Items.TryGetValue("Type", out PdfObject? patternObjectType) ||
            ResolveName(
                patternObjectType,
                objects,
                limits.MaxObjectNestingDepth) is not string resolvedPatternType ||
            !string.Equals(resolvedPatternType, "Pattern", StringComparison.Ordinal) ||
            !pattern.Items.TryGetValue("PatternType", out PdfObject? patternTypeObject) ||
            ResolveObject(
                objects,
                patternTypeObject,
                patternDepth + 1,
                limits.MaxObjectNestingDepth) is not PdfNumber patternType) return false;
        if (patternType.Value == 1D && resolved is PdfStream tilingPattern) {
            if (!IsStructurallyValidTilingPatternResource(
                    tilingPattern.Dictionary,
                    patternDepth,
                    objects,
                    limits.MaxObjectNestingDepth)) return false;
            return AddNestedStream(
                tilingPattern,
                patternDepth,
                context.Resources,
                context.Aliases,
                contentDepth,
                streams,
                contentDepths,
                objects,
                limits,
                ref transparencyGroups,
                initialColorState: initialColorState,
                fromType3Glyph: context.FromType3Glyph);
        }
        if (patternType.Value == 2D && pattern.Items.TryGetValue("Shading", out PdfObject? shadingObject)) {
            if (!HasOptionalExactFiniteNumberArray(pattern, "Matrix", 6, objects, limits.MaxObjectNestingDepth)) return false;
            if (pattern.Items.TryGetValue("ExtGState", out PdfObject? graphicsStateObject)) {
                PdfObject? resolvedGraphicsState = ResolveObject(
                        objects,
                        graphicsStateObject,
                        patternDepth + 1,
                        limits.MaxObjectNestingDepth,
                        out int graphicsStateDepth);
                if (resolvedGraphicsState is not PdfNull) {
                    if (resolvedGraphicsState is not PdfDictionary graphicsState) return false;
                    graphicsStates.Add(graphicsState);
                    if (!TryAddSoftMaskStream(
                            graphicsState,
                            graphicsStateDepth,
                            context,
                            contentDepth,
                            streams,
                            contentDepths,
                            objects,
                            limits,
                            ref transparencyGroups,
                            initialColorState)) return false;
                }
            }
            return AddResolvedShadingContext(
                shadingObject,
                patternDepth + 1,
                context.Aliases,
                objects,
                shadings,
                limits.MaxObjectNestingDepth);
        }
        return false;
    }

    private static bool IsStructurallyValidTilingPattern(
        PdfDictionary pattern,
        int patternDepth,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth) {
        if (!TryResolveInteger(pattern, "PaintType", objects, maximumObjectDepth, 1, 2, out _) ||
            !TryResolveInteger(pattern, "TilingType", objects, maximumObjectDepth, 1, 3, out _) ||
            !HasExactFiniteNumberArray(pattern, "BBox", 4, objects, maximumObjectDepth, out double[] bounds) ||
            bounds[2] <= bounds[0] || bounds[3] <= bounds[1] ||
            !TryResolveNumber(pattern, "XStep", objects, maximumObjectDepth, out double xStep) ||
            !TryResolveNumber(pattern, "YStep", objects, maximumObjectDepth, out double yStep) ||
            double.IsNaN(xStep) || double.IsInfinity(xStep) ||
            double.IsNaN(yStep) || double.IsInfinity(yStep) || xStep == 0D || yStep == 0D ||
            !pattern.Items.TryGetValue("Resources", out PdfObject? resourcesObject) ||
            ResolveObject(
                objects,
                resourcesObject,
                patternDepth + 1,
                maximumObjectDepth,
                out _) is not PdfDictionary ||
            !HasOptionalExactFiniteNumberArray(pattern, "Matrix", 6, objects, maximumObjectDepth)) {
            return false;
        }

        return true;
    }

    internal static bool IsStructurallyValidTilingPatternResource(
        PdfDictionary pattern,
        int patternDepth,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth) {
        return string.Equals(
                ResolveName(
                    pattern.Items.TryGetValue("Type", out PdfObject? typeObject) ? typeObject : null,
                    objects,
                    maximumObjectDepth),
                "Pattern",
                StringComparison.Ordinal) &&
            TryResolveInteger(pattern, "PatternType", objects, maximumObjectDepth, 1, 1, out _) &&
            IsStructurallyValidTilingPattern(pattern, patternDepth, objects, maximumObjectDepth);
    }

    internal static bool IsStructurallyValidShadingPatternResource(
        PdfDictionary pattern,
        int patternDepth,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth,
        out PdfObject? graphicsStateObject) {
        graphicsStateObject = null;
        if (!string.Equals(
                ResolveName(
                    pattern.Items.TryGetValue("Type", out PdfObject? typeObject) ? typeObject : null,
                    objects,
                    maximumObjectDepth),
                "Pattern",
                StringComparison.Ordinal) ||
            !TryResolveInteger(pattern, "PatternType", objects, maximumObjectDepth, 2, 2, out _) ||
            !pattern.Items.TryGetValue("Shading", out PdfObject? shadingObject) ||
            ResolveObject(objects, shadingObject, patternDepth + 1, maximumObjectDepth) is not (PdfDictionary or PdfStream) ||
            !HasOptionalExactFiniteNumberArray(pattern, "Matrix", 6, objects, maximumObjectDepth)) {
            return false;
        }

        if (!pattern.Items.TryGetValue("ExtGState", out graphicsStateObject)) return true;
        PdfObject? resolvedGraphicsState = ResolveObject(
            objects,
            graphicsStateObject,
            patternDepth + 1,
            maximumObjectDepth);
        if (resolvedGraphicsState is PdfNull) {
            graphicsStateObject = null;
            return true;
        }
        return resolvedGraphicsState is PdfDictionary;
    }

    internal static bool IsStructurallyValidFormXObject(
        PdfDictionary form,
        int formDepth,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth) {
        if (!HasValidOptionalDictionaryType(form, "XObject", objects, maximumObjectDepth) ||
            !string.Equals(
                ResolveName(
                    form.Items.TryGetValue("Subtype", out PdfObject? subtypeObject) ? subtypeObject : null,
                    objects,
                    maximumObjectDepth),
                "Form",
                StringComparison.Ordinal) ||
            !HasExactFiniteNumberArray(form, "BBox", 4, objects, maximumObjectDepth, out double[] bounds) ||
            bounds[2] < bounds[0] || bounds[3] < bounds[1] ||
            !HasOptionalExactFiniteNumberArray(form, "Matrix", 6, objects, maximumObjectDepth)) {
            return false;
        }

        if (form.Items.TryGetValue("FormType", out PdfObject? formTypeObject) &&
            ResolveObject(objects, formTypeObject, formDepth + 1, maximumObjectDepth) is not PdfNull) {
            if (!TryResolveInteger(form, "FormType", objects, maximumObjectDepth, 1, 1, out _)) return false;
        }

        return !form.Items.TryGetValue("Resources", out PdfObject? resourcesObject) ||
            ResolveObject(objects, resourcesObject, formDepth + 1, maximumObjectDepth, out _) is PdfNull or PdfDictionary;
    }

    private static bool HasValidOptionalDictionaryType(
        PdfDictionary dictionary,
        string expectedType,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth) {
        if (!dictionary.Items.TryGetValue("Type", out PdfObject? typeObject)) return true;
        if (ResolveObject(objects, typeObject, 0, maximumObjectDepth) is PdfNull) return true;
        return string.Equals(
            ResolveName(typeObject, objects, maximumObjectDepth),
            expectedType,
            StringComparison.Ordinal);
    }

    private static bool TryAddShownType3CharProcs(
        PdfObject fontObject,
        PdfContentOperation operation,
        ContentStreamContext context,
        int contentDepth,
        ContentStreamContexts streams,
        List<int> contentDepths,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        ref int transparencyGroups,
        ContentColorStateSnapshot initialColorState) {
        if (ResolveObject(
                objects,
                fontObject,
                0,
                limits.MaxObjectNestingDepth,
                out int fontDepth) is not PdfDictionary font) return false;
        string? subtype = ResolveName(
            font.Items.TryGetValue("Subtype", out PdfObject? subtypeObject) ? subtypeObject : null,
            objects,
            limits.MaxObjectNestingDepth);
        if (!string.Equals(subtype, "Type3", StringComparison.Ordinal)) return true;
        if (!font.Items.TryGetValue("CharProcs", out PdfObject? charProcsObject) ||
            ResolveObject(
                objects,
                charProcsObject,
                fontDepth + 1,
                limits.MaxObjectNestingDepth,
                out int charProcsDepth) is not PdfDictionary charProcs) return false;
        if (!TryGetType3GlyphNames(font, objects, limits.MaxObjectNestingDepth, out Dictionary<int, string> glyphNames) ||
            !TryGetShownTextBytes(operation, out List<byte[]> shownText)) return false;

        PdfDictionary? resources = context.Resources;
        ColorSpaceAliases aliases = context.Aliases;
        if (font.Items.TryGetValue("Resources", out PdfObject? resourcesObject)) {
            if (ResolveObject(
                    objects,
                    resourcesObject,
                    fontDepth + 1,
                    limits.MaxObjectNestingDepth,
                    out _) is not PdfDictionary fontResources) return false;
            resources = fontResources;
            aliases = CreateColorSpaceAliases(
                fontResources,
                objects,
                limits.MaxObjectNestingDepth,
                limits.MaxDecodedStreamBytes);
        }
        var shownGlyphNames = new HashSet<string>(StringComparer.Ordinal);
        foreach (byte[] text in shownText) {
            for (int index = 0; index < text.Length; index++) {
                if (!glyphNames.TryGetValue(text[index], out string? glyphName)) return false;
                shownGlyphNames.Add(glyphName);
            }
        }
        foreach (string glyphName in shownGlyphNames) {
            if (!charProcs.Items.TryGetValue(glyphName, out PdfObject? charProcObject)) return false;
            if (ResolveObject(
                    objects,
                    charProcObject,
                    charProcsDepth + 1,
                    limits.MaxObjectNestingDepth,
                    out int charProcDepth) is not PdfStream charProc ||
                !AddNestedStream(
                    charProc,
                    charProcDepth,
                    resources,
                    aliases,
                    contentDepth,
                    streams,
                    contentDepths,
                    objects,
                    limits,
                    ref transparencyGroups,
                    initialColorState: initialColorState,
                    fromType3Glyph: true)) return false;
        }
        return true;
    }

    internal static bool TryGetType3GlyphNames(
        PdfDictionary font,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth,
        out Dictionary<int, string> glyphNames) {
        glyphNames = null!;
        if (!font.Items.TryGetValue("Encoding", out PdfObject? encodingObject)) return false;
        PdfObject? resolvedEncoding = ResolveObject(objects, encodingObject, 0, maximumObjectDepth);
        PdfDictionary? encoding = resolvedEncoding as PdfDictionary;
        string baseEncoding = "StandardEncoding";
        if (resolvedEncoding is PdfName encodingName) {
            baseEncoding = encodingName.Name;
        } else if (encoding == null) {
            return false;
        }
        if (encoding?.Items.TryGetValue("BaseEncoding", out PdfObject? baseEncodingObject) == true) {
            if (ResolveObject(objects, baseEncodingObject, 0, maximumObjectDepth) is not PdfName baseEncodingName) {
                return false;
            }
            baseEncoding = baseEncodingName.Name;
        }
        if (!PdfType3GlyphEncoding.TryCreate(baseEncoding, out glyphNames)) return false;
        if (encoding?.Items.TryGetValue("Differences", out PdfObject? differencesObject) != true) return true;
        if (ResolveObject(objects, differencesObject, 0, maximumObjectDepth) is not PdfArray differences) return false;

        int code = -1;
        foreach (PdfObject item in differences.Items) {
            PdfObject? resolved = ResolveObject(objects, item, 0, maximumObjectDepth);
            if (resolved is PdfNumber number) {
                if (double.IsNaN(number.Value) || double.IsInfinity(number.Value) ||
                    number.Value != Math.Truncate(number.Value) || number.Value < 0D || number.Value > 255D) return false;
                code = (int)number.Value;
            } else if (resolved is PdfName name && code >= 0 && code <= 255) {
                glyphNames[code++] = name.Name;
            } else {
                return false;
            }
        }
        return true;
    }

    internal static bool TryGetShownTextBytes(PdfContentOperation operation, out List<byte[]> shownText) {
        shownText = new List<byte[]>();
        if (string.Equals(operation.Name, "TJ", StringComparison.Ordinal)) {
            if (operation.Operands.Count != 1 || operation.Operands[0] is not List<object> items) return false;
            foreach (object item in items) {
                if (item is byte[] bytes) {
                    shownText.Add(bytes);
                } else if (item is not double value || double.IsNaN(value) || double.IsInfinity(value)) {
                    return false;
                }
            }
            return true;
        }

        int expectedOperandCount = string.Equals(operation.Name, "\"", StringComparison.Ordinal) ? 3 : 1;
        if (operation.Operands.Count != expectedOperandCount ||
            operation.Operands[operation.Operands.Count - 1] is not byte[] text) return false;
        shownText.Add(text);
        return true;
    }

    private static bool IsTransparencyGroup(
        PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth) =>
        dictionary.Items.TryGetValue("Group", out PdfObject? groupObject) &&
        ResolveObject(objects, groupObject, 0, maximumObjectDepth) is PdfDictionary group &&
        string.Equals(
            ResolveName(
                group.Items.TryGetValue("S", out PdfObject? subtypeObject) ? subtypeObject : null,
                objects,
                maximumObjectDepth),
            "Transparency",
            StringComparison.Ordinal);

    private static bool TryResolveResource(
        PdfDictionary? resources,
        string category,
        string name,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumObjectDepth,
        out PdfObject? resource) {
        resource = null;
        return resources != null &&
            resources.Items.TryGetValue(category, out PdfObject? categoryObject) &&
            ResolveObject(objects, categoryObject, 0, maximumObjectDepth) is PdfDictionary entries &&
            entries.Items.TryGetValue(name, out resource);
    }

}
