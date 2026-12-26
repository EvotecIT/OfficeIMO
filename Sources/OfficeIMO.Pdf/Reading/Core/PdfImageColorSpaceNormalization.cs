using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Resolves image sample color spaces that can be normalized to managed PNG output.
/// This is also the canonical converter for Indexed palette base color spaces.
/// </summary>
internal sealed class PdfImageColorSpaceNormalization {
    private const int MaxColorSpaceNesting = 8;
    private readonly PdfPageColorSpace _colorSpace;
    private readonly OfficeIccColorProfile? _iccProfile;
    private readonly PdfImageColorSpaceNormalization? _alternateNormalization;
    private readonly PdfColorSpaceTintTransform? _tintTransform;
    private readonly double[] _componentRanges;
    private readonly int _evaluationCost;
    private readonly long _maximumEvaluationWork;
    private readonly OfficeIccRenderingIntent _renderingIntent;
    private readonly PdfOutputIntentColorTransform? _outputIntentColorTransform;

    private PdfImageColorSpaceNormalization(
        PdfPageColorSpace colorSpace,
        int pngColorType,
        OfficeIccColorProfile? iccProfile = null,
        double[]? componentRanges = null,
        PdfImageColorSpaceNormalization? alternateNormalization = null,
        PdfColorSpaceTintTransform? tintTransform = null,
        int? sourceColorCount = null,
        bool usesIccApproximation = false,
        int evaluationCost = 0,
        long maximumEvaluationWork = 0L,
        OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null) {
        _colorSpace = usesIccApproximation ? PdfPageColorSpace.IccFallback(colorSpace, componentRanges) : colorSpace;
        SourceColorCount = sourceColorCount ?? iccProfile?.ComponentCount ?? colorSpace.ComponentCount;
        PngColorType = pngColorType;
        _iccProfile = iccProfile;
        _alternateNormalization = alternateNormalization;
        _tintTransform = tintTransform;
        _componentRanges = componentRanges ?? CreateUnitRanges(SourceColorCount);
        _evaluationCost = Math.Max(0, evaluationCost);
        _maximumEvaluationWork = Math.Max(0L, maximumEvaluationWork);
        _renderingIntent = renderingIntent;
        _outputIntentColorTransform = outputIntentColorTransform;
        UsesIccApproximation = usesIccApproximation;
        // Pixel loops ask this for every sample, so it is settled once from the fixed declaration.
        RequiresColorConversion = _outputIntentColorTransform != null || _iccProfile != null || _alternateNormalization != null ||
            _colorSpace.SuppressesPaint ||
            _colorSpace.Kind is PdfPageColorSpaceKind.CalGray or PdfPageColorSpaceKind.CalRgb or
            PdfPageColorSpaceKind.Lab or PdfPageColorSpaceKind.Indexed || HasNonUnitComponentRange();
    }

    internal int SourceColorCount { get; }

    internal int PngColorType { get; }

    internal bool ProducesTransparency => _colorSpace.SuppressesPaint;

    internal PdfPageColorSpaceKind Kind => _colorSpace.Kind;

    internal bool RequiresColorConversion { get; }

    internal bool UsesIccApproximation { get; }

    internal bool CanConvertPixelCount(long pixelCount) =>
        pixelCount >= 0L &&
        (_evaluationCost == 0 ||
         (_maximumEvaluationWork > 0L && pixelCount <= _maximumEvaluationWork / _evaluationCost));

    internal bool TryConsumeEvaluationWork(
        long pixelCount,
        Func<int, long, bool>? sharedEvaluationBudget) =>
        CanConvertPixelCount(pixelCount) &&
        (_evaluationCost == 0 || sharedEvaluationBudget == null ||
         sharedEvaluationBudget(_evaluationCost, pixelCount));

    internal PdfImageColorConversionBuffer CreateConversionBuffer() =>
        new PdfImageColorConversionBuffer(
            SourceColorCount,
            _alternateNormalization?.CreateConversionBuffer());

    internal bool TryConvertPixel(
        byte[] samples,
        int offset,
        PdfImageDecodeTransform? decodeTransform,
        PdfImageColorConversionBuffer conversionBuffer,
        out OfficeColor color) {
        color = OfficeColor.Black;
        if (conversionBuffer == null || conversionBuffer.Components.Length < SourceColorCount ||
            offset < 0 || offset > samples.Length - SourceColorCount) return false;
        uint packed = 0U;
        int entry = -1;
        if (SourceColorCount <= sizeof(uint)) {
            for (int component = 0; component < SourceColorCount; component++) packed = packed << 8 | samples[offset + component];
            if (conversionBuffer.TryGetRecent(packed, decodeTransform, out entry, out color)) return true;
        }
        double[] components = conversionBuffer.Components;
        for (int component = 0; component < SourceColorCount; component++) {
            double value = decodeTransform == null
                ? samples[offset + component] / 255D
                : decodeTransform.TransformColorComponentValue(samples[offset + component], component);
            if (decodeTransform == null) value = MapUnitToComponentRange(component, value);
            components[component] = value;
        }
        if (!TryConvertComponents(components, conversionBuffer, out color)) return false;
        if (entry >= 0) conversionBuffer.SetRecent(entry, packed, color);
        return true;
    }

    internal bool TryConvertComponents(IReadOnlyList<double> components, out OfficeColor color) =>
        TryConvertComponents(components, CreateConversionBuffer(), out color);

    internal bool TryConvertComponents(
        IReadOnlyList<double> components,
        PdfImageColorConversionBuffer conversionBuffer,
        out OfficeColor color) {
        if (_outputIntentColorTransform != null &&
            TryApplyDirectOutputIntent(
                components,
                conversionBuffer,
                _outputIntentColorTransform,
                _renderingIntent,
                out color)) return true;
        if (!TryConvertComponentsCore(components, conversionBuffer, out color)) return false;
        if (_outputIntentColorTransform != null) {
            color = _outputIntentColorTransform.Apply(color, _renderingIntent);
        }
        return true;
    }

    private bool TryApplyDirectOutputIntent(
        IReadOnlyList<double> components,
        PdfImageColorConversionBuffer conversionBuffer,
        PdfOutputIntentColorTransform outputIntentColorTransform,
        OfficeIccRenderingIntent renderingIntent,
        out OfficeColor color) {
        color = OfficeColor.Black;
        if (components == null || components.Count < SourceColorCount) return false;
        if (!CanApplyDirectOutputIntent(outputIntentColorTransform)) return false;
        if (_alternateNormalization == null) {
            return outputIntentColorTransform.TryApplyDirect(_colorSpace, components, renderingIntent, out color);
        }

        PdfImageColorConversionBuffer? alternateBuffer = conversionBuffer.Alternate;
        if (alternateBuffer == null) return false;
        double[] clippedComponents = ClipComponentsToRanges(components);
        IReadOnlyList<double> alternateComponents = clippedComponents;
        if (_tintTransform != null) {
            alternateComponents = alternateBuffer.Components;
            if (!_tintTransform(clippedComponents, alternateBuffer.Components)) return false;
        }
        return _alternateNormalization.TryApplyDirectOutputIntent(
            alternateComponents,
            alternateBuffer,
            outputIntentColorTransform,
            renderingIntent,
            out color);
    }

    private bool CanApplyDirectOutputIntent(PdfOutputIntentColorTransform outputIntentColorTransform) =>
        _alternateNormalization?.CanApplyDirectOutputIntent(outputIntentColorTransform) ??
        outputIntentColorTransform.CanApplyDirect(_colorSpace);

    private bool TryConvertComponentsCore(
        IReadOnlyList<double> components,
        PdfImageColorConversionBuffer conversionBuffer,
        out OfficeColor color) {
        color = OfficeColor.Black;
        if (components == null || components.Count < SourceColorCount) return false;
        if (_iccProfile != null) {
            double[] normalized = components as double[] ?? new double[SourceColorCount];
            for (int index = 0; index < SourceColorCount; index++) {
                double minimum = _componentRanges[index * 2];
                double maximum = _componentRanges[index * 2 + 1];
                double value = components[index];
                normalized[index] = value <= minimum ? 0D : value >= maximum ? 1D : (value - minimum) / (maximum - minimum);
            }
            return _iccProfile.TryConvert(normalized, _renderingIntent, out color);
        }
        if (_alternateNormalization != null) {
            double[] clippedComponents = ClipComponentsToRanges(components);
            PdfImageColorConversionBuffer? alternateBuffer = conversionBuffer.Alternate;
            if (alternateBuffer == null) return false;
            IReadOnlyList<double> alternateComponents = clippedComponents;
            if (_tintTransform != null) {
                alternateComponents = alternateBuffer.Components;
                if (!_tintTransform(clippedComponents, alternateBuffer.Components)) return false;
            }
            return _alternateNormalization.TryConvertComponents(alternateComponents, alternateBuffer, out color);
        }
        if (_colorSpace.Kind == PdfPageColorSpaceKind.DeviceCmyk) {
            byte cyan = ToByte(ClipComponentToRange(components[0], 0));
            byte magenta = ToByte(ClipComponentToRange(components[1], 1));
            byte yellow = ToByte(ClipComponentToRange(components[2], 2));
            byte black = ToByte(ClipComponentToRange(components[3], 3));
            OfficeColorSpaceConverter.FromCmykBytes(cyan, magenta, yellow, black, out byte red, out byte green, out byte blue);
            color = OfficeColor.FromRgb(red, green, blue);
            return true;
        }
        return _colorSpace.TryConvertColor(components, out color);
    }

    private PdfImageColorSpaceNormalization WithOutputIntent(
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        OfficeIccRenderingIntent renderingIntent) =>
        new PdfImageColorSpaceNormalization(
            _colorSpace,
            PngColorType,
            _iccProfile,
            _componentRanges,
            _alternateNormalization,
            _tintTransform,
            SourceColorCount,
            UsesIccApproximation,
            _evaluationCost,
            _maximumEvaluationWork,
            renderingIntent,
            outputIntentColorTransform);

    internal double MapLookupByteToComponent(int component, byte value) =>
        MapUnitToComponentRange(component, value / 255D);

    /// <summary>Maps a colour-space component into the sample interval used by packed image data.</summary>
    internal double MapComponentToUnitRange(int component, double value) {
        double minimum = _componentRanges[component * 2];
        double maximum = _componentRanges[component * 2 + 1];
        if (maximum <= minimum) return 0D;
        return Math.Max(0D, Math.Min(1D, (value - minimum) / (maximum - minimum)));
    }

    private bool HasNonUnitComponentRange() {
        for (int component = 0; component < SourceColorCount; component++) {
            int offset = component * 2;
            if (_componentRanges[offset] != 0D || _componentRanges[offset + 1] != 1D) return true;
        }
        return false;
    }

    private double[] ClipComponentsToRanges(IReadOnlyList<double> components) {
        double[] clipped = components as double[] ?? new double[SourceColorCount];
        for (int index = 0; index < SourceColorCount; index++) {
            double minimum = _componentRanges[index * 2];
            double maximum = _componentRanges[index * 2 + 1];
            double value = components[index];
            clipped[index] = value < minimum ? minimum : value > maximum ? maximum : value;
        }
        return clipped;
    }

    private double ClipComponentToRange(double value, int component) {
        double minimum = _componentRanges[component * 2];
        double maximum = _componentRanges[component * 2 + 1];
        return value < minimum ? minimum : value > maximum ? maximum : value;
    }

    internal static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        out PdfImageColorSpaceNormalization normalization) =>
        TryResolve(
            colorSpaceObj,
            colorSpaceName,
            objects,
            PdfReadLimits.DefaultMaxDecodedStreamBytes,
            OfficeIccRenderingIntent.RelativeColorimetric,
            colorFunctionEvaluationBudget: null,
            functionResolutionContext: null,
            depth: 0,
            out normalization);

    internal static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out PdfImageColorSpaceNormalization normalization) =>
        TryResolve(
            colorSpaceObj,
            colorSpaceName,
            objects,
            maxDecodedStreamBytes,
            OfficeIccRenderingIntent.RelativeColorimetric,
            colorFunctionEvaluationBudget: null,
            functionResolutionContext: null,
            depth: 0,
            out normalization);

    internal static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        out PdfImageColorSpaceNormalization normalization) =>
        TryResolve(
            colorSpaceObj,
            colorSpaceName,
            objects,
            maxDecodedStreamBytes,
            renderingIntent,
            colorFunctionEvaluationBudget: null,
            functionResolutionContext: null,
            depth: 0,
            out normalization);

    internal static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        out PdfImageColorSpaceNormalization normalization) =>
        TryResolve(
            colorSpaceObj,
            colorSpaceName,
            objects,
            maxDecodedStreamBytes,
            renderingIntent,
            outputIntentColorTransform,
            colorFunctionEvaluationBudget: null,
            out normalization);

    internal static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        out PdfImageColorSpaceNormalization normalization) {
        return TryResolve(colorSpaceObj, colorSpaceName, objects, maxDecodedStreamBytes, renderingIntent,
            outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext: null, out normalization);
    }

    internal static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        out PdfImageColorSpaceNormalization normalization) {
        if (!TryResolve(
                colorSpaceObj,
                colorSpaceName,
                objects,
                maxDecodedStreamBytes,
                renderingIntent,
                colorFunctionEvaluationBudget,
                functionResolutionContext,
                depth: 0,
                out normalization)) return false;
        if (outputIntentColorTransform != null) {
            normalization = normalization.WithOutputIntent(outputIntentColorTransform, renderingIntent);
        }
        return true;
    }

    private static bool TryResolve(
        PdfObject? colorSpaceObj,
        string colorSpaceName,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        int depth,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (depth > MaxColorSpaceNesting || maxDecodedStreamBytes <= 0) return false;

        PdfObject? resolvedColorSpace = ResolveObject(colorSpaceObj, objects);
        if (resolvedColorSpace is PdfName directName) colorSpaceName = directName.Name;
        if (TryCreateFromNamedColorSpace(colorSpaceName, out normalization)) return true;

        if (resolvedColorSpace is not PdfArray { Items.Count: > 0 } colorSpaceArray ||
            ResolveObject(colorSpaceArray.Items[0], objects) is not PdfName colorSpaceKind) return false;

        if (TryCreateFromNamedColorSpace(colorSpaceKind.Name, out normalization)) return true;
        switch (colorSpaceKind.Name) {
            case "CalRGB":
                return TryCreateCalRgb(colorSpaceArray, objects, out normalization);
            case "CalGray":
                return TryCreateCalGray(colorSpaceArray, objects, out normalization);
            case "Lab":
                return TryCreateLab(colorSpaceArray, objects, out normalization);
            case "ICCBased":
            case "ICC":
                return TryCreateIcc(
                    colorSpaceArray,
                    objects,
                    maxDecodedStreamBytes,
                    renderingIntent,
                    colorFunctionEvaluationBudget,
                    functionResolutionContext,
                    depth,
                    out normalization);
            case "Indexed":
            case "I":
                return TryCreateIndexed(colorSpaceArray, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth, out normalization);
            case "Separation":
                if (colorSpaceArray.Items.Count < 2 ||
                    ResolveObject(colorSpaceArray.Items[1], objects) is not PdfName colorant) return false;
                if (string.Equals(colorant.Name, "None", StringComparison.Ordinal)) {
                    if (!TryCreateSpecial(colorSpaceArray, PdfPageColorSpaceKind.Separation, 1, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth, out _)) return false;
                    normalization = new PdfImageColorSpaceNormalization(
                        PdfPageColorSpace.SeparationNone(),
                        2,
                        sourceColorCount: 1,
                        renderingIntent: renderingIntent);
                    return true;
                }
                return TryCreateSpecial(colorSpaceArray, PdfPageColorSpaceKind.Separation, 1, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth, out normalization);
            case "DeviceN":
            case "NChannel":
                if (colorSpaceArray.Items.Count < 2 ||
                    ResolveObject(colorSpaceArray.Items[1], objects) is not PdfArray names ||
                    names.Items.Count < 1 || names.Items.Count > 32 ||
                    names.Items.Any(item => ResolveObject(item, objects) is not PdfName)) return false;
                return TryCreateSpecial(colorSpaceArray, PdfPageColorSpaceKind.DeviceN, names.Items.Count, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth, out normalization);
            default:
                return false;
        }
    }

    // Validate the declaration without decoding an ICC stream ahead of its
    // normal image budget, retention context and cancellation checks.
    internal static bool IsValidDeviceDefault(PdfArray array, string key, Dictionary<int, PdfIndirectObject> objects) {
        if (ResolveObject(array.Items[0], objects) is not PdfName family) return false;
        if (family.Name == "CalGray") return key == "DefaultGray" && TryCreateCalGray(array, objects, out _);
        if (family.Name == "CalRGB") return key == "DefaultRGB" && TryCreateCalRgb(array, objects, out _);
        if (family.Name != "ICCBased" || ResolveObject(array.Items[1], objects) is not PdfStream profile) return false;
        int expected = key == "DefaultGray" ? 1 : key == "DefaultRGB" ? 3 : 4;
        if (TryReadIccComponentCount(profile, objects) != expected) return false;
        _ = TryReadIccRanges(profile.Dictionary, expected, objects, out bool valid);
        return valid;
    }

    private static bool TryCreateIcc(
        PdfArray colorSpaceArray,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        int depth,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (colorSpaceArray.Items.Count < 2 ||
            ResolveObject(colorSpaceArray.Items[1], objects) is not PdfStream profileStream ||
            TryReadIccComponentCount(profileStream, objects) is not int componentCount) return false;

        double[]? ranges = TryReadIccRanges(profileStream.Dictionary, componentCount, objects, out bool rangeIsValid);
        if (!rangeIsValid) return false;
        if (PdfIccProfileCache.TryRead(
                profileStream,
                objects,
                maxDecodedStreamBytes,
                functionResolutionContext?.IccProfileRetentionBudget,
                out OfficeIccColorProfile? profile,
                functionResolutionContext?.CancellationToken ?? default) &&
            profile != null && profile.ComponentCount == componentCount) {
            PdfPageColorSpace output = PdfPageColorSpace.IccBased(profile, ranges);
            normalization = new PdfImageColorSpaceNormalization(output, 2, profile, ranges, renderingIntent: renderingIntent);
            return true;
        }

        if (profileStream.Dictionary.Items.TryGetValue("Alternate", out PdfObject? alternateObject)) {
            PdfObject? resolvedAlternate = ResolveObject(alternateObject, objects);
            if (resolvedAlternate == null) return false;
            if (resolvedAlternate is not PdfNull) {
                string alternateName = resolvedAlternate is PdfName name ? name.Name : string.Empty;
                if (!TryResolve(resolvedAlternate, alternateName, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth + 1, out PdfImageColorSpaceNormalization alternate) ||
                    alternate.SourceColorCount != componentCount) return false;
                normalization = new PdfImageColorSpaceNormalization(
                    alternate._colorSpace,
                    alternate.PngColorType,
                    componentRanges: ranges,
                    alternateNormalization: alternate,
                    sourceColorCount: componentCount,
                    usesIccApproximation: true,
                    evaluationCost: alternate._evaluationCost,
                    maximumEvaluationWork: alternate._maximumEvaluationWork);
                return true;
            }
        }

        PdfPageColorSpace fallback = componentCount switch {
            1 => PdfPageColorSpaceKind.DeviceGray,
            3 => PdfPageColorSpaceKind.DeviceRgb,
            4 => PdfPageColorSpaceKind.DeviceCmyk,
            _ => PdfPageColorSpaceKind.Pattern
        };
        if (fallback.Kind == PdfPageColorSpaceKind.Pattern) return false;
        normalization = new PdfImageColorSpaceNormalization(
            fallback,
            componentCount == 1 ? 0 : 2,
            componentRanges: ranges,
            usesIccApproximation: true);
        return true;
    }

    private static bool TryCreateFromNamedColorSpace(string colorSpaceName, out PdfImageColorSpaceNormalization normalization) {
        switch (colorSpaceName) {
            case "DeviceGray":
            case "G":
                normalization = new PdfImageColorSpaceNormalization(PdfPageColorSpaceKind.DeviceGray, 0);
                return true;
            case "DeviceRGB":
            case "RGB":
                normalization = new PdfImageColorSpaceNormalization(PdfPageColorSpaceKind.DeviceRgb, 2);
                return true;
            case "DeviceCMYK":
            case "CMYK":
                normalization = new PdfImageColorSpaceNormalization(PdfPageColorSpaceKind.DeviceCmyk, 2);
                return true;
            default:
                normalization = null!;
                return false;
        }
    }

    private static bool TryCreateCalRgb(
        PdfArray colorSpaceArray,
        Dictionary<int, PdfIndirectObject> objects,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (colorSpaceArray.Items.Count < 2 ||
            ResolveObject(colorSpaceArray.Items[1], objects) is not PdfDictionary calibration ||
            !PdfCalibratedColorSpaceSemantics.HasSupportedBlackPoint(calibration, objects) ||
            !TryReadNumberArray(calibration, "WhitePoint", 3, objects, out double[] whitePoint) ||
            !PdfCalibratedColorSpaceSemantics.IsValidWhitePoint(whitePoint)) return false;

        if (!TryResolveOptionalEntry(calibration, "Gamma", objects, out PdfObject? gammaObject, out bool hasGamma)) return false;
        double[]? gamma = null;
        if (hasGamma && (!TryReadNumberArray(gammaObject, 3, objects, out gamma) || gamma.Any(value => value <= 0D))) return false;
        if (!TryResolveOptionalEntry(calibration, "Matrix", objects, out PdfObject? matrixObject, out bool hasMatrix)) return false;
        double[]? matrix = null;
        if (hasMatrix && !TryReadNumberArray(matrixObject, 9, objects, out matrix)) return false;

        normalization = new PdfImageColorSpaceNormalization(
            PdfPageColorSpace.CalRgb(whitePoint[0], whitePoint[1], whitePoint[2], gamma, matrix),
            2);
        return true;
    }

    private static bool TryCreateIndexed(
        PdfArray colorSpaceArray,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        int depth,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (colorSpaceArray.Items.Count < 4 ||
            !TryReadInteger(colorSpaceArray.Items[2], objects, out int highValue) ||
            highValue < 0 || highValue > 255) return false;
        PdfObject? baseObject = colorSpaceArray.Items[1];
        string baseName = ResolveObject(baseObject, objects) is PdfName name ? name.Name : string.Empty;
        if (!TryResolve(baseObject, baseName, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth + 1, out PdfImageColorSpaceNormalization baseColorSpace) ||
            baseColorSpace.Kind is PdfPageColorSpaceKind.Indexed or PdfPageColorSpaceKind.Pattern) return false;
        int paletteCount = highValue + 1;
        if (!baseColorSpace.TryConsumeEvaluationWork(paletteCount, colorFunctionEvaluationBudget)) return false;
        int lookupLength = checked(paletteCount * baseColorSpace.SourceColorCount);
        if (!PdfIndexedImageNormalizer.TryReadIndexedLookupBytes(
                colorSpaceArray.Items[3],
                objects,
                Math.Min(lookupLength, maxDecodedStreamBytes),
                out byte[] lookup,
                maxDecodedStreamBytes) || lookup.Length < lookupLength) return false;
        var palette = new OfficeColor[paletteCount];
        IReadOnlyList<double>[]? lookupComponents =
            baseColorSpace._colorSpace.IsNativeDeviceRgb || baseColorSpace._colorSpace.IsNativeDeviceCmyk
                ? new IReadOnlyList<double>[paletteCount]
                : null;
        var components = new double[baseColorSpace.SourceColorCount];
        PdfImageColorConversionBuffer conversionBuffer = baseColorSpace.CreateConversionBuffer();
        for (int entry = 0; entry < paletteCount; entry++) {
            for (int component = 0; component < components.Length; component++) {
                components[component] = baseColorSpace.MapLookupByteToComponent(
                    component,
                    lookup[entry * components.Length + component]);
            }
            if (lookupComponents != null) lookupComponents[entry] = components.ToArray();
            if (!baseColorSpace.TryConvertComponents(components, conversionBuffer, out palette[entry])) return false;
        }
        normalization = new PdfImageColorSpaceNormalization(
            lookupComponents == null
                ? PdfPageColorSpace.Indexed(palette, baseColorSpace.UsesIccApproximation)
                : PdfPageColorSpace.Indexed(baseColorSpace._colorSpace, lookupComponents),
            2,
            componentRanges: new[] { 0D, (double)highValue });
        return true;
    }

    private static bool TryCreateSpecial(
        PdfArray colorSpaceArray,
        PdfPageColorSpaceKind kind,
        int componentCount,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        int depth,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (colorSpaceArray.Items.Count < 4) return false;
        PdfObject? alternateObject = colorSpaceArray.Items[2];
        string alternateName = ResolveObject(alternateObject, objects) is PdfName name ? name.Name : string.Empty;
        if (!TryResolve(alternateObject, alternateName, objects, maxDecodedStreamBytes, renderingIntent, colorFunctionEvaluationBudget, functionResolutionContext, depth + 1, out PdfImageColorSpaceNormalization alternate) ||
            !PdfColorSpaceFunctionResolver.TryCreateTintTransform(
                colorSpaceArray.Items[3],
                componentCount,
                alternate.SourceColorCount,
                objects,
                maxDecodedStreamBytes,
                functionResolutionContext,
                out PdfColorSpaceTintTransform transform,
                out int evaluationCost)) return false;
        int aggregateEvaluationCost = checked(evaluationCost + alternate._evaluationCost);
        normalization = new PdfImageColorSpaceNormalization(
            kind,
            2,
            alternateNormalization: alternate,
            tintTransform: transform,
            sourceColorCount: componentCount,
            usesIccApproximation: alternate.UsesIccApproximation,
            evaluationCost: aggregateEvaluationCost,
            maximumEvaluationWork: Math.Max(1L, maxDecodedStreamBytes / sizeof(double)));
        return true;
    }

    private static bool TryCreateCalGray(
        PdfArray colorSpaceArray,
        Dictionary<int, PdfIndirectObject> objects,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (colorSpaceArray.Items.Count < 2 ||
            ResolveObject(colorSpaceArray.Items[1], objects) is not PdfDictionary calibration ||
            !PdfCalibratedColorSpaceSemantics.HasSupportedBlackPoint(calibration, objects) ||
            !TryReadNumberArray(calibration, "WhitePoint", 3, objects, out double[] whitePoint) ||
            !PdfCalibratedColorSpaceSemantics.IsValidWhitePoint(whitePoint)) return false;
        if (!TryResolveOptionalEntry(calibration, "Gamma", objects, out PdfObject? gammaObject, out bool hasGamma)) return false;
        double gamma = 1D;
        if (hasGamma) {
            if (gammaObject is not PdfNumber gammaNumber ||
                double.IsNaN(gammaNumber.Value) || double.IsInfinity(gammaNumber.Value) || gammaNumber.Value <= 0D) return false;
            gamma = gammaNumber.Value;
        }
        normalization = new PdfImageColorSpaceNormalization(
            PdfPageColorSpace.CalGray(whitePoint[0], whitePoint[1], whitePoint[2], gamma),
            0);
        return true;
    }

    private static bool TryCreateLab(
        PdfArray colorSpaceArray,
        Dictionary<int, PdfIndirectObject> objects,
        out PdfImageColorSpaceNormalization normalization) {
        normalization = null!;
        if (colorSpaceArray.Items.Count < 2 ||
            ResolveObject(colorSpaceArray.Items[1], objects) is not PdfDictionary calibration ||
            !PdfCalibratedColorSpaceSemantics.HasSupportedBlackPoint(calibration, objects) ||
            !TryReadNumberArray(calibration, "WhitePoint", 3, objects, out double[] whitePoint) ||
            !PdfCalibratedColorSpaceSemantics.IsValidWhitePoint(whitePoint)) return false;
        if (!TryResolveOptionalEntry(calibration, "Range", objects, out PdfObject? rangeObject, out bool hasRange)) return false;
        double[] abRange = { -100D, 100D, -100D, 100D };
        if (hasRange &&
            (!TryReadNumberArray(rangeObject, 4, objects, out abRange) ||
             !PdfCalibratedColorSpaceSemantics.IsSupportedLabRange(abRange))) return false;
        double[] componentRanges = { 0D, 100D, abRange[0], abRange[1], abRange[2], abRange[3] };
        normalization = new PdfImageColorSpaceNormalization(
            PdfPageColorSpace.Lab(whitePoint[0], whitePoint[1], whitePoint[2], abRange),
            2,
            componentRanges: componentRanges);
        return true;
    }

    private static bool TryReadNumberArray(
        PdfDictionary dictionary,
        string key,
        int count,
        Dictionary<int, PdfIndirectObject> objects,
        out double[] values) {
        values = Array.Empty<double>();
        if (!dictionary.Items.TryGetValue(key, out PdfObject? value) ||
            ResolveObject(value, objects) is not PdfArray array || array.Items.Count != count) return false;
        values = new double[count];
        for (int index = 0; index < count; index++) {
            if (ResolveObject(array.Items[index], objects) is not PdfNumber number ||
                double.IsNaN(number.Value) || double.IsInfinity(number.Value)) return false;
            values[index] = number.Value;
        }
        return true;
    }

    private static bool TryReadNumberArray(
        PdfObject? value,
        int count,
        Dictionary<int, PdfIndirectObject> objects,
        out double[] values) {
        values = Array.Empty<double>();
        if (ResolveObject(value, objects) is not PdfArray array || array.Items.Count != count) return false;
        values = new double[count];
        for (int index = 0; index < count; index++) {
            if (ResolveObject(array.Items[index], objects) is not PdfNumber number ||
                double.IsNaN(number.Value) || double.IsInfinity(number.Value)) return false;
            values[index] = number.Value;
        }
        return true;
    }

    private static bool TryResolveOptionalEntry(
        PdfDictionary dictionary,
        string key,
        Dictionary<int, PdfIndirectObject> objects,
        out PdfObject? value,
        out bool hasValue) {
        value = null;
        hasValue = false;
        if (!dictionary.Items.TryGetValue(key, out PdfObject? declaration)) return true;
        value = ResolveObject(declaration, objects);
        if (value == null) return false;
        hasValue = value is not PdfNull;
        return true;
    }

    private static bool TryReadInteger(
        PdfObject? value,
        Dictionary<int, PdfIndirectObject> objects,
        out int number) {
        number = 0;
        if (ResolveObject(value, objects) is not PdfNumber pdfNumber ||
            double.IsNaN(pdfNumber.Value) || double.IsInfinity(pdfNumber.Value) ||
            Math.Truncate(pdfNumber.Value) != pdfNumber.Value ||
            pdfNumber.Value < int.MinValue || pdfNumber.Value > int.MaxValue) return false;
        number = (int)pdfNumber.Value;
        return true;
    }

    private static int? TryReadIccComponentCount(PdfStream profileStream, Dictionary<int, PdfIndirectObject> objects) {
        if (!profileStream.Dictionary.Items.TryGetValue("N", out PdfObject? countObject) ||
            ResolveObject(countObject, objects) is not PdfNumber countNumber ||
            countNumber.Value < 0 || countNumber.Value > int.MaxValue ||
            Math.Truncate(countNumber.Value) != countNumber.Value) return null;
        return (int)countNumber.Value;
    }

    private static double[]? TryReadIccRanges(
        PdfDictionary dictionary,
        int componentCount,
        Dictionary<int, PdfIndirectObject> objects,
        out bool isValid) {
        isValid = true;
        if (!dictionary.Items.TryGetValue("Range", out PdfObject? rangeObject)) return null;
        PdfObject? resolvedRange = ResolveObject(rangeObject, objects);
        if (resolvedRange == null) {
            isValid = false;
            return null;
        }
        if (resolvedRange is PdfNull) return null;
        if (resolvedRange is not PdfArray range || range.Items.Count != componentCount * 2) {
            isValid = false;
            return null;
        }
        var values = new double[range.Items.Count];
        for (int index = 0; index < values.Length; index += 2) {
            if (ResolveObject(range.Items[index], objects) is not PdfNumber minimum ||
                ResolveObject(range.Items[index + 1], objects) is not PdfNumber maximum ||
                double.IsNaN(minimum.Value) || double.IsInfinity(minimum.Value) ||
                double.IsNaN(maximum.Value) || double.IsInfinity(maximum.Value) ||
                minimum.Value > maximum.Value) {
                isValid = false;
                return null;
            }
            values[index] = minimum.Value;
            values[index + 1] = maximum.Value;
        }
        return values;
    }

    private static PdfObject? ResolveObject(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        var visited = new HashSet<(int ObjectNumber, int Generation)>();
        PdfObject? resolved = obj;
        while (resolved is PdfReference reference) {
            if (!visited.Add((reference.ObjectNumber, reference.Generation)) ||
                !PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject indirect)) return null;
            resolved = indirect.Value;
        }
        return resolved;
    }

    private double MapUnitToComponentRange(int component, double value) {
        double minimum = _componentRanges[component * 2];
        double maximum = _componentRanges[component * 2 + 1];
        return minimum + value * (maximum - minimum);
    }

    private static double[] CreateUnitRanges(int componentCount) {
        var ranges = new double[componentCount * 2];
        for (int component = 0; component < componentCount; component++) ranges[component * 2 + 1] = 1D;
        return ranges;
    }

    private static byte ToByte(double value) =>
        (byte)Math.Round((value < 0D ? 0D : value > 1D ? 1D : value) * 255D);

}
