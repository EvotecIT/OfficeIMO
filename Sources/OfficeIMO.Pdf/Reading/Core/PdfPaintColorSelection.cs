using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Retains authored color components so the current graphics-state rendering intent can be
/// applied when the color is painted, including when <c>ri</c> or ExtGState <c>RI</c> changes
/// after <c>sc</c>/<c>scn</c>.
/// </summary>
internal sealed class PdfPaintColorSelection {
    private readonly double[] _components;
    private readonly PdfOutputIntentColorTransform? _outputIntentColorTransform;

    private PdfPaintColorSelection(
        PdfPageColorSpace colorSpace,
        double[] components,
        PdfOutputIntentColorTransform? outputIntentColorTransform) {
        ColorSpace = colorSpace;
        _components = components;
        _outputIntentColorTransform = outputIntentColorTransform;
    }

    internal PdfPageColorSpace ColorSpace { get; }

    internal static bool TryCreate(
        IReadOnlyList<object> operands,
        PdfPageColorSpace colorSpace,
        OfficeIccRenderingIntent renderingIntent,
        out PdfPaintColorSelection? selection,
        out OfficeColor color,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null) {
        selection = null;
        color = OfficeColor.Black;
        int componentCount = colorSpace.ComponentCount;
        int endIndex = operands.Count;
        while (endIndex > 0 && operands[endIndex - 1] is not double) endIndex--;
        if (componentCount < 1 || endIndex < componentCount) return false;

        int startIndex = endIndex - componentCount;
        var components = new double[componentCount];
        for (int index = 0; index < componentCount; index++) {
            components[index] = operands[startIndex + index] is double value ? value : 0D;
        }

        selection = new PdfPaintColorSelection(colorSpace, components, outputIntentColorTransform);
        return selection.TryConvert(renderingIntent, out color);
    }

    /// <summary>
    /// Reads the trailing numeric components from typed operands without boxing them. A plain device color equal to
    /// <paramref name="current"/> keeps that selection instead of allocating an identical one.
    /// </summary>
    internal static bool TryCreate(
        PdfContentOperands operands,
        PdfPageColorSpace colorSpace,
        OfficeIccRenderingIntent renderingIntent,
        PdfPaintColorSelection? current,
        out PdfPaintColorSelection? selection,
        out OfficeColor color,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null) {
        selection = null;
        color = OfficeColor.Black;
        int componentCount = colorSpace.ComponentCount;
        int endIndex = operands.Count;
        while (endIndex > 0 && !operands.TryGetNumber(endIndex - 1, out _)) endIndex--;
        if (componentCount < 1 || endIndex < componentCount) return false;

        int startIndex = endIndex - componentCount;
        if (current != null && current.CanReuse(operands, startIndex, colorSpace, outputIntentColorTransform)) {
            selection = current;
            return current.TryConvert(renderingIntent, out color);
        }

        selection = Create(operands, startIndex, colorSpace, outputIntentColorTransform);
        return selection.TryConvert(renderingIntent, out color);
    }

    /// <summary>
    /// Reads the trailing numeric components like the other typed overload, reusing any recent plain device
    /// colour with the same components from <paramref name="cache"/>.
    /// </summary>
    internal static bool TryCreate(
        PdfContentOperands operands,
        PdfPageColorSpace colorSpace,
        OfficeIccRenderingIntent renderingIntent,
        PdfPaintColorSelectionCache cache,
        out PdfPaintColorSelection? selection,
        out OfficeColor color,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null) {
        selection = null;
        color = OfficeColor.Black;
        int componentCount = colorSpace.ComponentCount;
        int endIndex = operands.Count;
        while (endIndex > 0 && !operands.TryGetNumber(endIndex - 1, out _)) endIndex--;
        if (componentCount < 1 || endIndex < componentCount) return false;

        int startIndex = endIndex - componentCount;
        selection = cache.Find(operands, startIndex, colorSpace, outputIntentColorTransform);
        if (selection == null) {
            selection = Create(operands, startIndex, colorSpace, outputIntentColorTransform);
            if (colorSpace.IsPlainDeviceColorSpace) cache.Add(selection);
        }
        return selection.TryConvert(renderingIntent, out color);
    }

    private static PdfPaintColorSelection Create(PdfContentOperands operands, int startIndex, PdfPageColorSpace colorSpace,
        PdfOutputIntentColorTransform? outputIntentColorTransform) {
        var components = new double[colorSpace.ComponentCount];
        for (int index = 0; index < components.Length; index++) {
            components[index] = operands.NumberOrZero(startIndex + index);
        }
        return new PdfPaintColorSelection(colorSpace, components, outputIntentColorTransform);
    }

    /// <summary>A plain device colour equal to the operands is the same paint, so it can stand in for a new selection.</summary>
    internal bool CanReuse(PdfContentOperands operands, int startIndex, PdfPageColorSpace colorSpace,
        PdfOutputIntentColorTransform? outputIntentColorTransform) =>
        colorSpace.IsPlainDeviceColorSpace && ColorSpace.IsPlainDeviceColorSpace &&
        ColorSpace.Kind == colorSpace.Kind &&
        ReferenceEquals(_outputIntentColorTransform, outputIntentColorTransform) &&
        HasComponents(operands, startIndex);

    private bool HasComponents(PdfContentOperands operands, int startIndex) {
        for (int index = 0; index < _components.Length; index++) {
            if (BitConverter.DoubleToInt64Bits(_components[index]) !=
                BitConverter.DoubleToInt64Bits(operands.NumberOrZero(startIndex + index))) return false;
        }
        return true;
    }

    /// <summary>Selects the color a color space starts with when <c>cs</c> or <c>CS</c> chooses it (ISO 32000-1, 8.6.8).</summary>
    internal static bool TryCreateInitial(
        PdfPageColorSpace colorSpace,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        out PdfPaintColorSelection? selection,
        out OfficeColor color) {
        selection = null;
        color = OfficeColor.Black;
        if (colorSpace.Kind == PdfPageColorSpaceKind.Pattern || colorSpace.SuppressesPaint) return false;
        var components = new object[colorSpace.ComponentCount];
        for (int index = 0; index < components.Length; index++) {
            components[index] = colorSpace.Kind is PdfPageColorSpaceKind.Separation or PdfPageColorSpaceKind.DeviceN ||
                colorSpace.Kind == PdfPageColorSpaceKind.DeviceCmyk && index == 3 ? 1D : 0D;
        }
        return TryCreate(components, colorSpace, renderingIntent, out selection, out color, outputIntentColorTransform);
    }

    internal static bool TryCreateDefaultBlack(
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform outputIntentColorTransform,
        out PdfPaintColorSelection? selection,
        out OfficeColor color) =>
        TryCreate(
            new object[] { 0D },
            PdfPageColorSpaceKind.DeviceGray,
            renderingIntent,
            out selection,
            out color,
            outputIntentColorTransform);

    internal bool TryConvert(OfficeIccRenderingIntent renderingIntent, out OfficeColor color) {
        if (_outputIntentColorTransform != null &&
            _outputIntentColorTransform.TryApplyDirect(ColorSpace, _components, renderingIntent, out color)) return true;
        if (!ColorSpace.TryConvertColor(_components, renderingIntent, out color)) return false;
        if (_outputIntentColorTransform != null) {
            color = _outputIntentColorTransform.Apply(color, renderingIntent);
        }
        return true;
    }
}

/// <summary>The last few plain device colours one content parser selected, so alternating paints are not rebuilt.</summary>
internal sealed class PdfPaintColorSelectionCache {
    private const int Capacity = 8;
    private readonly PdfPaintColorSelection?[] _recent = new PdfPaintColorSelection?[Capacity];
    private int _next;

    internal PdfPaintColorSelection? Find(PdfContentOperands operands, int startIndex, PdfPageColorSpace colorSpace,
        PdfOutputIntentColorTransform? outputIntentColorTransform) {
        if (!colorSpace.IsPlainDeviceColorSpace) return null;
        for (int index = 0; index < Capacity; index++) {
            PdfPaintColorSelection? candidate = _recent[index];
            if (candidate == null) break;
            if (candidate.CanReuse(operands, startIndex, colorSpace, outputIntentColorTransform)) return candidate;
        }
        return null;
    }

    internal void Add(PdfPaintColorSelection selection) {
        _recent[_next] = selection;
        _next = (_next + 1) % Capacity;
    }

    internal void Clear() {
        Array.Clear(_recent, 0, Capacity);
        _next = 0;
    }
}
