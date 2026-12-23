using System.Globalization;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private const int TintSamples = 256;
    private readonly List<(PdfArray Space, string Location)> _paintedSeparations = new();
    private readonly List<(PdfArray Space, string Location)> _paintedDeviceN = new();
    private readonly HashSet<PdfObject> _notedColorants = new(ReferenceComparer.Instance);

    private void NoteColorants(PdfArray space, string family, string location) {
        if (_painted && _notedColorants.Add(space)) (family == "Separation" ? _paintedSeparations : _paintedDeviceN).Add((space, location));
    }

    /// <summary>
    /// PDF/A requires one definition of each spot colour in the file, and a Colorants entry for each spot colour a DeviceN space
    /// mixes. Those entries describe the single inks and are not used to draw the mixed colour on screen.
    /// </summary>
    private void ProcessColorants() {
        var definitions = new Dictionary<string, PdfArray>(StringComparer.Ordinal);
        foreach ((PdfArray space, string location) in _paintedSeparations) UnifySeparation(space, location, definitions);
        foreach ((PdfArray space, string location) in _paintedDeviceN) CompleteDeviceN(space, location, definitions);
    }

    private void UnifySeparation(PdfArray space, string location, Dictionary<string, PdfArray> definitions) {
        if (space.Items.Count < 4 || NameOf(Resolve(space.Items[1])) is not string name) return;
        if (!definitions.TryGetValue(name, out PdfArray? definition)) {
            definitions.Add(name, space);
            return;
        }
        bool sameAlternate = SameValue(definition.Items[2], space.Items[2]);
        if (sameAlternate && SameValue(definition.Items[3], space.Items[3])) return;
        if (sameAlternate && HasSameTints(definition, space)) {
            if (Change(PdfAConversionChangeKind.GraphicsStateUpdated, location,
                    "Shared one definition of the spot colour " + name + ", which was written in two ways that give the same colours; PDF/A requires one.", space)) {
                space.Items[2] = definition.Items[2];
                space.Items[3] = definition.Items[3];
            }
            return;
        }
        AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
            "The spot colour " + name + " has another definition elsewhere in the PDF, and PDF/A requires a single one.", space);
    }

    private bool HasSameTints(PdfArray first, PdfArray second) {
        // Samples only prove equality for functions without detail between them.
        if (!IsSmoothTint(first.Items[3]) || !IsSmoothTint(second.Items[3])) return false;
        int outputs = GetComponentCount(first.Items[2]);
        if (!TryReadTint(first.Items[3], 1, outputs, out PdfColorSpaceTintTransform firstTint) ||
            !TryReadTint(second.Items[3], 1, outputs, out PdfColorSpaceTintTransform secondTint)) return false;
        var tint = new double[1];
        var firstColor = new double[outputs];
        var secondColor = new double[outputs];
        const int steps = TintSamples * 4;
        for (int step = 0; step <= steps; step++) {
            tint[0] = step / (double)steps;
            if (!firstTint(tint, firstColor) || !secondTint(tint, secondColor)) return false;
            for (int component = 0; component < outputs; component++) {
                if (Math.Abs(firstColor[component] - secondColor[component]) > 1e-5) return false;
            }
        }
        return true;
    }

    private bool IsSmoothTint(PdfObject function) {
        PdfObject? resolved = Resolve(function);
        PdfDictionary? dictionary = resolved is PdfStream stream ? stream.Dictionary : resolved as PdfDictionary;
        if (dictionary is null) return false;
        return ReadNumber(dictionary, "FunctionType") switch {
            0 => !dictionary.Items.ContainsKey("Encode") && Resolve(dictionary.Items.TryGetValue("Size", out PdfObject? sizes) ? sizes : null) is PdfArray { Items.Count: 1 } size &&
                Resolve(size.Items[0]) is PdfNumber { Value: <= TintSamples },
            2 => ReadNumber(dictionary, "N") is >= 1D and <= 16D,
            _ => false
        };
    }

    private bool TryReadTint(PdfObject function, int inputs, int outputs, out PdfColorSpaceTintTransform tint) =>
        PdfColorSpaceFunctionResolver.TryCreateTintTransform(function, inputs, outputs, _objects, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out tint);

    private void CompleteDeviceN(PdfArray space, string location, Dictionary<string, PdfArray> definitions) {
        if (space.Items.Count < 4 || Resolve(space.Items[1]) is not PdfArray colorants) return;
        PdfDictionary? attributes = space.Items.Count > 4 ? ResolveDictionary(space.Items[4]) : null;
        PdfDictionary? listed = ResolveDictionary(attributes?.Items.TryGetValue("Colorants", out PdfObject? colorantsValue) == true ? colorantsValue : null);
        var process = new HashSet<string>(StringComparer.Ordinal) { "None", "Cyan", "Magenta", "Yellow", "Black" };
        if (ResolveDictionary(attributes?.Items.TryGetValue("Process", out PdfObject? processValue) == true ? processValue : null) is PdfDictionary processSpace &&
            Resolve(processSpace.Items.TryGetValue("Components", out PdfObject? components) ? components : null) is PdfArray componentNames) {
            foreach (PdfObject component in componentNames.Items) {
                if (NameOf(Resolve(component)) is string componentName) process.Add(componentName);
            }
        }
        for (int index = 0; index < colorants.Items.Count; index++) {
            if (NameOf(Resolve(colorants.Items[index])) is not string name || process.Contains(name) || listed?.Items.ContainsKey(name) == true) continue;
            if (!definitions.TryGetValue(name, out PdfArray? definition)) {
                PdfObject? tint = CreateColorantTint(space, index, colorants.Items.Count);
                if (tint is null) {
                    AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                        "The DeviceN colour space does not define its spot colour " + name + ", which PDF/A requires, and its tint function cannot be read to derive it.", space);
                    return;
                }
                definition = new PdfArray();
                definition.Items.Add(new PdfName("Separation"));
                definition.Items.Add(new PdfName(name));
                definition.Items.Add(space.Items[2]);
                definition.Items.Add(tint);
            }
            if (!Change(PdfAConversionChangeKind.GraphicsStateUpdated, location,
                    "Listed the spot colour " + name + " in the Colorants of the DeviceN colour space, as PDF/A requires; the colours it draws are unchanged.", space)) continue;
            definitions[name] = definition;
            if (attributes is null) {
                attributes = new PdfDictionary();
                if (space.Items.Count > 4) space.Items[4] = attributes;
                else space.Items.Add(attributes);
            }
            if (listed is null) {
                listed = new PdfDictionary();
                attributes.Items["Colorants"] = listed;
            }
            listed.Items[name] = ObjectNumberOf(definition) is int number && _objects.TryGetValue(number, out PdfIndirectObject? indirect)
                ? new PdfReference(number, indirect.Generation) : AddObject(definition);
        }
    }

    /// <summary>The colours one ink of a DeviceN space gives on its own, as a function of its tint.</summary>
    private PdfObject? CreateColorantTint(PdfArray space, int colorant, int colorantCount) {
        if (colorantCount == 1) return space.Items[3];
        int outputs = GetComponentCount(space.Items[2]);
        if (ResolveDictionary(space.Items[3]) is not PdfDictionary function ||
            Resolve(function.Items.TryGetValue("Range", out PdfObject? rangeValue) ? rangeValue : null) is not PdfArray range || range.Items.Count < outputs * 2 ||
            !TryReadTint(space.Items[3], colorantCount, outputs, out PdfColorSpaceTintTransform tint)) return null;
        var bounds = new double[outputs * 2];
        for (int index = 0; index < bounds.Length; index++) {
            if (Resolve(range.Items[index]) is not PdfNumber bound) return null;
            bounds[index] = bound.Value;
        }
        var inputs = new double[colorantCount];
        var color = new double[outputs];
        var samples = new byte[TintSamples * outputs * 2];
        for (int sample = 0; sample < TintSamples; sample++) {
            inputs[colorant] = sample / (double)(TintSamples - 1);
            if (!tint(inputs, color)) return null;
            for (int component = 0; component < outputs; component++) {
                double low = bounds[component * 2];
                double span = bounds[component * 2 + 1] - low;
                double relative = span > 0D ? Math.Max(0D, Math.Min(1D, (color[component] - low) / span)) : 0D;
                int value = (int)Math.Round(relative * ushort.MaxValue);
                int at = (sample * outputs + component) * 2;
                samples[at] = (byte)(value >> 8);
                samples[at + 1] = (byte)value;
            }
        }
        var dictionary = new PdfDictionary();
        dictionary.Items["FunctionType"] = new PdfNumber(0);
        dictionary.Items["Domain"] = NumberArray(0D, 1D);
        dictionary.Items["Range"] = NumberArray(bounds);
        dictionary.Items["Size"] = NumberArray(TintSamples);
        dictionary.Items["BitsPerSample"] = new PdfNumber(16);
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var stream = new PdfStream(dictionary, PdfFlateEncoder.Compress(samples, _cancellationToken));
        return _verifyOnly ? stream : AddObject(stream);
    }

    private static PdfArray NumberArray(params double[] values) {
        var array = new PdfArray(values.Length);
        foreach (double value in values) array.Items.Add(new PdfNumber(value));
        return array;
    }
}
