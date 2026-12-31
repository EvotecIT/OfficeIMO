namespace OfficeIMO.Pdf;

/// <summary>Reads image dictionaries and builds replacements for them. The objects of one document are shared by every image.</summary>
internal abstract class PdfImageRewriter {
    internal const string ActionKind = "RecompressImage";
    protected readonly Dictionary<int, PdfIndirectObject> _objects;
    protected readonly int _maximumDecodedBytes;
    protected readonly CancellationToken _cancellationToken;
    private readonly PdfPageExtractor.SerializationContext _serialization;

    protected PdfImageRewriter(PdfReadDocument source, Dictionary<int, PdfIndirectObject> objects, CancellationToken cancellationToken) {
        _objects = objects;
        _maximumDecodedBytes = source.ReadOptions.Limits.MaxDecodedStreamBytes;
        _cancellationToken = cancellationToken;
        _serialization = PdfOptimizer.CreateSerializationContext(objects);
    }

    /// <summary>Length in the file, with the image dictionary.</summary>
    protected long GetStoredLength(PdfStream stream) => PdfPageExtractor.CountSerializedObjectBytes(stream, _serialization, long.MaxValue);

    /// <summary>True for an image or mask with one bit per pixel, which is only ever stored losslessly.</summary>
    protected bool IsBilevel(int objectNumber, PdfDictionary dictionary, HashSet<int> stencils) {
        if (Resolve(dictionary, "ImageMask") is PdfBoolean { Value: true } || stencils.Contains(objectNumber)) return true;
        if (GetLastFilter(dictionary) is "DCTDecode" or "JPXDecode" || ReadInteger(dictionary, "BitsPerComponent") != 1) return false;
        PdfObject? colorSpace = Resolve(dictionary, "ColorSpace");
        return GetComponentCount(colorSpace) == 1 || IsIndexed(colorSpace);
    }

    /// <summary>Finds the images other images use as an explicit mask.</summary>
    protected HashSet<int> FindStencils() {
        var stencils = new HashSet<int>();
        foreach (PdfIndirectObject indirect in _objects.Values) {
            if (indirect.Value is PdfStream stream && stream.Dictionary.Items.TryGetValue("Mask", out PdfObject? value) && value is PdfReference reference &&
                PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject? mask) && mask.Value is PdfStream) stencils.Add(mask.ObjectNumber);
        }
        return stencils;
    }

    protected static PdfDictionary CloneDictionary(PdfDictionary source, int width, int height, PdfObject? colorSpace, int bitsPerComponent = 8) {
        var result = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in source.Items) {
            if (entry.Key is not ("Length" or "Filter" or "DecodeParms" or "DL" or "SMaskInData")) result.Items[entry.Key] = entry.Value;
        }
        result.Items["Width"] = new PdfNumber(width);
        result.Items["Height"] = new PdfNumber(height);
        result.Items["BitsPerComponent"] = new PdfNumber(bitsPerComponent);
        // Only a JPEG 2000 image may leave its colour space out.
        if (colorSpace is not null && !result.Items.ContainsKey("ColorSpace")) result.Items["ColorSpace"] = colorSpace;
        return result;
    }

    protected bool IsIndexed(PdfObject? colorSpace) => PdfIndexedImageNormalizer.IsIndexedColorSpace(colorSpace, _objects);

    /// <summary>Components of a space whose values can be averaged and stored as grey or RGB numbers; 0 for the others.</summary>
    protected int GetComponentCount(PdfObject? colorSpace) {
        string? name = colorSpace is PdfArray { Items.Count: > 0 } array ? (PdfObjectLookup.ResolveChain(_objects, array.Items[0]) as PdfName)?.Name
            : (colorSpace as PdfName)?.Name;
        switch (name) {
            case "DeviceGray" or "CalGray" or "Separation": return 1;
            case "DeviceRGB" or "CalRGB": return 3;
            case "DeviceCMYK": return 4;
            case "ICCBased":
                return PdfObjectLookup.ResolveChain(_objects, ((PdfArray)colorSpace!).Items.ElementAtOrDefault(1)) is PdfStream profile &&
                    ReadInteger(profile.Dictionary, "N") is 1 or 3 or 4 ? ReadInteger(profile.Dictionary, "N") : 0;
            default: return 0;
        }
    }

    protected string? GetLastFilter(PdfDictionary dictionary) => Resolve(dictionary, "Filter") switch {
        PdfName name => name.Name,
        PdfArray { Items.Count: > 0 } filters => (PdfObjectLookup.ResolveChain(_objects, filters.Items[filters.Items.Count - 1]) as PdfName)?.Name,
        _ => null
    };

    protected int ReadInteger(PdfDictionary dictionary, string key) =>
        Resolve(dictionary, key) is PdfNumber { Value: > 0D and <= int.MaxValue } number ? (int)number.Value : 0;

    protected string? ReadName(PdfDictionary dictionary, string key) => (Resolve(dictionary, key) as PdfName)?.Name;

    protected PdfObject? Resolve(PdfDictionary dictionary, string key) =>
        dictionary.Items.TryGetValue(key, out PdfObject? value) ? PdfObjectLookup.ResolveChain(_objects, value) : null;
}
