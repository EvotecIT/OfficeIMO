using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfImageRecompressor {
    /// <summary>
    /// Returns the largest printed size of every image drawn by page content, in inches. An image that is also used where its size is not
    /// measured is left out, so it keeps its pixels.
    /// </summary>
    private Dictionary<int, (double Width, double Height)> MeasurePlacements(PdfReadDocument source, Dictionary<int, int> replacedImages) {
        var sizes = new Dictionary<int, (double Width, double Height)>();
        for (int page = 0; page < source.Pages.Count; page++) {
            _cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<PdfImagePlacement> placements;
            try {
                placements = source.Pages[page].GetImagePlacements(page + 1, includeHiddenOptionalContent: true, cancellationToken: _cancellationToken);
            } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or OfficeLimitExceededException) {
                // A page whose content cannot be read may draw any image at any size.
                return new Dictionary<int, (double Width, double Height)>();
            }
            foreach (PdfImagePlacement placement in placements) {
                int objectNumber = placement.ObjectNumber;
                while (replacedImages.TryGetValue(objectNumber, out int keeper)) objectNumber = keeper;
                if (objectNumber == 0 || !_objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) || indirect.Value is not PdfStream image) continue;
                sizes.TryGetValue(objectNumber, out (double Width, double Height) largest);
                // An unmeasurable placement asks for every pixel.
                double width = placement.EffectiveDpiX is > 0D ? ReadInteger(image.Dictionary, "Width") / placement.EffectiveDpiX.Value : double.PositiveInfinity;
                double height = placement.EffectiveDpiY is > 0D ? ReadInteger(image.Dictionary, "Height") / placement.EffectiveDpiY.Value : double.PositiveInfinity;
                sizes[objectNumber] = (Math.Max(largest.Width, width), Math.Max(largest.Height, height));
            }
        }
        foreach (int objectNumber in FindUnmeasuredUses()) sizes.Remove(objectNumber);
        return sizes;
    }

    /// <summary>Finds images reachable from annotations, patterns, Type 3 fonts and soft-mask groups, which page content placements do not cover.</summary>
    private HashSet<int> FindUnmeasuredUses() {
        var pending = new Stack<PdfObject>();
        foreach (PdfIndirectObject indirect in _objects.Values) {
            _cancellationToken.ThrowIfCancellationRequested();
            var nested = new Stack<PdfObject>();
            nested.Push(indirect.Value);
            while (nested.Count > 0) {
                PdfObject value = nested.Pop();
                if (value is PdfArray array) {
                    foreach (PdfObject item in array.Items) nested.Push(item);
                } else if ((value as PdfStream)?.Dictionary is { } dictionary || (dictionary = (value as PdfDictionary)!) is not null) {
                    if (dictionary.Items.TryGetValue("AP", out PdfObject? appearance)) pending.Push(appearance);
                    if (dictionary.Items.ContainsKey("PatternType") || ReadName(dictionary, "Subtype") == "Type3") pending.Push(value);
                    if (ReadName(dictionary, "S") is "Luminosity" or "Alpha" && dictionary.Items.TryGetValue("G", out PdfObject? group)) pending.Push(group);
                    foreach (PdfObject item in dictionary.Items.Values) nested.Push(item);
                }
            }
        }

        var images = new HashSet<int>();
        var visited = new HashSet<int>();
        while (pending.Count > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            PdfObject value = pending.Pop();
            if (value is PdfReference reference) {
                if (!visited.Add(reference.ObjectNumber) || !PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject? indirect)) continue;
                value = indirect.Value;
                if (value is PdfStream image && ReadName(image.Dictionary, "Subtype") == "Image") images.Add(indirect.ObjectNumber);
            }
            if (value is PdfArray array) {
                foreach (PdfObject item in array.Items) pending.Push(item);
                continue;
            }
            PdfDictionary? dictionary = (value as PdfStream)?.Dictionary ?? value as PdfDictionary;
            if (dictionary is null || ReadName(dictionary, "Type") is "Page" or "Pages" or "Catalog") continue;
            foreach (PdfObject item in dictionary.Items.Values) pending.Push(item);
        }
        return images;
    }

    private void CollectImages(Dictionary<int, (double Width, double Height)> sizes) {
        var masks = new HashSet<int>();
        var stencils = new HashSet<int>();
        foreach (KeyValuePair<int, PdfIndirectObject> entry in _objects) {
            if (entry.Value.Value is not PdfStream stream) continue;
            foreach (string key in new[] { "SMask", "Mask" }) {
                if (!stream.Dictionary.Items.TryGetValue(key, out PdfObject? value) || value is not PdfReference reference ||
                    !PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject? mask) || mask.Value is not PdfStream) continue;
                (key == "SMask" ? masks : stencils).Add(mask.ObjectNumber);
                if (key == "Mask") continue;
                // A soft mask covers its image, so both have the same printed size even when their pixel counts differ.
                if (sizes.TryGetValue(entry.Key, out (double Width, double Height) size)) {
                    sizes.TryGetValue(mask.ObjectNumber, out (double Width, double Height) known);
                    sizes[mask.ObjectNumber] = (Math.Max(size.Width, known.Width), Math.Max(size.Height, known.Height));
                } else {
                    sizes[mask.ObjectNumber] = (double.PositiveInfinity, double.PositiveInfinity);
                }
            }
        }

        foreach (KeyValuePair<int, PdfIndirectObject> entry in _objects.OrderBy(static item => item.Key)) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (entry.Value.Value is not PdfStream stream || ReadName(stream.Dictionary, "Subtype") != "Image") continue;
            PdfDictionary dictionary = stream.Dictionary;
            bool isStencil = Resolve(dictionary, "ImageMask") is PdfBoolean { Value: true } || stencils.Contains(entry.Key);
            int width = ReadInteger(dictionary, "Width"), height = ReadInteger(dictionary, "Height");
            int bits = isStencil ? 1 : ReadInteger(dictionary, "BitsPerComponent");
            string? filter = GetLastFilter(dictionary);
            if (filter is "DCTDecode" or "JPXDecode") bits = 8;
            PdfObject? colorSpace = Resolve(dictionary, "ColorSpace");
            if (colorSpace is PdfNull) colorSpace = null;
            int components = GetComponentCount(colorSpace);

            if (width <= 0 || height <= 0) {
                Skip(entry.Key, stream, "InvalidImage", "Kept an image without valid dimensions.");
            } else if (isStencil || bits == 1 && (components == 1 || IsIndexed(colorSpace))) {
                if (filter is "CCITTFaxDecode" or "JBIG2Decode") Skip(entry.Key, stream, "AlreadyBilevelCompressed", "Kept a one-bit image that already uses a one-bit compression.");
                else _images.Add(new Image(entry.Key, stream, ImageKind.Bilevel, width, height, 1, colorSpace, 1, GetStoredLength(stream), inches: null));
            } else if (IsIndexed(colorSpace)) {
                Skip(entry.Key, stream, "Graphic", "Kept an image with a colour palette lossless, so its edges stay sharp.");
            } else if (Resolve(dictionary, "Mask") is PdfArray) {
                Skip(entry.Key, stream, "ColorKeyMask", "Kept an image whose transparent pixels are selected by exact colour.");
            } else if (HasMatte(dictionary) || Resolve(dictionary, "Matte") is PdfArray) {
                Skip(entry.Key, stream, "Matte", "Kept an image and mask whose pixels were blended together in advance.");
            } else if (Resolve(dictionary, "SMaskInData") is PdfNumber { Value: not 0D }) {
                Skip(entry.Key, stream, "EmbeddedMask", "Kept a JPEG 2000 image that carries its own transparency.");
            } else if (components == 0 && !(filter == "JPXDecode" && colorSpace is null)) {
                Skip(entry.Key, stream, "UnsupportedColorSpace", "Kept the image because its colour space cannot be recompressed.");
            } else {
                ImageKind kind = masks.Contains(entry.Key) ? ImageKind.SoftMask
                    : filter is "DCTDecode" or "JPXDecode" ? ImageKind.Jpeg
                    : ImageKind.Lossless;
                (double Width, double Height)? inches = sizes.TryGetValue(entry.Key, out (double Width, double Height) size) ? size : null;
                _images.Add(new Image(entry.Key, stream, kind, width, height, bits, colorSpace, components, GetStoredLength(stream), inches));
            }
        }
    }

    /// <summary>Picks the largest image of each kind and others spread evenly through the document.</summary>
    private List<Image> SelectSample() {
        var sample = new List<Image>();
        foreach (IGrouping<ImageKind, Image> kind in _images.GroupBy(static image => image.Kind)) {
            Image[] images = kind.ToArray();
            if (images.Length <= SampledImagesPerKind) {
                sample.AddRange(images);
                continue;
            }
            Image largest = images.OrderByDescending(static image => image.Length).First();
            sample.Add(largest);
            Image[] others = images.Where(image => !ReferenceEquals(image, largest)).ToArray();
            for (int index = 0; index < SampledImagesPerKind - 1; index++) sample.Add(others[index * others.Length / (SampledImagesPerKind - 1)]);
        }
        return sample;
    }

    private void Skip(int objectNumber, PdfStream stream, string reason, string description) =>
        _skipped.Add(new PdfOptimizationSkippedAction(ActionKind, objectNumber, stream.Data.LongLength, reason, description));

    private bool HasMatte(PdfDictionary dictionary) => Resolve(dictionary, "SMask") is PdfStream mask && Resolve(mask.Dictionary, "Matte") is PdfArray;

    private bool IsIndexed(PdfObject? colorSpace) => PdfIndexedImageNormalizer.IsIndexedColorSpace(colorSpace, _objects);

    /// <summary>Components of a space whose values can be averaged and stored as grey or RGB numbers; 0 for the others.</summary>
    private int GetComponentCount(PdfObject? colorSpace) {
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

    private string? GetLastFilter(PdfDictionary dictionary) => Resolve(dictionary, "Filter") switch {
        PdfName name => name.Name,
        PdfArray { Items.Count: > 0 } filters => (PdfObjectLookup.ResolveChain(_objects, filters.Items[filters.Items.Count - 1]) as PdfName)?.Name,
        _ => null
    };

    private int ReadInteger(PdfDictionary dictionary, string key) =>
        Resolve(dictionary, key) is PdfNumber { Value: > 0D and <= int.MaxValue } number ? (int)number.Value : 0;

    private string? ReadName(PdfDictionary dictionary, string key) => (Resolve(dictionary, key) as PdfName)?.Name;

    private PdfObject? Resolve(PdfDictionary dictionary, string key) =>
        dictionary.Items.TryGetValue(key, out PdfObject? value) ? PdfObjectLookup.ResolveChain(_objects, value) : null;
}
