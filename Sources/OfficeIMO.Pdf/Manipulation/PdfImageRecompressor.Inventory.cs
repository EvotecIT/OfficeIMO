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
        HashSet<int> stencils = FindStencils();
        foreach (KeyValuePair<int, PdfIndirectObject> entry in _objects) {
            if (entry.Value.Value is not PdfStream stream || !stream.Dictionary.Items.TryGetValue("SMask", out PdfObject? value) || value is not PdfReference reference ||
                !PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject? mask) || mask.Value is not PdfStream) continue;
            masks.Add(mask.ObjectNumber);
            // A soft mask covers its image, so both have the same printed size even when their pixel counts differ.
            if (sizes.TryGetValue(entry.Key, out (double Width, double Height) size)) {
                sizes.TryGetValue(mask.ObjectNumber, out (double Width, double Height) known);
                sizes[mask.ObjectNumber] = (Math.Max(size.Width, known.Width), Math.Max(size.Height, known.Height));
            } else {
                sizes[mask.ObjectNumber] = (double.PositiveInfinity, double.PositiveInfinity);
            }
        }

        foreach (KeyValuePair<int, PdfIndirectObject> entry in _objects.OrderBy(static item => item.Key)) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (entry.Value.Value is not PdfStream stream || ReadName(stream.Dictionary, "Subtype") != "Image") continue;
            PdfDictionary dictionary = stream.Dictionary;
            // One-bit images were stored losslessly before, and JPEG would blur their hard edges.
            if (IsBilevel(entry.Key, dictionary, stencils)) continue;
            int width = ReadInteger(dictionary, "Width"), height = ReadInteger(dictionary, "Height");
            int bits = ReadInteger(dictionary, "BitsPerComponent");
            string? filter = GetLastFilter(dictionary);
            if (filter is "DCTDecode" or "JPXDecode") bits = 8;
            PdfObject? colorSpace = Resolve(dictionary, "ColorSpace");
            if (colorSpace is PdfNull) colorSpace = null;
            int components = GetComponentCount(colorSpace);

            if (width <= 0 || height <= 0) {
                Skip(entry.Key, stream, "InvalidImage", "Kept an image without valid dimensions.");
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
}
