using System.Globalization;
using System.Security.Cryptography;

namespace OfficeIMO.IWork.Internal;

internal abstract partial class IWorkNativeCreationGraph {
    private readonly List<ImageResource> _imageResources = new();
    private readonly Dictionary<string, ImageResource> _imageResourcesByDigest = new(StringComparer.Ordinal);
    internal IEnumerable<(string FileName, byte[] Bytes)> ImageResources =>
        _imageResources.Select(resource => (resource.FileName, resource.Data.EncodedBytes));

    protected ulong AddImage(ulong parentId, IWorkNativeImageData image, IWorkGeometry frame, ulong styleId) {
        // The native registry identifies a resource by its SHA-1 payload checksum.
        // Each placement still has a distinct drawable and its own frame and description.
        using var sha1 = SHA1.Create();
        byte[] digest = sha1.ComputeHash(image.EncodedBytes);
        _cancellationToken.ThrowIfCancellationRequested();
        string key = Convert.ToBase64String(digest);
        if (!_imageResourcesByDigest.TryGetValue(key, out ImageResource? resource)) {
            ulong dataId = Allocate();
            string fileName = "image-" + dataId.ToString(CultureInfo.InvariantCulture) + image.Extension;
            resource = new ImageResource(dataId, fileName, image, digest);
            _imageResourcesByDigest.Add(key, resource);
            _imageResources.Add(resource);
        } else if (!resource.Data.EncodedBytes.AsSpan().SequenceEqual(image.EncodedBytes)) {
            throw new InvalidDataException("Distinct iWork image payloads have the same native resource digest.");
        }
        ulong imageId = Allocate();
        resource.ImageIds.Add(imageId);
        var drawable = P().Message(1, P().Message(1, Point(frame.LeftPoints, frame.TopPoints))
            .Message(2, Size(frame.WidthPoints, frame.HeightPoints)).UInt(3, 3).Float(4, 0))
            .Reference(2, parentId).Bool(5, false).Bool(7, false);
        AddBodyAttachmentWrap(drawable);
        if (image.AccessibilityDescription != null) drawable.String(8, image.AccessibilityDescription);
        Add(imageId, 3005, P().Message(1, drawable).Reference(3, styleId)
            .Message(4, Size(frame.WidthPoints, frame.HeightPoints)).UInt(7, 0)
            .Message(9, Size(image.PixelWidth, image.PixelHeight)).DataReference(11, resource.DataId).Bool(18, false));
        return imageId;
    }

    protected void AddImageComponentReferences(IWorkProtoWriter component) {
        foreach (var resource in _imageResources) {
            _cancellationToken.ThrowIfCancellationRequested();
            IWorkProtoWriter reference = P().UInt(1, resource.DataId);
            foreach (ulong imageId in resource.ImageIds) {
                _cancellationToken.ThrowIfCancellationRequested();
                reference.Message(2, P().UInt(1, imageId).UInt(2, 1));
            }
            component.Message(7, reference);
        }
    }

    protected void AddImageMetadata(IWorkProtoWriter metadata) {
        foreach (var resource in _imageResources) {
            _cancellationToken.ThrowIfCancellationRequested();
            // Extension 100 identifies TSD.ImageDataAttributes to Apple's class registry.
            var attributes = P().Message(100, P().Message(1, Size(resource.Data.PixelWidth, resource.Data.PixelHeight))
                .Bool(3, false));
            metadata.Message(4, P().UInt(1, resource.DataId).Bytes(2, resource.Digest)
                .String(3, resource.FileName).String(4, resource.FileName).Message(10, attributes));
        }
    }

    private sealed class ImageResource {
        internal ImageResource(ulong dataId, string fileName, IWorkNativeImageData data, byte[] digest) {
            DataId = dataId;
            FileName = fileName;
            Data = data;
            Digest = digest;
        }

        internal ulong DataId { get; }
        internal string FileName { get; }
        internal IWorkNativeImageData Data { get; }
        internal byte[] Digest { get; }
        internal List<ulong> ImageIds { get; } = new();
    }
}
