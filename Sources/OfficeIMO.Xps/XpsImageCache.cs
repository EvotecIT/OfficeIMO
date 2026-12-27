namespace OfficeIMO.Xps;

/// <summary>Images prepared for the pages of one export, so that brushes and pages sharing an image decode it once.</summary>
internal sealed class XpsImageCache {
    private const long MaxRetainedBytes = 64L * 1024 * 1024;
    private readonly Dictionary<(string Name, string? Profile), Image> _images = new();
    private long _retainedBytes;

    internal sealed class Image {
        internal Image(byte[] bytes, string type, double width, double height) { Bytes = bytes; Type = type; Width = width; Height = height; }
        internal byte[] Bytes { get; }
        internal string Type { get; }
        internal double Width { get; }
        internal double Height { get; }
    }

    internal bool TryGet(string name, string? profile, out Image? image) => _images.TryGetValue((name, profile), out image);

    /// <summary>Keeps the image. One whose bytes are the document's own part takes no memory of its own.</summary>
    internal void Add(string name, string? profile, Image image, bool ownsBytes) {
        if (ownsBytes) {
            if (image.Bytes.Length > MaxRetainedBytes - _retainedBytes) return;
            _retainedBytes += image.Bytes.Length;
        }
        _images[(name, profile)] = image;
    }
}
