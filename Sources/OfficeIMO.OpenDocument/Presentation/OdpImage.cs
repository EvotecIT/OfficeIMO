namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODP image frame.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdpImage : OdpShape {
    internal OdpImage(OdpDocument presentation, XElement element) : base(presentation, element) { }
    /// <summary>Package-relative image path.</summary>
    public string Path => (string?)Element.Element(OdfNamespaces.Draw + "image")?.Attribute(OdfNamespaces.XLink + "href") ?? string.Empty;
    /// <summary>Image crop insets in intrinsic image lengths, stored as <c>fo:clip</c>.</summary>
    /// <remarks>Negative offsets add empty space. Null removes the local override; explicit zero insets disable inherited cropping.</remarks>
    public OfficeInsets? Crop {
        get => ReadImageCrop();
        set => WriteImageCrop(value);
    }
    /// <summary>Returns a defensive copy of the embedded image bytes.</summary>
    public byte[] ToBytes() => Presentation.GetPackageEntryBytes(Path.Length > 0 ? Path : throw new InvalidDataException("The frame names no image."));
    /// <summary>Opens a read-only stream over a copy of the embedded image bytes.</summary>
    public Stream OpenRead() => new MemoryStream(ToBytes(), writable: false);
    /// <summary>Gets the size of the image payload in bytes.</summary>
    public long Length => ToBytes().LongLength;
    internal static OdpImage Create(OdpDocument presentation, byte[] data, string? fileName, OfficeRect bounds, string name) {
        string path = OdfImageStore.Add(presentation, data, fileName);
        var frame = new XElement(OdfNamespaces.Draw + "frame", new XAttribute(OdfNamespaces.Draw + "name", name),
            new XElement(OdfNamespaces.Draw + "image", new XAttribute(OdfNamespaces.XLink + "href", path),
                new XAttribute(OdfNamespaces.XLink + "type", "simple"), new XAttribute(OdfNamespaces.XLink + "show", "embed"),
                new XAttribute(OdfNamespaces.XLink + "actuate", "onLoad")));
        ApplyBounds(frame, bounds); return new OdpImage(presentation, frame);
    }
}
