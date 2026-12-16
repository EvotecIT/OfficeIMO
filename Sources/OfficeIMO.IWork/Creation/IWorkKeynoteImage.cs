using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

/// <summary>An immutable positioned PNG or JPEG in a newly created Keynote presentation.</summary>
public sealed class IWorkKeynoteImage : IWorkKeynoteCreationDrawable {
    internal IWorkKeynoteImage(byte[] data, float left, float top, float width, float height,
        string? altText, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(data);
        IWorkCreationValidation.ValidateFinite(left, nameof(left));
        IWorkCreationValidation.ValidateFinite(top, nameof(top));
        IWorkCreationValidation.ValidatePositive(width, nameof(width));
        IWorkCreationValidation.ValidatePositive(height, nameof(height));
        Data = new IWorkNativeImageData(data, altText, cancellationToken);
        Geometry = new IWorkGeometry(left, top, width, height, 0);
    }

    /// <summary>Gets the frame geometry. The full image fills this frame without a crop or mask.</summary>
    public IWorkGeometry Geometry { get; }
    /// <summary>Gets the validated pixel width.</summary>
    public int PixelWidth => Data.PixelWidth;
    /// <summary>Gets the validated pixel height.</summary>
    public int PixelHeight => Data.PixelHeight;
    /// <summary>Gets the MIME type, image/png or image/jpeg.</summary>
    public string ContentType => Data.MediaType;
    /// <summary>Gets the encoded payload size in bytes.</summary>
    public long Length => Data.EncodedBytes.Length;
    /// <summary>Gets the optional native accessibility description.</summary>
    public string? AltText => Data.AltText;
    /// <summary>Returns a copy of the validated encoded payload.</summary>
    public byte[] ToBytes() => (byte[])Data.EncodedBytes.Clone();
    internal IWorkNativeImageData Data { get; }
    internal byte[] ContentHash => Data.ContentHash;
    internal long DecodedBytes => Data.DecodedBytes;
}
