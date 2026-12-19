using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

internal sealed partial class PublisherModelState {
    internal PublisherModelState SetPictureCrop(uint pictureId, OfficeImageSourceCrop crop) =>
        WithPublication(_publication.SetCrop(_publication.EditablePicture(pictureId), crop));

    internal PublisherModelState SetPictureBounds(uint pictureId, double x, double y, double width, double height, CancellationToken token) {
        PublisherPicture picture = _publication.EditablePicture(pictureId);
        return WithPublication(_publication.SetBounds(picture, x, y, width, height), token);
    }

    internal PublisherModelState ReplacePictureImage(uint pictureId, byte[] bytes, CancellationToken token) {
        PublisherPicture picture = _publication.EditablePicture(pictureId);
        var payload = ValidatePictureBytes(bytes, token);
        PublisherPublicationState candidate = _publication.ReplaceImage(picture, payload.Bytes, payload.ContentType);
        if (candidate.AdditionalImageBytes > _decoded.Options.MaxTotalImageBytes - _decoded.ImageBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxTotalImageBytes), _decoded.Options.MaxTotalImageBytes, message: "Replacement image exceeds the configured publication image byte limit.");
        return WithPublication(candidate);
    }

    internal PublisherModelState AddPicture(uint pageId, byte[] bytes, double x, double y, double width, double height,
        CancellationToken token, out uint pictureId) {
        token.ThrowIfCancellationRequested();
        PublisherPageState page = _publication.PicturePage(pageId, x, y, width, height);
        if ((long)SourceObjectCount + _publication.AuthoredObjectCount >= _decoded.Options.Limits.MaxItems)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, "MaxItems", _decoded.Options.Limits.MaxItems, message: "Publisher current object limit exceeded.");
        var payload = ValidatePictureBytes(bytes, token);
        ValidateNewPicture(payload.Decode, nameof(bytes));
        PublisherPublicationState candidate = _publication.AddPicture(page, payload.Bytes, payload.ContentType, x, y, width, height, out pictureId);
        if (candidate.AdditionalImageBytes > _decoded.Options.MaxTotalImageBytes - _decoded.ImageBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxTotalImageBytes), _decoded.Options.MaxTotalImageBytes, message: "New picture exceeds the configured publication image byte limit.");
        return WithPublication(candidate);
    }

    internal PublisherModelState AddPicture(uint pageId, int imageId, double x, double y, double width, double height,
        CancellationToken token, out uint pictureId) {
        token.ThrowIfCancellationRequested();
        PublisherPageState page = _publication.PicturePage(pageId, x, y, width, height);
        if ((long)SourceObjectCount + _publication.AuthoredObjectCount >= _decoded.Options.Limits.MaxItems)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, "MaxItems", _decoded.Options.Limits.MaxItems, message: "Publisher current object limit exceeded.");
        if (!_publication.Images.TryGetValue(imageId, out PublisherImage? image))
            throw new ArgumentOutOfRangeException(nameof(imageId), "The publication has no such image asset.");
        ValidateNewPicture(ValidatePictureContent(image.Bytes, token).Decode, nameof(imageId));
        return WithPublication(_publication.AddPicture(page, imageId, x, y, width, height, out pictureId));
    }

    private static void ValidateNewPicture(OfficeRasterDecodeInfo decode, string parameter) {
        if (decode.FrameCount != 1 || decode.IsAnimated || decode.SourceOrientation != OfficeImageOrientation.Normal)
            throw new ArgumentException("New pictures require a single static PNG or JPEG with normal encoded orientation.", parameter);
    }

    // Addition and replacement share content validation and byte ownership.
    // Creation's static/orientation policy does not narrow existing replacements.
    private (byte[] Bytes, string ContentType, OfficeRasterDecodeInfo Decode) ValidatePictureBytes(byte[] bytes, CancellationToken token) {
        if (bytes.Length == 0) throw new ArgumentException("A picture needs content.", nameof(bytes));
        if (bytes.Length > _decoded.Options.MaxImageBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxImageBytes), _decoded.Options.MaxImageBytes, message: "Picture bytes must fit the configured per-image limit.");
        return ValidatePictureContent((byte[])bytes.Clone(), token);
    }

    private (byte[] Bytes, string ContentType, OfficeRasterDecodeInfo Decode) ValidatePictureContent(byte[] bytes, CancellationToken token) {
        if (bytes.Length == 0) throw new ArgumentException("A picture needs content.", nameof(bytes));
        if (bytes.Length > _decoded.Options.MaxImageBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxImageBytes), _decoded.Options.MaxImageBytes, message: "Picture bytes must fit the configured per-image limit.");
        byte[] owned = bytes;
        if (!OfficeImageReader.TryIdentifyByContent(owned, null, token, out OfficeImageInfo info)
            || info.Format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg))
            throw new ArgumentException("Pictures require PNG or JPEG content.", nameof(bytes));
        if (info.Width <= 0 || info.Height <= 0) throw new ArgumentException("Picture dimensions must be positive.", nameof(bytes));
        if ((long)info.Width * info.Height > _decoded.Options.MaxRasterPixels)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxRasterPixels), _decoded.Options.MaxRasterPixels, message: "Picture dimensions exceed the configured pixel limit.");
        var options = new OfficeRasterDecodeOptions {
            MaxEncodedBytes = Math.Min(_decoded.Options.MaxImageBytes, 128 * 1024 * 1024),
            MaxDecodedPixels = Math.Min(_decoded.Options.MaxRasterPixels, 50_000_000),
            MaximumInspectionWorkPixels = Math.Min(_decoded.Options.MaxImageProcessingPixels, 50_000_000),
            CancellationToken = token
        };
        if (!OfficeRasterImageDecoder.TryDecode(owned, options, out OfficeRasterImage? raster, out OfficeRasterDecodeInfo decoded) || raster == null)
            throw new ArgumentException("Picture content is invalid or exceeds the configured decoding bounds.", nameof(bytes));
        token.ThrowIfCancellationRequested();
        return (owned, info.ContentType, decoded);
    }
}
