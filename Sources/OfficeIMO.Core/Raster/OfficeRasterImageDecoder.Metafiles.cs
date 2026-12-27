namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageDecoder {
    /// <summary>
    /// Draws a Windows metafile. A metafile with records the converter does not draw goes to the codec of the caller first,
    /// and is drawn in part when there is none.
    /// </summary>
    private static bool TryDecodeMetafile(byte[] bytes, OfficeRasterDecodeOptions options, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info) {
        OfficeImageFormat format = OfficeMetafileSvgConverter.GetFormat(bytes);
        image = null;
        if (options.FrameIndex != 0) {
            info = new OfficeRasterDecodeInfo(format, 1, options.FrameIndex, false, "The requested frame or page index is outside the container.") {
                Failure = OfficeRasterDecodeFailure.FrameSelectionOutOfRange
            };
            return false;
        }
        bool drawn = OfficeMetafileSvgConverter.TryRender(bytes, options.MaxDecodedPixels, out OfficeRasterImage? picture, out string? omitted, options.CancellationToken);
        if (!drawn || omitted != null) {
            if (OfficeMetafileSvgConverter.TryDecodeWithCallerCodec(bytes, options.ImageCodec, options.MaxDecodedPixels, options.CancellationToken, out image)) {
                info = new OfficeRasterDecodeInfo(format, 1, 0, true, null) { UsedCallerCodec = true };
                return true;
            }
        }
        image = drawn ? picture : null;
        info = new OfficeRasterDecodeInfo(format, 1, 0, drawn, !drawn ? "The Windows metafile holds nothing that can be drawn, or is damaged."
            : omitted == null ? null : OfficeMetafileSvgConverter.DescribeOmission(omitted)) { OmittedContent = drawn ? omitted : null };
        return drawn;
    }
}
