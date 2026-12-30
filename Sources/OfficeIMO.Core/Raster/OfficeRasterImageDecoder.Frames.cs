namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageDecoder {
    /// <summary>Attempts to decode every image, rendered animation frame, or page into independent managed buffers.</summary>
    /// <remarks>
    /// This eager operation succeeds only when every frame is supported and the complete sequence
    /// fits the frame-count, aggregate decoded-pixel, and retained working-memory limits. Cancellation
    /// propagates. FrameIndex must be zero; FrameLossPolicy does not reject animation because all frames
    /// are retained. GIF, APNG, and WebP frames contain the rendered canvas after blending and before disposal.
    /// Source timing is retained without substituting a playback delay for zero-duration frames.
    /// On success <see cref="OfficeRasterFrames.DecodeInfo"/> holds the source descriptors; returned animation pixels are
    /// already composed canvases, so do not apply source blend or disposal instructions to them again.
    /// </remarks>
    /// <param name="bytes">Encoded raster container.</param>
    /// <param name="frames">Complete decoded sequence on success, otherwise null.</param>
    /// <param name="options">Decode policy. MaxDecodedPixels limits the entire decoded sequence and MaxFrames its frame or page count.</param>
    /// <param name="cancellationToken">Cancels parsing and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static bool TryDecodeFrames(byte[]? bytes, out OfficeRasterFrames? frames, OfficeRasterDecodeOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        if (!TryDecodeFrames(bytes, options.WithCancellation(cancellationToken), out frames, out OfficeRasterDecodeInfo info) || frames == null) {
            frames = null;
            return false;
        }
        frames.DecodeInfo = info;
        return true;
    }

    internal static bool TryDecodeFrames(byte[]? bytes, OfficeRasterDecodeOptions? options,
        out OfficeRasterFrames? frames, out OfficeRasterDecodeInfo info) {
        frames = null;
        OfficeRasterDecodeOptions effective = OfficeRasterImage.Effective(options, default, allFrames: true);
        var selected = effective.WithAdditionalRetainedManagedBytes(0L);
        selected.FrameLossPolicy = OfficeRasterFrameLossPolicy.UseSelectedFrame;
        if (!TryDecode(bytes, selected, out OfficeRasterImage? first, out info) || first == null) return false;
        int count = info.FrameCount;
        if (count < 1 || count > effective.MaxFrames) {
            info = FramesFailure(info, OfficeRasterDecodeFailure.FrameCountLimit, "The source exceeds the requested frame count.");
            return false;
        }
        var decoded = new OfficeRasterFrame[count];
        long pixels = (long)first.Width * first.Height;
        if (pixels > effective.MaxDecodedPixels) {
            info = FramesFailure(info, OfficeRasterDecodeFailure.DecodedLimit, "The sequence exceeds the requested decoded-pixel limit.");
            return false;
        }
        if (count > 1 && (info.Format == OfficeImageFormat.Gif || info.Format == OfficeImageFormat.Webp)) {
            return TryDecodeAnimation(bytes!, effective, count, ref info, out frames);
        }
        bool normalized = info.OrientationNormalized;
        string? colorNote = info.ColorNote;
        bool[]? callerCodec = null;
        if (info.UsedCallerCodec) (callerCodec = new bool[count])[0] = true;
        decoded[0] = new OfficeRasterFrame(first, GetDuration(info, 0));
        long retainedBytes = pixels * 4L + count * 64L;
        for (int index = 1; index < count; index++) {
            effective.CancellationToken.ThrowIfCancellationRequested();
            selected = effective.WithAdditionalRetainedManagedBytes(retainedBytes);
            selected.FrameIndex = index;
            selected.FrameLossPolicy = OfficeRasterFrameLossPolicy.UseSelectedFrame;
            if (!TryDecode(bytes, selected, out OfficeRasterImage? image, out OfficeRasterDecodeInfo next) ||
                image == null || next.FrameCount != count) {
                info = FramesFailure(next, next.Succeeded ? OfficeRasterDecodeFailure.InvalidOrUnsupported : next.Failure, next.Diagnostic ?? "A frame could not be retained.");
                return false;
            }
            normalized |= next.OrientationNormalized;
            colorNote ??= next.ColorNote;
            if (next.UsedCallerCodec) (callerCodec ??= new bool[count])[index] = true;
            pixels += (long)image.Width * image.Height;
            if (pixels > effective.MaxDecodedPixels) {
                info = FramesFailure(info, OfficeRasterDecodeFailure.DecodedLimit, "The sequence exceeds the requested aggregate decoded-pixel limit.");
                return false;
            }
            decoded[index] = new OfficeRasterFrame(image, GetDuration(next, index));
            retainedBytes = pixels * 4L + count * 64L;
        }
        effective.CancellationToken.ThrowIfCancellationRequested();
        frames = new OfficeRasterFrames(decoded, info.Container?.PlayCount ?? 1);
        info = new OfficeRasterDecodeInfo(info.Format, count, 0, true, null, info.Container) {
            DecodedAllFrames = true, OrientationNormalized = normalized, SourceOrientation = info.SourceOrientation, ColorNote = colorNote,
            KeptColorProfile = info.KeptColorProfile, CallerCodecFrames = callerCodec
        };
        return true;
    }

    // Later frames build on earlier ones, so one pass over the file produces all of them.
    private static bool TryDecodeAnimation(byte[] bytes, OfficeRasterDecodeOptions options, int count, ref OfficeRasterDecodeInfo info,
        out OfficeRasterFrames? frames) {
        frames = null;
        OfficeRasterContainerInfo container = info.Container!;
        if ((long)container.CanvasWidth * container.CanvasHeight > options.MaxDecodedPixels / count) {
            info = FramesFailure(info, OfficeRasterDecodeFailure.DecodedLimit, "The sequence exceeds the requested aggregate decoded-pixel limit.");
            return false;
        }
        var images = new OfficeRasterImage[count];
        bool decoded = info.Format == OfficeImageFormat.Gif
            ? OfficeGifReader.TryDecodeAllFrames(bytes, images, options.CancellationToken, options.RetainedManagedBytes)
            : OfficeWebpCodec.TryDecodeAnimation(bytes, container, count - 1, images, options.RetainedManagedBytes, options.CancellationToken, out _);
        if (!decoded) {
            info = FramesFailure(info, OfficeRasterDecodeFailure.InvalidOrUnsupported, "An animation frame is damaged or exceeds the managed memory limit.");
            return false;
        }
        var result = new OfficeRasterFrame[count];
        string? colorNote = ApplyEmbeddedColorProfile(bytes, info.Format, options, images);
        for (int index = 0; index < count; index++) result[index] = new OfficeRasterFrame(images[index], container.Frames[index].Duration);
        frames = new OfficeRasterFrames(result, container.PlayCount);
        info = new OfficeRasterDecodeInfo(info.Format, count, 0, true, null, container) { DecodedAllFrames = true, ColorNote = colorNote };
        return true;
    }

    private static OfficeRasterDecodeInfo FramesFailure(OfficeRasterDecodeInfo source, OfficeRasterDecodeFailure failure, string diagnostic) =>
        new OfficeRasterDecodeInfo(source.Format, source.FrameCount, source.SelectedFrameIndex, false, diagnostic, source.Container) { Failure = failure, SourceOrientation = source.SourceOrientation };

    private static TimeSpan GetDuration(OfficeRasterDecodeInfo info, int index) =>
        info.Container != null && index < info.Container.Count ? info.Container.Frames[index].Duration : TimeSpan.Zero;
}
