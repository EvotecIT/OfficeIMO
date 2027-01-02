namespace OfficeIMO.Drawing;

/// <summary>Policy used when a raster container exposes more than one frame or page.</summary>
public enum OfficeRasterFrameLossPolicy {
    /// <summary>Decode the explicitly selected unit and report the units not retained in the static result.</summary>
    UseSelectedFrame,

    /// <summary>Reject multi-frame or multi-page input instead of returning a lossy static result.</summary>
    RejectMultipleFrames
}

/// <summary>Reason a managed raster request did not produce a result.</summary>
public enum OfficeRasterDecodeFailure {
    /// <summary>The request succeeded.</summary>
    None,
    /// <summary>The input is invalid or outside the supported codec subset.</summary>
    InvalidOrUnsupported,
    /// <summary>The decoder could not distinguish malformed input, an unsupported subset, or an internal resource rejection.</summary>
    Unclassified,
    /// <summary>The encoded input exceeds the requested byte limit.</summary>
    EncodedLimit,
    /// <summary>The decoded result exceeds the requested aggregate pixel limit.</summary>
    DecodedLimit,
    /// <summary>The selected frame or page does not exist.</summary>
    FrameSelectionOutOfRange,
    /// <summary>The frame-loss policy rejects the source.</summary>
    FramePolicyRejected,
    /// <summary>The complete sequence exceeds the requested frame count.</summary>
    FrameCountLimit,
    /// <summary>A required licensed operating-system codec is unavailable.</summary>
    CodecUnavailable
}

/// <summary>Shared options for deterministic raster decoding.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeRasterDecodeOptions {
    private int _frameIndex;
    private long _maximumDecodedPixels = 50_000_000L;
    private int _maximumEncodedBytes = 128 * 1024 * 1024;
    private OfficeRasterFrameLossPolicy _frameLossPolicy = OfficeRasterFrameLossPolicy.UseSelectedFrame;
    private int _maximumFrames = 256;

    /// <summary>Zero-based frame or page to decode.</summary>
    public int FrameIndex {
        get => _frameIndex;
        set {
            System.ArgumentOutOfRangeException.ThrowIfNegative(value, nameof(FrameIndex));
            _frameIndex = value;
        }
    }

    /// <summary>Behavior when the source contains more than one frame or page.</summary>
    public OfficeRasterFrameLossPolicy FrameLossPolicy {
        get => _frameLossPolicy;
        set {
            if (value != OfficeRasterFrameLossPolicy.UseSelectedFrame &&
                value != OfficeRasterFrameLossPolicy.RejectMultipleFrames) {
                throw new System.ArgumentOutOfRangeException(nameof(FrameLossPolicy));
            }
            _frameLossPolicy = value;
        }
    }

    /// <summary>Maximum frame or page count accepted when every frame is decoded, from one to 4096; the default is 256.</summary>
    public int MaxFrames {
        get => _maximumFrames;
        set {
            if (value < 1 || value > 4096) throw new System.ArgumentOutOfRangeException(nameof(MaxFrames));
            _maximumFrames = value;
        }
    }

    /// <summary>Maximum encoded bytes read or decoded by this request.</summary>
    public int MaxEncodedBytes {
        get => _maximumEncodedBytes;
        set {
            if (value < 1 || value > 128 * 1024 * 1024) throw new System.ArgumentOutOfRangeException(nameof(MaxEncodedBytes));
            _maximumEncodedBytes = value;
        }
    }

    /// <summary>Maximum decoded pixels retained by this request.</summary>
    public long MaxDecodedPixels {
        get => _maximumDecodedPixels;
        set {
            if (value < 1L || value > 50_000_000L) throw new System.ArgumentOutOfRangeException(nameof(MaxDecodedPixels));
            _maximumDecodedPixels = value;
        }
    }

    /// <summary>Optional trusted decoder for inspected raster payloads not decoded by the managed core.</summary>
    /// <remarks>The codec is used for frame zero only, after container and resource-policy checks.
    /// Cancellation is checked before and after the synchronous codec call.</remarks>
    public IOfficeRasterImageCodec? ImageCodec { get; set; }

    // The public decode calls take the token as an argument and carry it here for the decoders.
    internal System.Threading.CancellationToken CancellationToken { get; set; }

    /// <summary>Whether orientation-aware decoders normalize EXIF display orientation; defaults to true.</summary>
    /// <remarks>Set false to retain JPEG and TIFF stored sample order for workflows that apply orientation explicitly.
    /// This does not add orientation processing to formats whose decoder already returns stored sample order.</remarks>
    public bool ApplyExifOrientation { get; set; } = true;

    /// <summary>Whether JPEG decoding interpolates subsampled chroma components; defaults to true.</summary>
    /// <remarks>Interpolation reduces visible color steps in JPEG images with subsampled chroma.
    /// Set false to use faster nearest-sample chroma reconstruction. This affects JPEG pixel decoding
    /// only; it does not change truncation handling, EXIF orientation, or other image formats.</remarks>
    public bool JpegHighQualityChroma { get; set; } = true;

    /// <summary>Whether a JPEG whose DCT-based scan data ends early decodes on a best-effort basis; defaults to false.</summary>
    /// <remarks>The decoded image keeps the blocks read before the data ended instead of failing the request.
    /// Lossless scans still require complete entropy data. Other image formats are unaffected.</remarks>
    public bool JpegAllowTruncatedData { get; set; }

    /// <summary>Creates an independent settings snapshot, retaining the trusted codec by reference.</summary>
    public OfficeRasterDecodeOptions Clone() => WithAdditionalRetainedManagedBytes(0L);

    internal long RetainedManagedBytes { get; set; }
    internal long MaximumInspectionWorkPixels { get; set; } = OfficeRasterGuards.MaxPixels;
    /// <summary>Owned fixed-page adapters use TIFF sample order instead of its optional display orientation.</summary>
    internal bool IgnoreTiffOrientation { get; set; }
    /// <summary>Leaves the colors of a picture with an embedded ICC profile as stored, for callers that keep or apply the profile themselves. CMYK inks still become sRGB.</summary>
    internal bool KeepSourceColors { get; set; }
    /// <summary>Receives the source depth and deep samples of the picture being decoded; one object per decode.</summary>
    internal OfficeDeepSamples? DeepSamples { get; set; }
    /// <summary>Asks PNG conversion to write 16-bit samples when the source has them.</summary>
    internal bool KeepDeepSamples { get; set; }

    /// <summary>A copy for callers that hand over the colors as stored, together with the profile in the metadata.</summary>
    internal OfficeRasterDecodeOptions WithSourceColors() {
        OfficeRasterDecodeOptions copy = WithAdditionalRetainedManagedBytes(0L);
        copy.KeepSourceColors = true;
        return copy;
    }

    internal OfficeRasterDecodeOptions WithAdditionalRetainedManagedBytes(long bytes) {
        if (bytes < 0L) throw new System.ArgumentOutOfRangeException(nameof(bytes));
        return new OfficeRasterDecodeOptions {
            ImageCodec = ImageCodec,
            FrameIndex = FrameIndex,
            FrameLossPolicy = FrameLossPolicy,
            MaxEncodedBytes = MaxEncodedBytes,
            MaxDecodedPixels = MaxDecodedPixels,
            MaxFrames = MaxFrames,
            MaximumInspectionWorkPixels = MaximumInspectionWorkPixels,
            IgnoreTiffOrientation = IgnoreTiffOrientation,
            KeepSourceColors = KeepSourceColors,
            DeepSamples = DeepSamples,
            KeepDeepSamples = KeepDeepSamples,
            ApplyExifOrientation = ApplyExifOrientation,
            JpegHighQualityChroma = JpegHighQualityChroma,
            JpegAllowTruncatedData = JpegAllowTruncatedData,
            CancellationToken = CancellationToken,
            RetainedManagedBytes = checked(RetainedManagedBytes + bytes)
        };
    }

    internal void Validate() {
        if (_frameLossPolicy != OfficeRasterFrameLossPolicy.UseSelectedFrame &&
            _frameLossPolicy != OfficeRasterFrameLossPolicy.RejectMultipleFrames) {
            throw new System.ArgumentOutOfRangeException(nameof(FrameLossPolicy));
        }
        if (RetainedManagedBytes < 0L) throw new System.ArgumentOutOfRangeException(nameof(RetainedManagedBytes));
        if (MaximumInspectionWorkPixels < 1L || MaximumInspectionWorkPixels > OfficeRasterGuards.MaxPixels) {
            throw new System.ArgumentOutOfRangeException(nameof(MaximumInspectionWorkPixels));
        }
    }
}

internal static class OfficeRasterDecodeOptionsCancellation {
    /// <summary>Carries a call's cancellation token on a private copy of the caller's options.</summary>
    internal static OfficeRasterDecodeOptions? WithCancellation(this OfficeRasterDecodeOptions? options, System.Threading.CancellationToken cancellationToken) {
        if (!cancellationToken.CanBeCanceled) return options;
        OfficeRasterDecodeOptions copy = options?.WithAdditionalRetainedManagedBytes(0L) ?? new OfficeRasterDecodeOptions();
        copy.CancellationToken = cancellationToken;
        return copy;
    }
}

/// <summary>Typed evidence describing one shared raster decode decision.</summary>
public sealed class OfficeRasterDecodeInfo {
    private readonly string? _diagnostic;

    internal bool UsedCallerCodec { get; set; }

    internal const string HdrToneMappedMessage =
        "The HDR picture was tone-mapped to sRGB; highlights and colors outside the sRGB range are approximated.";

    internal const string ColorProfileNotAppliedMessage =
        "The embedded color profile could not be applied; the picture is shown with its stored color values and can look different.";

    /// <summary>What to report about approximated colors, one of the two messages above, or null.</summary>
    internal string? ColorNote { get; set; }

    /// <summary>The profile of an AVIF or HEIC picture that was asked for in, and has, its stored colors. Loading moves it into the metadata.</summary>
    internal byte[]? KeptColorProfile { get; set; }

    /// <summary>For each frame, whether the caller's codec decoded it, so that its pixels are sRGB. Null when none was.</summary>
    internal bool[]? CallerCodecFrames { get; set; }

    /// <summary>Recognizes a <see cref="ColorNote"/> among the findings of a nested rendering.</summary>
    internal static bool IsColorNote(string message) => message is HdrToneMappedMessage or ColorProfileNotAppliedMessage;

    /// <summary>Set for a Windows metafile drawn in part: the records that are missing.</summary>
    internal string? OmittedContent { get; set; }

    /// <summary>Set by PNG conversion: the bits per channel of the source when they are more than eight, otherwise zero.</summary>
    internal int DeepSourceBits { get; set; }

    /// <summary>Set by PNG conversion: true when a deeper source was written with 16 bits per channel.</summary>
    internal bool KeptDeepSamples { get; set; }

    /// <summary>The bits per channel of a deeper source whose samples were reduced to eight bits, otherwise zero.</summary>
    internal int ReducedFromBits => KeptDeepSamples ? 0 : DeepSourceBits;

    /// <summary>The missing platform component when decoding requires a licensed system codec.</summary>
    public OfficeRasterCodecUnavailableReason CodecUnavailableReason { get; internal set; }

    /// <summary>Stable diagnostic code for an unavailable system codec, otherwise null.</summary>
    public string? DiagnosticCode => CodecUnavailableReason == OfficeRasterCodecUnavailableReason.None ? null : global::OfficeIMO.OfficeDiagnosticCodes.ImageCodecUnavailable;

    // These container inventories bound every frame before selecting one. Owned
    // consumers account their frame pixels separately from decode/filter work.
    internal static bool CountsFrameInspectionPixels(OfficeImageFormat format) =>
        format is OfficeImageFormat.Gif or OfficeImageFormat.Webp or OfficeImageFormat.Icon;

    internal long InspectedFramePixels {
        get {
            if (!CountsFrameInspectionPixels(Format) || Container == null) return 0;
            long pixels = 0;
            foreach (OfficeRasterFrameInfo frame in Container.Frames)
                pixels = checked(pixels + (long)frame.Width * frame.Height);
            return pixels;
        }
    }

    internal OfficeRasterDecodeInfo(OfficeImageFormat format, int frameCount, int selectedFrameIndex, bool succeeded, string? diagnostic, OfficeRasterContainerInfo? container = null) {
        Format = format;
        FrameCount = frameCount;
        SelectedFrameIndex = selectedFrameIndex;
        Succeeded = succeeded;
        _diagnostic = diagnostic;
        Container = container;
        Failure = succeeded ? OfficeRasterDecodeFailure.None : OfficeRasterDecodeFailure.Unclassified;
    }

    /// <summary>Detected source format, or <see cref="OfficeImageFormat.Unknown"/>.</summary>
    public OfficeImageFormat Format { get; }

    /// <summary>Known frame count. Static formats report one; zero means the count could not be established.</summary>
    public int FrameCount { get; }

    /// <summary>Requested zero-based frame index.</summary>
    public int SelectedFrameIndex { get; }

    /// <summary>True when the requested selected frame or complete sequence was decoded.</summary>
    public bool Succeeded { get; }

    /// <summary>Typed reason for failure; cancellation and invalid caller options still throw.</summary>
    public OfficeRasterDecodeFailure Failure { get; internal set; }

    /// <summary>True when every source frame or page was retained by the operation.</summary>
    public bool DecodedAllFrames { get; internal set; }

    /// <summary>True when decoding normalized a non-default EXIF orientation in at least one retained unit.</summary>
    public bool OrientationNormalized { get; internal set; }

    /// <summary>Stored orientation of the selected source unit, or Normal when absent.</summary>
    public OfficeImageOrientation SourceOrientation { get; internal set; } = OfficeImageOrientation.Normal;

    /// <summary>True when the inspected source contains timed animation frames.</summary>
    public bool IsAnimated => Container?.IsAnimated ?? FrameCount > 1;

    /// <summary>True when the inspected source contains more than one frame or page.</summary>
    public bool HasMultipleFramesOrPages => FrameCount > 1;

    /// <summary>True when the static result intentionally retained only the selected frame or page.</summary>
    public bool FramesOrPagesDiscarded => Succeeded && !DecodedAllFrames && HasMultipleFramesOrPages;

    /// <summary>True when a multi-page source was reduced to the selected page.</summary>
    public bool PagesDiscarded => FramesOrPagesDiscarded && Container?.IsMultiPage == true;

    /// <summary>True when a static result intentionally represents only one frame of an animated source.</summary>
    public bool AnimationDiscarded => Succeeded && !DecodedAllFrames && IsAnimated;

    /// <summary>Stable human-readable reason when decoding did not complete, discarded animation, tone-mapped an HDR picture or could not apply a color profile.</summary>
    public string? Diagnostic => _diagnostic ?? ColorNote;

    /// <summary>Format-neutral frame/page inventory when the container could be inspected safely.</summary>
    public OfficeRasterContainerInfo? Container { get; }

    /// <summary>Selected frame or page descriptor when available.</summary>
    public OfficeRasterFrameInfo? SelectedFrame => Container != null &&
        SelectedFrameIndex >= 0 && SelectedFrameIndex < Container.Count
            ? Container.Frames[SelectedFrameIndex]
            : null;
}
