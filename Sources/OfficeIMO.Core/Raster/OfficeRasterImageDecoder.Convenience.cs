namespace OfficeIMO.Drawing {
    public static partial class OfficeRasterImageDecoder {
        /// <summary>Decodes the requested static frame, throwing InvalidDataException for unsupported input, rejection, or limits.</summary>
        /// <remarks>Use TryDecode with evidence when failure is an expected best-effort result. Cancellation propagates.</remarks>
        public static OfficeRasterImage Decode(byte[] bytes, OfficeRasterDecodeOptions? options = null) => Decode(bytes, options, out _);

        /// <summary>Decodes the requested static frame and returns source, loss, and orientation evidence.</summary>
        public static OfficeRasterImage Decode(byte[] bytes, OfficeRasterDecodeOptions? options, out OfficeRasterDecodeInfo info) {
            ArgumentNullException.ThrowIfNull(bytes);
            if (!TryDecode(bytes, options, out OfficeRasterImage? image, out info) || image == null) throw DecodeException(info);
            return image;
        }

        /// <summary>Decodes a static frame from a stream, leaving it open and restoring its position when seekable.</summary>
        public static OfficeRasterImage Decode(Stream stream, OfficeRasterDecodeOptions? options = null) => Decode(stream, options, out _);

        /// <summary>Decodes a static frame from a stream with source, loss, and orientation evidence.</summary>
        public static OfficeRasterImage Decode(Stream stream, OfficeRasterDecodeOptions? options, out OfficeRasterDecodeInfo info) {
            if (!TryDecode(stream, options, out OfficeRasterImage? image, out info) || image == null) throw DecodeException(info);
            return image;
        }

        /// <summary>Decodes every rendered frame or independent page within aggregate limits; cancellation propagates.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static OfficeRasterFrames DecodeFrames(byte[] bytes, OfficeRasterDecodeOptions? options = null, int maxFrames = 256) => DecodeFrames(bytes, options, out _, maxFrames);
#pragma warning restore RS0026

        /// <summary>Decodes every frame or page and retains source descriptors and complete-sequence evidence.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static OfficeRasterFrames DecodeFrames(byte[] bytes, OfficeRasterDecodeOptions? options, out OfficeRasterDecodeInfo info, int maxFrames = 256) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(bytes);
            if (!TryDecodeFrames(bytes, options, out OfficeRasterFrames? frames, out info, maxFrames) || frames == null) throw DecodeException(info);
            return frames;
        }

        /// <summary>Decodes every frame or page from a stream, leaving it open and restoring its position when seekable.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static OfficeRasterFrames DecodeFrames(Stream stream, OfficeRasterDecodeOptions? options = null, int maxFrames = 256) => DecodeFrames(stream, options, out _, maxFrames);
#pragma warning restore RS0026

        /// <summary>Decodes every stream frame or page with complete-sequence and source evidence.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static OfficeRasterFrames DecodeFrames(Stream stream, OfficeRasterDecodeOptions? options, out OfficeRasterDecodeInfo info, int maxFrames = 256) {
#pragma warning restore RS0026
            if (!TryDecodeFrames(stream, options, out OfficeRasterFrames? frames, out info, maxFrames) || frames == null) throw DecodeException(info);
            return frames;
        }

        /// <summary>Decodes every stream frame or page within limits, retaining failure evidence and preserving seekable position.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static bool TryDecodeFrames(Stream stream, OfficeRasterDecodeOptions? options, out OfficeRasterFrames? frames,
            out OfficeRasterDecodeInfo info, int maxFrames = 256) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(stream);
            if (maxFrames < 1 || maxFrames > 4096) throw new ArgumentOutOfRangeException(nameof(maxFrames));
            OfficeRasterDecodeOptions effective = options ?? new OfficeRasterDecodeOptions();
            effective.Validate();
            if (effective.FrameIndex != 0) throw new ArgumentException("All-frame decoding requires FrameIndex zero.", nameof(options));
            long position = stream.CanSeek ? stream.Position : 0L;
            try {
                if (!OfficeBoundedStreamReader.TryRead(stream, effective.MaxEncodedBytes, effective.CancellationToken,
                        out byte[] bytes, out long retained)) {
                    frames = null;
                    info = new OfficeRasterDecodeInfo(OfficeImageFormat.Unknown, 0, 0, false, "The stream is empty, incomplete, or exceeds the encoded limit.");
                    return false;
                }
                return TryDecodeFrames(bytes, effective.WithAdditionalRetainedManagedBytes(retained), out frames, out info, maxFrames);
            } finally {
                if (stream.CanSeek) stream.Position = position;
            }
        }

        private static Exception DecodeException(OfficeRasterDecodeInfo info) =>
            info.CodecUnavailableReason != OfficeRasterCodecUnavailableReason.None
                ? new OfficeRasterDecodeException(info)
                : new InvalidDataException($"{info.Diagnostic ?? "Raster decoding failed."} [{info.Failure}; {info.Format}]");
    }
}
