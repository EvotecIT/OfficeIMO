namespace OfficeIMO.Drawing {
    internal static partial class OfficeRasterImageDecoder {
        /// <summary>Decodes the requested static frame.</summary>
        /// <remarks>
        /// Throws <see cref="OfficeRasterDecodeException"/> when a required system codec is unavailable and
        /// <see cref="InvalidDataException"/> for unsupported or rejected input; the message carries the reason. Input over a limit in the options throws <see cref="OfficeLimitExceededException"/>.
        /// The returned image's <see cref="OfficeRasterImage.DecodeInfo"/> holds the source format, frame, loss, and orientation evidence.
        /// Use <see cref="TryDecode(byte[], out OfficeRasterImage, OfficeRasterDecodeOptions, CancellationToken)"/> when failure is an expected result.
        /// </remarks>
        /// <param name="bytes">Encoded raster container.</param>
        /// <param name="options">Frame selection, loss, resource, and codec policy.</param>
        /// <param name="cancellationToken">Cancels reading, parsing, and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public static OfficeRasterImage Decode(byte[] bytes, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(bytes);
            if (!TryDecode(bytes, options.WithCancellation(cancellationToken), out OfficeRasterImage? image, out OfficeRasterDecodeInfo info) || image == null) throw DecodeException(info, options);
            image.DecodeInfo = info;
            return image;
        }

        /// <summary>Decodes a static frame from a stream, leaving it open and restoring its position when seekable.</summary>
        /// <remarks>Failures throw as for <see cref="Decode(byte[], OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
        /// <param name="stream">Stream positioned at the encoded raster container.</param>
        /// <param name="options">Frame selection, loss, resource, and codec policy.</param>
        /// <param name="cancellationToken">Cancels reading, parsing, and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public static OfficeRasterImage Decode(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            if (!TryDecode(stream, options.WithCancellation(cancellationToken), out OfficeRasterImage? image, out OfficeRasterDecodeInfo info) || image == null) throw DecodeException(info, options);
            image.DecodeInfo = info;
            return image;
        }

        /// <summary>Decodes every rendered frame or independent page within aggregate limits.</summary>
        /// <remarks>
        /// <see cref="OfficeRasterDecodeOptions.MaxFrames"/> limits the frame or page count. Failures throw as for
        /// <see cref="Decode(byte[], OfficeRasterDecodeOptions, CancellationToken)"/>. The returned sequence's
        /// <see cref="OfficeRasterFrames.DecodeInfo"/> holds the source descriptors and complete-sequence evidence.
        /// </remarks>
        /// <param name="bytes">Encoded raster container.</param>
        /// <param name="options">Decode policy. MaxDecodedPixels limits the entire decoded sequence.</param>
        /// <param name="cancellationToken">Cancels reading, parsing, and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public static OfficeRasterFrames DecodeFrames(byte[] bytes, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(bytes);
            if (!TryDecodeFrames(bytes, options.WithCancellation(cancellationToken), out OfficeRasterFrames? frames, out OfficeRasterDecodeInfo info) || frames == null) throw DecodeException(info, options);
            frames.DecodeInfo = info;
            return frames;
        }

        /// <summary>Decodes every frame or page from a stream, leaving it open and restoring its position when seekable.</summary>
        /// <remarks>Limits and failures are those of <see cref="DecodeFrames(byte[], OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
        /// <param name="stream">Stream positioned at the encoded raster container.</param>
        /// <param name="options">Decode policy. MaxDecodedPixels limits the entire decoded sequence.</param>
        /// <param name="cancellationToken">Cancels reading, parsing, and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public static OfficeRasterFrames DecodeFrames(Stream stream, OfficeRasterDecodeOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            if (!TryDecodeFrames(stream, options.WithCancellation(cancellationToken), out OfficeRasterFrames? frames, out OfficeRasterDecodeInfo info) || frames == null) throw DecodeException(info, options);
            frames.DecodeInfo = info;
            return frames;
        }

        /// <summary>Attempts to decode every frame or page from a stream within limits, preserving a seekable stream's position.</summary>
        /// <remarks>Cancellation and invalid options still throw. On success <see cref="OfficeRasterFrames.DecodeInfo"/> holds the decode evidence.</remarks>
        /// <param name="stream">Stream positioned at the encoded raster container.</param>
        /// <param name="frames">Complete decoded sequence on success, otherwise null.</param>
        /// <param name="options">Decode policy. MaxDecodedPixels limits the entire decoded sequence.</param>
        /// <param name="cancellationToken">Cancels reading, parsing, and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public static bool TryDecodeFrames(Stream stream, out OfficeRasterFrames? frames, OfficeRasterDecodeOptions? options = null,
#pragma warning restore RS0026
            CancellationToken cancellationToken = default) {
            if (!TryDecodeFrames(stream, options.WithCancellation(cancellationToken), out frames, out OfficeRasterDecodeInfo info) || frames == null) {
                frames = null;
                return false;
            }
            frames.DecodeInfo = info;
            return true;
        }

        internal static bool TryDecodeFrames(Stream stream, OfficeRasterDecodeOptions? options, out OfficeRasterFrames? frames,
            out OfficeRasterDecodeInfo info) {
            ArgumentNullException.ThrowIfNull(stream);
            OfficeRasterDecodeOptions effective = OfficeRasterImage.Effective(options, default, allFrames: true);
            long position = stream.CanSeek ? stream.Position : 0L;
            try {
                if (!OfficeBoundedStreamReader.TryRead(stream, effective.MaxEncodedBytes, effective.CancellationToken,
                        out byte[] bytes, out long retained, out bool exceedsLimit)) {
                    frames = null;
                    info = new OfficeRasterDecodeInfo(OfficeImageFormat.Unknown, 0, 0, false, "The stream is empty, incomplete, or exceeds the encoded limit.") {
                        Failure = exceedsLimit ? OfficeRasterDecodeFailure.EncodedLimit : OfficeRasterDecodeFailure.InvalidOrUnsupported
                    };
                    return false;
                }
                return TryDecodeFrames(bytes, effective.WithAdditionalRetainedManagedBytes(retained), out frames, out info);
            } finally {
                if (stream.CanSeek) stream.Position = position;
            }
        }

        internal static Exception DecodeException(OfficeRasterDecodeInfo info, OfficeRasterDecodeOptions? options) {
            if (info.CodecUnavailableReason != OfficeRasterCodecUnavailableReason.None) return new OfficeRasterDecodeException(info);
            options ??= new OfficeRasterDecodeOptions();
            return info.Failure switch {
                OfficeRasterDecodeFailure.EncodedLimit => OfficeBoundedStreamReader.EncodedLimitExceeded(options.MaxEncodedBytes),
                OfficeRasterDecodeFailure.DecodedLimit => PixelLimitExceeded(options),
                OfficeRasterDecodeFailure.FrameCountLimit => new OfficeLimitExceededException(OfficeLimitOwners.Office,
                    nameof(OfficeRasterDecodeOptions.MaxFrames), options.MaxFrames, info.FrameCount, "The image has more frames or pages than MaxFrames."),
                _ => new InvalidDataException($"{info.Diagnostic ?? "Raster decoding failed."} [{info.Failure}; {info.Format}]")
            };
        }

        internal static OfficeLimitExceededException PixelLimitExceeded(OfficeRasterDecodeOptions options) =>
            new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(OfficeRasterDecodeOptions.MaxDecodedPixels), options.MaxDecodedPixels,
                message: "The image has more pixels than MaxDecodedPixels.");
    }
}
