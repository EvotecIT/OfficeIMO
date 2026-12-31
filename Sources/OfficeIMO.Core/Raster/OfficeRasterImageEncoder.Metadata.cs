namespace OfficeIMO.Drawing {
    internal static partial class OfficeRasterImageEncoder {
        // Encodes pixels and applies the options' primary-image metadata. Pixel encoding observes the ceiling as output is produced,
        // and the complete rewritten output must also fit it. Metadata rewriting uses the existing global allocation limits.
        private static byte[] EncodeWithMetadata(OfficeRasterImage image, OfficeImageExportFormat format,
            OfficeRasterEncodingOptions options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeImageMetadata snapshot = options.Metadata!.Clone();
            OfficeRasterEncodingOptions effective = MetadataEncodingOptions(format, snapshot, options);
            // Project before encoding so TIFF-relative opaque fields fail before pixel compression.
            _ = snapshot.PrepareForEncoding(format.GetContainerFormat(), out _);
            byte[] bytes = Encode(image, format, effective, MetadataCeiling(options), cancellationToken, snapshot.RetainedEncodingBytes);
            // The pixels stay within the raster limit, and the limit here bounds what writing the metadata adds to them.
            return ApplyMetadata(snapshot, bytes, options, cancellationToken, 24L);
        }

        /// <summary>Encodes several frames as an animation, as the pages of one TIFF file, or as the entries of one icon.</summary>
        /// <remarks>
        /// A single frame is encoded as a normal still image in any raster format. GIF and WebP keep the durations and the play count and
        /// need frames of equal size. TIFF pages use one shared resolution setting; <see cref="OfficeRasterEncodingOptions.Metadata"/>
        /// applies to the primary TIFF page or the whole animation, and icon entries omit it.
        /// <see cref="OfficeRasterEncodingOptions.MaxEncodedBytes"/> applies to the complete file.
        /// </remarks>
        internal static byte[] EncodeFrames(OfficeRasterFrames frames, OfficeImageExportFormat format,
            OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(frames);
            cancellationToken.ThrowIfCancellationRequested();
            if (frames.Count == 1) return Encode(frames[0].Image, format, options, cancellationToken);
            OfficeRasterEncodingOptions applied = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
            bool animation = format == OfficeImageExportFormat.Gif || format == OfficeImageExportFormat.Webp;
            if (!animation && format != OfficeImageExportFormat.Tiff && format != OfficeImageExportFormat.Icon) {
                throw new NotSupportedException("Several frames can be written as GIF or WebP animations, TIFF pages, or icon entries.");
            }
            if (animation) EnsureEqualFrameSizes(frames);
            long retained = checked(frames.Count * 64L);
            for (int index = 0; index < frames.Count; index++)
                retained = checked(retained + frames[index].Image.PixelBuffer.LongLength + 24L);
            // The animation encoder already charges the first frame.
            long otherFrames = animation ? retained - frames[0].Image.PixelBuffer.LongLength - 24L : 0L;
            if (applied.Metadata == null) return EncodeFramesCore(FitColors(frames, format, applied, cancellationToken), format, applied.Resolve(format), applied.MaxEncodedBytes, otherFrames, cancellationToken);
            OfficeImageMetadata snapshot = applied.Metadata.Clone();
            OfficeRasterEncodingOptions effective = MetadataEncodingOptions(format, snapshot, applied).Resolve(format);
            _ = snapshot.PrepareForEncoding(format.GetContainerFormat(), out _);
            byte[] bytes = EncodeFramesCore(frames, format, effective, MetadataCeiling(applied), checked(snapshot.RetainedEncodingBytes + otherFrames), cancellationToken);
            return ApplyMetadata(snapshot, bytes, applied, cancellationToken, retained);
        }

        private static byte[] EncodeFramesCore(OfficeRasterFrames frames, OfficeImageExportFormat format, OfficeRasterEncodingOptions options,
            long maxEncodedBytes, long retainedManagedBytes, CancellationToken cancellationToken) {
            if (format == OfficeImageExportFormat.Webp) {
                options.Webp.RetainedManagedBytes = checked(options.Webp.RetainedManagedBytes + retainedManagedBytes);
                return OfficeWebpCodec.EncodeAnimation(frames, options.Webp, new OfficeImageExportEncodingBudget(maxEncodedBytes), cancellationToken);
            }
            if (format == OfficeImageExportFormat.Gif) {
                using var output = new OfficeImageExportEncodingMemoryStream(new OfficeImageExportEncodingBudget(maxEncodedBytes), cancellationToken,
                    checked(retainedManagedBytes + frames[0].Image.PixelBuffer.LongLength + 24L));
                OfficeGifWriter.EncodeAnimationTo(frames, output, options.Gif, cancellationToken);
                return output.ToBoundedArray();
            }
            var images = new OfficeRasterImage[frames.Count];
            for (int index = 0; index < images.Length; index++) images[index] = frames[index].Image;
            return format == OfficeImageExportFormat.Tiff
                ? OfficeTiffCodec.EncodePages(images, options.Tiff, cancellationToken, maxEncodedBytes, retainedManagedBytes)
                : OfficeIconEncoder.Encode(images, options, cancellationToken, maxEncodedBytes, retainedManagedBytes);
        }

        private static void EnsureEqualFrameSizes(OfficeRasterFrames frames) {
            OfficeRasterImage first = frames[0].Image;
            for (int index = 1; index < frames.Count; index++) {
                OfficeRasterImage image = frames[index].Image;
                if (image.Width == first.Width && image.Height == first.Height) continue;
                throw new ArgumentException($"Animation frames must have the same size: frame {index} is {image.Width} x {image.Height}, the first is {first.Width} x {first.Height}.", nameof(frames));
            }
        }

        private static byte[] ApplyMetadata(OfficeImageMetadata metadata, byte[] encoded, OfficeRasterEncodingOptions options,
            CancellationToken cancellationToken, long retainedBytes) {
            byte[] output = metadata.ApplyForEncoding(encoded, options, MetadataCeiling(options), cancellationToken, retainedBytes,
                out OfficeImageMetadataProfileKinds omitted);
            if (options.RequireMetadataPreservation && omitted != OfficeImageMetadataProfileKinds.None) {
                throw new InvalidOperationException($"The encoded container omitted metadata profile families: {omitted}.");
            }
            return output;
        }

        private static long MetadataCeiling(OfficeRasterEncodingOptions options) =>
            Math.Min(options.MaxEncodedBytes, OfficeRasterGuards.MaxEncodedBytes);

        private static OfficeRasterEncodingOptions MetadataEncodingOptions(OfficeImageExportFormat format, OfficeImageMetadata snapshot, OfficeRasterEncodingOptions? options) {
            OfficeRasterEncodingOptions effective = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
            effective.Metadata = null;
            if (!format.IsRaster()) throw new ArgumentException("Metadata-aware encoding requires a managed raster output format.", nameof(format));
            if (effective.Resolution != null) snapshot.Resolution = effective.Resolution;
            effective.Resolution = snapshot.Resolution;
            if (format == OfficeImageExportFormat.Png) {
                byte[]? profile = snapshot.IccProfile;
                effective.Png.RequireRgbColorSpace = profile != null && profile.Length >= 20 &&
                    profile[16] == (byte)'R' && profile[17] == (byte)'G' && profile[18] == (byte)'B' && profile[19] == (byte)' ';
                effective.Png.RequireGrayColorSpace = profile != null && profile.Length >= 20 &&
                    profile[16] == (byte)'G' && profile[17] == (byte)'R' && profile[18] == (byte)'A' && profile[19] == (byte)'Y';
            }
            if (format == OfficeImageExportFormat.Jpeg && OfficeIccPixelConverter.HasColorSpace(snapshot.IccProfileData, "RGB ")) effective.Jpeg.KeepColorComponents = true;
            // Unitless container density is written by the metadata operation after pixels are encoded.
            if (snapshot.Resolution.Unit == OfficeImageResolutionUnit.AspectRatio && format != OfficeImageExportFormat.Tiff) effective.WriteResolutionMetadata = false;
            return effective;
        }
    }
}
