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
            return ApplyMetadata(snapshot, bytes, options, cancellationToken, image.PixelBuffer.LongLength + 24L);
        }

        /// <summary>Encodes several images as the pages of one TIFF file or the entries of one icon.</summary>
        /// <remarks>
        /// A single image is encoded as a normal still image in any raster format. Existing frame-count, pixel, and
        /// <see cref="OfficeRasterEncodingOptions.MaxEncodedBytes"/> limits apply. TIFF pages use one shared resolution setting;
        /// <see cref="OfficeRasterEncodingOptions.Metadata"/> applies to the primary TIFF page, and icon entries omit it.
        /// </remarks>
        /// <param name="images">One or more images, in page or entry order.</param>
        /// <param name="format">TIFF or icon for several images; any raster format for one.</param>
        /// <param name="options">Format settings, output ceiling, and metadata.</param>
        /// <param name="cancellationToken">Cancels encoding.</param>
        /// <returns>The encoded bytes.</returns>
        public static byte[] EncodeFrames(IReadOnlyList<OfficeRasterImage> images, OfficeImageExportFormat format,
            OfficeRasterEncodingOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(images);
            if (images.Count == 0) throw new ArgumentException("At least one image is required.", nameof(images));
            for (int index = 0; index < images.Count; index++) {
                if (images[index] is null) throw new ArgumentException("Images cannot contain null entries.", nameof(images));
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRasterEncodingOptions applied = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
            if (images.Count == 1) {
                return applied.Metadata != null
                    ? EncodeWithMetadata(images[0], format, applied, cancellationToken)
                    : Encode(images[0], format, applied, applied.MaxEncodedBytes, cancellationToken);
            }
            if (format != OfficeImageExportFormat.Tiff && format != OfficeImageExportFormat.Icon) throw new NotSupportedException("Multiple images require TIFF pages or icon entries.");
            long maxEncodedBytes = applied.Metadata == null ? applied.MaxEncodedBytes : MetadataCeiling(applied);
            if (applied.Metadata == null) {
                OfficeRasterEncodingOptions resolved = applied.Resolve(format);
                return format == OfficeImageExportFormat.Tiff
                    ? OfficeTiffCodec.EncodePages(images, resolved.Tiff, cancellationToken, maxEncodedBytes, 0L)
                    : OfficeIconEncoder.Encode(images, resolved, cancellationToken, maxEncodedBytes, 0L);
            }
            OfficeImageMetadata snapshot = applied.Metadata.Clone();
            OfficeRasterEncodingOptions effective = MetadataEncodingOptions(format, snapshot, applied).Resolve(format);
            _ = snapshot.PrepareForEncoding(format.GetContainerFormat(), out _);
            long retained = checked(images.Count * 64L);
            for (int index = 0; index < images.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                retained = checked(retained + images[index].PixelBuffer.LongLength + 24L);
            }
            byte[] bytes = format == OfficeImageExportFormat.Tiff
                ? OfficeTiffCodec.EncodePages(images, effective.Tiff, cancellationToken, maxEncodedBytes, snapshot.RetainedEncodingBytes)
                : OfficeIconEncoder.Encode(images, effective, cancellationToken, maxEncodedBytes, snapshot.RetainedEncodingBytes);
            return ApplyMetadata(snapshot, bytes, applied, cancellationToken, retained);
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
            // Unitless container density is written by the metadata operation after pixels are encoded.
            if (snapshot.Resolution.Unit == OfficeImageResolutionUnit.AspectRatio && format != OfficeImageExportFormat.Tiff) effective.WriteResolutionMetadata = false;
            return effective;
        }
    }
}
