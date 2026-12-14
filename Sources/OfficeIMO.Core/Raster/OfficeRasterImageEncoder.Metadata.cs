namespace OfficeIMO.Drawing {
    public static partial class OfficeRasterImageEncoder {
        /// <summary>Encodes pixels and applies supported primary-image metadata, reporting supplied profile families omitted by the output container.</summary>
        /// <remarks>Metadata and options are snapshotted. A nullable Resolution override takes precedence over metadata density;
        /// otherwise metadata supplies native density. Pixel encoding observes the requested byte ceiling as output is produced,
        /// and the complete rewritten output must also fit that ceiling. Metadata rewriting uses the existing global allocation
        /// limits. Cancellation and failure throw without returning a partial result. RequireMetadataPreservation checks profile omissions,
        /// not pixel compression fidelity. No ICC color transform is applied to pixels.</remarks>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static OfficeRasterEncodingResult EncodeWithMetadata(OfficeRasterImage image, OfficeImageExportFormat format,
            OfficeImageMetadata metadata, OfficeRasterEncodingOptions? options = null, long maxEncodedBytes = 134217728L,
            CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(image);
            ArgumentNullException.ThrowIfNull(metadata);
            OfficeImageMetadata.ValidateEncodingCeiling(maxEncodedBytes);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeImageMetadata snapshot = metadata.Clone();
            OfficeRasterEncodingOptions appliedOptions = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
            OfficeRasterEncodingOptions effective = MetadataEncodingOptions(format, snapshot, appliedOptions);
            // Project before encoding so TIFF-relative opaque fields fail before pixel compression.
            _ = snapshot.PrepareForEncoding(format.GetContainerFormat(), out _);
            byte[] bytes = Encode(image, format, effective, maxEncodedBytes, cancellationToken, snapshot.RetainedEncodingBytes);
            return snapshot.ApplyForEncoding(bytes, appliedOptions, maxEncodedBytes, cancellationToken, image.PixelBuffer.LongLength + 24L);
        }

        /// <summary>Encodes a single still frame, TIFF pages, or icon entries with primary-image metadata and omission evidence.</summary>
        /// <remarks>TIFF pages use one shared resolution setting. Profile editing is limited to the primary TIFF image;
        /// this method does not promise per-page metadata preservation. Icon entries omit supplied metadata profile families.
        /// Animation durations and playback counts are not encoded by still formats; animated encoding belongs to the animation engine.
        /// Multi-frame input requires TIFF or Icon output. Existing frame-count, pixel, encoded-byte, and managed-memory limits apply.</remarks>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
        public static OfficeRasterEncodingResult EncodeWithMetadata(OfficeRasterFrames frames, OfficeImageExportFormat format,
            OfficeImageMetadata metadata, OfficeRasterEncodingOptions? options = null, long maxEncodedBytes = 134217728L,
            CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(frames);
            ArgumentNullException.ThrowIfNull(metadata);
            if (frames.Count == 1) return EncodeWithMetadata(frames[0].Image, format, metadata, options, maxEncodedBytes, cancellationToken);
            if (format != OfficeImageExportFormat.Tiff && format != OfficeImageExportFormat.Icon) throw new NotSupportedException("Multiple frames require TIFF pages, icon entries, or an animation encoder.");
            OfficeImageMetadata.ValidateEncodingCeiling(maxEncodedBytes);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeImageMetadata snapshot = metadata.Clone();
            OfficeRasterEncodingOptions appliedOptions = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
            OfficeRasterEncodingOptions effective = MetadataEncodingOptions(format, snapshot, appliedOptions).Resolve(format);
            _ = snapshot.PrepareForEncoding(format.GetContainerFormat(), out _);
            var images = new OfficeRasterImage[frames.Count];
            long retained = checked(frames.Count * 64L);
            for (int index = 0; index < images.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                images[index] = frames[index].Image;
                retained = checked(retained + images[index].PixelBuffer.LongLength + 24L);
            }
            byte[] bytes = format == OfficeImageExportFormat.Tiff
                ? OfficeTiffCodec.EncodePages(images, effective.Tiff, cancellationToken, maxEncodedBytes, snapshot.RetainedEncodingBytes)
                : OfficeIconEncoder.Encode(images, effective, cancellationToken, maxEncodedBytes, snapshot.RetainedEncodingBytes);
            return snapshot.ApplyForEncoding(bytes, appliedOptions, maxEncodedBytes, cancellationToken, retained);
        }

        /// <summary>Encodes several images as the pages of one TIFF file or the entries of one icon.</summary>
        /// <remarks>A single image is encoded as a normal still image in any raster format. Existing frame-count, pixel and encoded-byte limits apply.</remarks>
        public static byte[] EncodeFrames(IReadOnlyList<OfficeRasterImage> images, OfficeImageExportFormat format,
            OfficeRasterEncodingOptions? options = null, long maxEncodedBytes = 134217728L, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(images);
            if (images.Count == 0) throw new ArgumentException("At least one image is required.", nameof(images));
            for (int index = 0; index < images.Count; index++) {
                if (images[index] is null) throw new ArgumentException("Images cannot contain null entries.", nameof(images));
            }
            OfficeImageMetadata.ValidateEncodingCeiling(maxEncodedBytes);
            cancellationToken.ThrowIfCancellationRequested();
            if (images.Count == 1) return Encode(images[0], format, options, maxEncodedBytes, cancellationToken);
            OfficeRasterEncodingOptions effective = (options ?? new OfficeRasterEncodingOptions()).Resolve(format);
            return format switch {
                OfficeImageExportFormat.Tiff => OfficeTiffCodec.EncodePages(images, effective.Tiff, cancellationToken, maxEncodedBytes, 0L),
                OfficeImageExportFormat.Icon => OfficeIconEncoder.Encode(images, effective, cancellationToken, maxEncodedBytes, 0L),
                _ => throw new NotSupportedException("Multiple images require TIFF pages or icon entries.")
            };
        }

        private static OfficeRasterEncodingOptions MetadataEncodingOptions(OfficeImageExportFormat format, OfficeImageMetadata snapshot, OfficeRasterEncodingOptions? options) {
            OfficeRasterEncodingOptions effective = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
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
