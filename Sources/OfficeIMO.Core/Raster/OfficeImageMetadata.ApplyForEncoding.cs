namespace OfficeIMO.Drawing {
    public sealed partial class OfficeImageMetadata {
        internal long RetainedEncodingBytes => checked(RetainedProfileBytes * 4L + 65536L);

        // Projects and applies this metadata to an already encoded managed raster container. JPEG, PNG, WebP, TIFF, BMP,
        // and GIF support primary-image metadata replacement; AVIF files from our encoder get Exif and XMP items and an ICC color property; portable maps, TGA, and icons report omitted profile families.
        // The options carry only the resolution override and density-writing policy. The returned array is owned.
        internal byte[] ApplyForEncoding(byte[] encodedBytes, OfficeRasterEncodingOptions? options, long maxEncodedBytes,
            CancellationToken cancellationToken, long additionallyRetainedBytes, out OfficeImageMetadataProfileKinds omittedProfiles) {
            ArgumentNullException.ThrowIfNull(encodedBytes);
            ValidateEncodingCeiling(maxEncodedBytes);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRasterEncodingOptions? effectiveOptions = options?.Snapshot();
            CheckEncodingCeiling(encodedBytes.LongLength, maxEncodedBytes);
            if (!OfficeImageReader.TryIdentifyByContent(encodedBytes, null, cancellationToken, out OfficeImageInfo info)) throw new FormatException("The encoded raster container is malformed or unsupported.");
            OfficeImageMetadata requested = Clone();
            if (effectiveOptions?.Resolution != null) requested.Resolution = effectiveOptions.Resolution;
            OfficeImageMetadata projected = requested.PrepareForEncoding(info.Format, out OfficeImageMetadataProfileKinds omitted);
            // The encoders write gray and RGB pixels, so the profile of a CMYK original does not belong to them.
            if (OfficeIccPixelConverter.HasColorSpace(projected._icc, "CMYK")) {
                projected._icc = null;
                omitted |= OfficeImageMetadataProfileKinds.Icc;
            }
            bool writeDensity = WritesEncodingDensity(info.Format, effectiveOptions);
            bool writeExifDensity = effectiveOptions?.WriteResolutionMetadata != false &&
                (info.Format != OfficeImageFormat.Tiff || effectiveOptions?.Tiff.WriteResolution != false) &&
                (info.Format != OfficeImageFormat.Webp || effectiveOptions?.Webp.WritePhysicalResolution != false);
            if (!writeExifDensity) {
                projected.RemoveExifValue(OfficeExifTag.XResolution);
                projected.RemoveExifValue(OfficeExifTag.YResolution);
                projected.RemoveExifValue(OfficeExifTag.ResolutionUnit);
            }
            byte[] output;
            if (info.Format == OfficeImageFormat.PortableMap || info.Format == OfficeImageFormat.Tga || info.Format == OfficeImageFormat.Icon) {
                if (checked(encodedBytes.LongLength * 2L + additionallyRetainedBytes + RetainedEncodingBytes) > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentException("Metadata encoding exceeds the managed working-memory limit.");
                output = (byte[])encodedBytes.Clone();
            } else if (info.Format == OfficeImageFormat.Avif) {
                if (projected._icc != null && !OfficeIccProfileValidator.TryValidate(projected._icc, 0, projected._icc.Length, cancellationToken)) throw new FormatException("The ICC profile is malformed.");
                output = OfficeAvifWriter.AddMetadata(encodedBytes, projected.EncodeExifProfile(cancellationToken, encodedBytes.LongLength + additionallyRetainedBytes),
                    projected._xmp, projected._icc, checked(additionallyRetainedBytes + RetainedEncodingBytes), cancellationToken);
            } else {
                output = ApplyCore(encodedBytes, projected, cancellationToken, checked(additionallyRetainedBytes + RetainedEncodingBytes), writeDensity);
            }
            cancellationToken.ThrowIfCancellationRequested();
            CheckEncodingCeiling(output.LongLength, maxEncodedBytes);
            omittedProfiles = omitted;
            return output;
        }

        internal static void ValidateEncodingCeiling(long maximumEncodedBytes) {
            if (maximumEncodedBytes < 1L || maximumEncodedBytes > OfficeRasterGuards.MaxEncodedBytes) throw new ArgumentOutOfRangeException(nameof(maximumEncodedBytes), "The encoding ceiling must be from one byte through 128 MiB.");
        }

        private static bool WritesEncodingDensity(OfficeImageFormat format, OfficeRasterEncodingOptions? options) {
            if (options == null) return true;
            if (!options.WriteResolutionMetadata) return false;
            return format switch {
                OfficeImageFormat.Png => options.Png.WritePhysicalResolution,
                OfficeImageFormat.Jpeg => options.Jpeg.WriteJfifHeader,
                OfficeImageFormat.Tiff => options.Tiff.WriteResolution,
                OfficeImageFormat.Webp => options.Webp.WritePhysicalResolution,
                _ => true
            };
        }

        internal static void CheckEncodingCeiling(long actual, long maximumEncodedBytes) {
            if (actual > maximumEncodedBytes) throw OfficeImageBatchLimit.Exceeded(nameof(maximumEncodedBytes), actual, maximumEncodedBytes);
        }
    }
}
