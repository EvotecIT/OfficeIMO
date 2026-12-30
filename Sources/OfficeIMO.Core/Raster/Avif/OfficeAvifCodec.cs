namespace OfficeIMO.Drawing;

/// <summary>One bounded still-item decode, preserving color/alpha ownership through final RGBA publication.</summary>
internal static class OfficeAvifCodec {
    internal static bool TryDecode(byte[] bytes, OfficeRasterDecodeOptions options, out OfficeRasterImage? image) =>
        TryDecode(bytes, options, out image, out _, out _, out _);

    internal static bool TryDecode(byte[] bytes, OfficeRasterDecodeOptions options, out OfficeRasterImage? image,
        out bool callerCodecEligible, out string? colorNote, out byte[]? keptProfile) {
        image = null;
        keptProfile = null;
        colorNote = null;
        callerCodecEligible = false;
        options.Validate(); options.CancellationToken.ThrowIfCancellationRequested();
        if (options.FrameIndex != 0 || !OfficeAvifContainerReader.TryRead(bytes, options, out var container)) return false;
        try {
            var colorItem = container!.Color;
            var retained = options.WithAdditionalRetainedManagedBytes(bytes.LongLength);
            var color = DecodePicture(bytes, colorItem, options, out var sequence, out var description, out var iccRange, out bool mixedColors);
            OfficeAv1ReconstructedFrame? alpha = null;
            if (container.Alpha != null)
                alpha = DecodePicture(bytes, container.Alpha, options.WithAdditionalRetainedManagedBytes(color.StorageBytes), out _, out _, out _, out _);
            byte[]? iccProfile = null;
            if (iccRange is { } range) {
                // The planes and the picture made from them go first. Without room for its copy, the profile is reported as not applied.
                long live = retained.RetainedManagedBytes + color.StorageBytes + (alpha?.StorageBytes ?? 0) + 4L * colorItem.Presentation.Width * colorItem.Presentation.Height;
                iccProfile = range.Length <= OfficeIccPixelConverter.GetMaximumProfileBytes(live) ? bytes.AsSpan(range.Start, range.Length).ToArray() : Array.Empty<byte>();
                retained = retained.WithAdditionalRetainedManagedBytes(iccProfile.LongLength);
            }
            try {
                image = OfficeAvifColorConverter.Compose(color, description, alpha, retained, sequence.ChromaSamplePosition,
                    colorItem.Presentation, iccProfile, out colorNote, mixedColors);
            } catch (NotSupportedException) {
                // Both selected items are validated and all composition bounds passed.
                // Only an unsupported color conversion may reach the trusted codec.
                callerCodecEligible = true;
                return false;
            }
            // Without a note, the profile was usable and the caller has the colors it belongs to.
            if (options.KeepSourceColors && colorNote == null && iccProfile is { Length: > 0 }) keptProfile = iccProfile;
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    /// <summary>Decodes one coded picture, or the tiles of a grid one after another into planes of the whole picture.</summary>
    private static OfficeAv1ReconstructedFrame DecodePicture(byte[] bytes, OfficeAvifImageItem item,
        OfficeRasterDecodeOptions options, out OfficeAv1StillSequence sequence, out OfficeAvifColorDescription description,
        out (int Start, int Length)? iccProfile, out bool mixedColors) {
        iccProfile = item.IccProfile;
        mixedColors = false;
        if (item.Tiles == null) {
            OfficeAv1ReconstructedFrame single = DecodeItem(bytes, item, options, out sequence);
            description = item.ColorDescription ?? sequence.Color;
            return single;
        }
        int subX = item.Monochrome ? 1 : item.Configuration[2] >> 3 & 1, subY = item.Monochrome ? 1 : item.Configuration[2] >> 2 & 1;
        int stride = (item.Width + 1) & ~1, rows = (item.Height + 1) & ~1;
        long luma = (long)stride * rows, chroma = item.Monochrome ? 0 : (long)(stride >> subX) * (rows >> subY);
        long storage = (luma + 2 * chroma) * sizeof(ushort);
        if (options.RetainedManagedBytes > OfficeRasterGuards.MaxDecodedBytes - bytes.LongLength - storage)
            throw new FormatException("AVIF grid exceeds retained memory.");
        var planes = new ushort[item.Monochrome ? 1 : 3][];
        for (int plane = 0; plane < planes.Length; plane++) planes[plane] = new ushort[plane == 0 ? luma : chroma];
        var picture = new OfficeAv1ReconstructedFrame(item.Width, item.Height, stride, rows, item.BitDepth, planes, subX, subY);
        OfficeRasterDecodeOptions tileOptions = options.WithAdditionalRetainedManagedBytes(storage);
        OfficeAv1StillSequence? first = null;
        OfficeAvifColorDescription? shared = null;
        for (int i = 0; i < item.Tiles.Length; i++) {
            OfficeAvifImageItem tile = item.Tiles[i];
            OfficeAv1ReconstructedFrame decoded = DecodeItem(bytes, tile, tileOptions, out var parsed);
            first ??= parsed;
            // The planes are converted together, so every tile has to mean the same by its samples.
            // Without a description of the whole grid, that includes the primaries and the transfer function, unless a profile replaces them.
            OfficeAvifColorDescription own = item.ColorDescription ?? tile.ColorDescription ?? parsed.Color;
            shared ??= own;
            // A tile's profile counts only when the grid has no color property of its own.
            bool sameProfile = true;
            if (!item.IsAlpha && item.ColorDescription == null && item.IccProfile == null) {
                if (i == 0) iccProfile = tile.IccProfile;
                else sameProfile = iccProfile == tile.IccProfile; // Equal profiles have the same place.
            }
            if (!sameProfile || parsed.Color.Matrix != first.Color.Matrix || parsed.Color.FullRange != first.Color.FullRange ||
                own.Matrix != shared.Matrix || own.FullRange != shared.FullRange)
                throw new FormatException("AVIF grid tiles have different color descriptions.");
            mixedColors |= !item.IsAlpha && (own.Primaries != shared.Primaries || own.Transfer != shared.Transfer);
            decoded.CopyTo(picture, i % item.TileColumns * tile.Width, i / item.TileColumns * tile.Height);
        }
        sequence = first!;
        description = shared!;
        return picture;
    }

    private static OfficeAv1ReconstructedFrame DecodeItem(byte[] bytes, OfficeAvifImageItem item,
        OfficeRasterDecodeOptions options, out OfficeAv1StillSequence sequence) {
        if (!OfficeAv1StillSequenceReader.TryRead(bytes, item, options, out var parsed) ||
            !OfficeAv1StillFrameReader.TryRead(bytes, item, parsed!, options, out var frame))
            throw new FormatException("Unsupported or invalid AVIF still payload.");
        sequence = parsed!;
        OfficeAv1ReconstructedFrame picture = OfficeAv1FrameReconstructor.Decode(bytes, sequence, frame!, options, OfficeAv1ReconstructionStage.Restored);
        if (frame!.FilmGrain != null) OfficeAv1FilmGrain.Apply(picture, frame.FilmGrain, sequence.Color.Matrix == 0, options.WithAdditionalRetainedManagedBytes(bytes.LongLength));
        return picture;
    }
}
