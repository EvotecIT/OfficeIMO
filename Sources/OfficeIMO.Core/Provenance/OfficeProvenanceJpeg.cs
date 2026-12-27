using OfficeIMO.Drawing;

namespace OfficeIMO.Provenance;

internal static class OfficeProvenanceJpeg {

    internal static void Inspect(byte[] data, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        Walk(data, options, context, output: null, removalOptions: null, changes: null);
        if (HasDamagedPictureIndex(data, options.MaxContainerEntries)) {
            context.Diagnostics.Add("The index of the pictures in this JPEG file is damaged: it does not say where they are. OfficeIMO does not repair it, and other programs may show only the first picture.");
        }
    }

    internal static byte[] Remove(byte[] data, OfficeProvenanceRemovalOptions options, List<OfficeProvenanceChange> changes, out bool reserialized) {
        reserialized = false;
        if (!options.RemoveC2paManifests && !options.RemoveAiSourceMetadata) {
            return OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        }
        using var output = new OfficeProvenanceBoundedMemoryStream(options.EffectiveMaxOutputBytes, data.Length);
        var starts = new List<int>();
        var targets = new List<int>();
        reserialized = Walk(data, options.Limits, context: null, output, options, changes, position => {
            starts.Add(position);
            targets.Add((int)output.Length);
        });
        byte[] result = output.ToArray();
        if (changes.Count > 0) {
            UpdatePictureIndex(data, result, position => {
                int part = starts.BinarySearch(position);
                if (part < 0) part = Math.Max(~part - 1, 0);
                return targets[part] + position - starts[part];
            }, options.Limits.MaxContainerEntries);
        }
        return result;
    }

    /// <summary>
    /// A file with several pictures, such as an HDR photo with its gain map, records where each one starts and how long it is in an
    /// index (CIPA DC-007). Corrects the index after a change. An index that points outside its own segment is damaged and stays as it is.
    /// </summary>
    /// <param name="before">The file before the change.</param>
    /// <param name="after">The changed file.</param>
    /// <param name="move">Returns the new place of a position in the old file.</param>
    /// <param name="maximumMarkers">Limit for the markers in front of the first picture's data.</param>
    internal static void UpdatePictureIndex(byte[] before, byte[] after, Func<int, int> move, int maximumMarkers) {
        List<(int Entry, long Start, long End)>? pictures = ReadPictureIndex(before, maximumMarkers, out int index);
        if (index < 0 || pictures == null) return;
        int moved = move(index);
        bool littleEndian = before[index] == 'I';
        foreach ((int entry, long start, long stop) in pictures) {
            int target = moved + entry - index;
            if (stop > before.Length || target + 16 > after.Length) continue;
            int newStart = move((int)start);
            OfficeProvenanceBinary.WriteUInt32(after, target + 4, (uint)(move((int)stop) - newStart), littleEndian);
            if (start != 0) OfficeProvenanceBinary.WriteUInt32(after, target + 8, (uint)(newStart - moved), littleEndian);
        }
    }

    /// <summary>Whether the file has an index of its pictures that cannot be read or names places without a picture.</summary>
    private static bool HasDamagedPictureIndex(byte[] data, int maximumMarkers) {
        List<(int Entry, long Start, long End)>? pictures = ReadPictureIndex(data, maximumMarkers, out int index);
        return index >= 0 && (pictures == null || pictures.Any(picture =>
            picture.End != picture.Start && // An entry without a length is not used.
            (picture.End > data.Length || picture.End - picture.Start < 4 || data[picture.Start] != 0xFF || data[picture.Start + 1] != 0xD8)));
    }

    /// <summary>
    /// Reads where each picture starts and ends, and where its entry is. Returns null for an index that points outside its segment,
    /// and no pictures when it lists none, as in a picture that was taken out of such a file.
    /// </summary>
    private static List<(int Entry, long Start, long End)>? ReadPictureIndex(byte[] data, int maximumMarkers, out int index) {
        var result = new List<(int, long, long)>();
        int origin = index = FindPictureIndex(data, maximumMarkers, out int segmentEnd);
        if (origin < 0) return result;
        bool littleEndian = data[origin] == 'I';
        uint Read(long offset) => OfficeProvenanceBinary.ReadUInt32(data, (int)offset, littleEndian);
        long directory = origin + (long)Read(origin + 4);
        if (directory + 2 > segmentEnd) return null;
        int count = OfficeProvenanceBinary.ReadUInt16(data, (int)directory, littleEndian);
        for (int item = 0; item < count; item++) {
            long position = directory + 2 + item * 12L;
            if (position + 12 > segmentEnd) return null;
            if (OfficeProvenanceBinary.ReadUInt16(data, (int)position, littleEndian) != 0xB002) continue;
            long entries = origin + (long)Read(position + 8), end = entries + Read(position + 4);
            if (end > segmentEnd) return null;
            for (long entry = entries; entry + 16 <= end; entry += 16) {
                // The first picture starts with the file. The others count from the index.
                long offset = Read(entry + 8), start = offset == 0 ? 0 : origin + offset;
                result.Add(((int)entry, start, start + Read(entry + 4)));
            }
            break;
        }
        return result;
    }

    /// <summary>Position from which the index of the pictures counts, or a negative number without an index.</summary>
    private static int FindPictureIndex(byte[] data, int maximumMarkers, out int segmentEnd) {
        int markers = 0;
        segmentEnd = 0;
        for (int offset = 2; offset < data.Length;) {
            if (!TryReadMarker(data, offset, out byte marker, out int payload, out int length, out int next) || marker is 0xDA or 0xD9) return -1;
            ReserveMarker(ref markers, maximumMarkers);
            if (marker == 0xE2 && length >= 12 && OfficeProvenanceBinary.MatchesAscii(data, payload, "MPF\0")) {
                segmentEnd = payload + length;
                return payload + 4;
            }
            offset = next;
        }
        return -1;
    }

    private static bool Walk(
        byte[] data,
        OfficeProvenanceOptions options,
        OfficeProvenanceContext? context,
        Stream? output,
        OfficeProvenanceRemovalOptions? removalOptions,
        List<OfficeProvenanceChange>? changes,
        Action<int>? reached = null) {
        // Told about each position of the source, in order, from which the output continues.
        void Reach(int position) => reached?.Invoke(position);
        bool reserialized = false;
        int searchOffset = 0;
        int imageIndex = 0;
        int markerCount = 0;
        while (searchOffset < data.Length) {
            int imageStart = imageIndex == 0
                ? FindNextStart(data, searchOffset)
                : FindNextCompleteStart(data, searchOffset, options.MaxContainerEntries);
            if (imageStart < 0) {
                if (output != null && searchOffset < data.Length) output.Write(data, searchOffset, data.Length - searchOffset);
                SortBySourceOffset(context?.Evidence);
                SortBySourceOffset(changes);
                return reserialized;
            }
            if (output != null && searchOffset < imageStart) output.Write(data, searchOffset, imageStart - searchOffset);
            Reach(imageStart);
            output?.Write(data, imageStart, 2);
            ReserveMarker(ref markerCount, options.MaxContainerEntries);
            int offset = imageStart + 2;
            OfficeProvenanceJpegXmpResult xmpResult = OfficeProvenanceJpegXmp.ProcessImage(
                data, offset, imageIndex, options, context, removalOptions, changes);
            bool hasDuplicateC2paSequences = CountC2paSequences(
                data, offset, options, out bool hasImageFrameAndScan, out int completeImageEnd) > 1;
            bool hasCompleteImagePayload = hasImageFrameAndScan && IsCompleteJpegPayload(data, imageStart, completeImageEnd);
            // Reports a comment that is an AI label; true when it also has to be left out of the output.
            bool RemovesComment(int start, int payloadStart, int end) {
                // Removal always follows an inspection with the same limits, so its rereads are covered by this charge.
                context?.ReserveExpandedBytes(end - payloadStart, "JPEG comments exceed the configured expanded-byte limit.");
                if (OfficeProvenanceAiGenerators.DescribeLabel(
                    OfficeProvenanceAiGenerators.DecodeText(data, payloadStart, end - payloadStart), "Comment") is not string label) return false;
                string location = $"JPEG[{imageIndex}]/COM@{start}";
                context?.Add(new OfficeProvenanceEvidence(OfficeProvenanceCarrierKind.AiGeneratorMetadata, location,
                    hasCompleteImagePayload, end - payloadStart, label, OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia));
                if (output == null || removalOptions == null || changes == null || !removalOptions.RemoveAiSourceMetadata ||
                    !hasCompleteImagePayload && removalOptions.RequireStructurallyValidCarrier) return false;
                changes.Add(new OfficeProvenanceChange(OfficeProvenanceCarrierKind.AiGeneratorMetadata, location, end - start));
                return true;
            }
            while (offset < data.Length) {
                int segmentStart = offset;
                Reach(segmentStart);
                if (!TryReadMarker(data, segmentStart, out byte marker, out int payloadOffset, out int payloadLength, out int segmentEnd)) {
                    throw new InvalidDataException("JPEG contains an invalid marker sequence.");
                }
                ReserveMarker(ref markerCount, options.MaxContainerEntries);
                if (marker == 0xD8) throw new InvalidDataException("JPEG contains a nested start-of-image marker.");
                if (marker == 0xD9) {
                    output?.Write(data, segmentStart, segmentEnd - segmentStart);
                    Reach(segmentEnd);
                    searchOffset = segmentEnd;
                    imageIndex++;
                    break;
                }
                if (marker == 0xDA) {
                    // Comments can also stand between scans or before the end marker.
                    var comments = new List<(int Start, int End)>();
                    int imageEnd = FindEnd(data, segmentStart, ref markerCount, options.MaxContainerEntries, comments);
                    int copied = segmentStart;
                    foreach ((int start, int end) in comments) {
                        if (!RemovesComment(start, start + 4, end)) continue;
                        output?.Write(data, copied, start - copied);
                        copied = end;
                    }
                    output?.Write(data, copied, imageEnd - copied);
                    Reach(imageEnd);
                    searchOffset = imageEnd;
                    imageIndex++;
                    break;
                }

                if (marker == 0xE1 && xmpResult.SegmentStarts.Contains(segmentStart)) {
                    if (output != null && xmpResult.Replacements.TryGetValue(segmentStart, out byte[]? replacement)) {
                        output.Write(replacement, 0, replacement.Length);
                        reserialized = true;
                    } else output?.Write(data, segmentStart, segmentEnd - segmentStart);
                    offset = segmentEnd;
                    continue;
                }

                if (marker == 0xE1 && payloadLength > 14 && OfficeProvenanceBinary.MatchesAscii(data, payloadOffset, "Exif\0\0")) {
                    byte[] tiff = new byte[payloadLength - 6];
                    Buffer.BlockCopy(data, payloadOffset + 6, tiff, 0, tiff.Length);
                    string location = $"JPEG[{imageIndex}]/APP1-Exif@{segmentStart}";
                    if (context != null) OfficeProvenanceTiff.InspectGeneratorFields(tiff, options, context, location, hasCompleteImagePayload);
                    if (output != null && removalOptions != null && changes != null &&
                        OfficeProvenanceTiff.TryRemoveGeneratorFields(tiff, removalOptions, location, changes, hasCompleteImagePayload, out byte[] cleaned)) {
                        output.Write(data, segmentStart, payloadOffset + 6 - segmentStart);
                        output.Write(cleaned, 0, cleaned.Length);
                        reserialized = true;
                    } else {
                        output?.Write(data, segmentStart, segmentEnd - segmentStart);
                    }
                    offset = segmentEnd;
                    continue;
                }

                if (marker == 0xEB && TryGetC2paSequence(data, segmentStart, payloadOffset, payloadLength, options, ref markerCount,
                    out int sequenceEnd, out int manifestLength, out bool structurallyValid, out OfficeC2paManifestSummary? manifest, out byte[]? store)) {
                    structurallyValid &= !hasDuplicateC2paSequences && hasCompleteImagePayload;
                    string location = $"JPEG[{imageIndex}]/APP11@{segmentStart}";
                    context?.Add(new OfficeProvenanceEvidence(
                        OfficeProvenanceCarrierKind.C2paManifest,
                        location,
                        structurallyValid,
                        payloadLength: manifestLength).WithManifest(structurallyValid ? manifest : null)
                        .WithStore(OfficeC2paStoreLocation.Create(options, store, segmentStart, sequenceEnd - segmentStart)));
                    if (output != null && removalOptions != null && changes != null && removalOptions.RemoveC2paManifests &&
                        (structurallyValid || !removalOptions.RequireStructurallyValidCarrier)) {
                        changes.Add(new OfficeProvenanceChange(OfficeProvenanceCarrierKind.C2paManifest, location, sequenceEnd - segmentStart));
                    } else {
                        output?.Write(data, segmentStart, sequenceEnd - segmentStart);
                    }
                    offset = sequenceEnd;
                    continue;
                }

                if (marker == 0xFE && RemovesComment(segmentStart, payloadOffset, segmentEnd)) {
                    offset = segmentEnd;
                    continue;
                }

                output?.Write(data, segmentStart, segmentEnd - segmentStart);
                offset = segmentEnd;
            }
            if (offset >= data.Length && searchOffset <= imageStart) throw new InvalidDataException("JPEG does not contain an end marker.");
        }
        SortBySourceOffset(context?.Evidence);
        SortBySourceOffset(changes);
        return reserialized;
    }

    private static int CountC2paSequences(
        byte[] data,
        int offset,
        OfficeProvenanceOptions options,
        out bool hasImageFrameAndScan,
        out int imageEnd) {
        int count = 0;
        int markers = 0;
        bool hasValidFrame = false;
        hasImageFrameAndScan = false;
        imageEnd = offset;
        while (offset < data.Length) {
            if (!TryReadMarker(data, offset, out byte marker, out int payloadOffset, out int payloadLength, out int segmentEnd)) {
                throw new InvalidDataException("JPEG contains an invalid marker sequence.");
            }
            ReserveMarker(ref markers, options.MaxContainerEntries);
            if (marker == 0xD8) throw new InvalidDataException("JPEG contains a nested start-of-image marker.");
            if (marker == 0xD9) {
                imageEnd = segmentEnd;
                return count;
            }
            if (marker == 0xDA) {
                int scanMarkers = markers;
                imageEnd = FindEnd(data, offset, ref scanMarkers, options.MaxContainerEntries);
                hasImageFrameAndScan = hasValidFrame && IsValidStartOfScan(data, payloadOffset, payloadLength);
                return count;
            }
            if (IsStartOfFrame(marker)) {
                hasValidFrame |= IsValidStartOfFrame(data, payloadOffset, payloadLength);
            }
            if (marker == 0xEB && IsC2paSequenceStart(data, payloadOffset, payloadLength)) {
                count++;
                if (TryGetC2paSequence(data, offset, payloadOffset, payloadLength, options, ref markers,
                    out int sequenceEnd, out _, out _, out _, out _)) {
                    offset = sequenceEnd;
                } else {
                    offset = segmentEnd;
                }
            } else if (marker == 0xEB && IsC2paContinuationFragment(data, payloadOffset, payloadLength)) {
                // A continuation that was not consumed by the immediately preceding sequence is
                // competing malformed carrier evidence. Counting it keeps strict mutation from
                // deleting a valid sequence while leaving an orphaned C2PA fragment behind.
                count++;
                offset = segmentEnd;
            } else {
                offset = segmentEnd;
            }
        }
        throw new InvalidDataException("JPEG does not contain an end marker.");
    }

    private static bool IsCompleteJpegPayload(byte[] data, int imageStart, int imageEnd) {
        if (imageStart < 0 || imageEnd <= imageStart || imageEnd > data.Length) return false;
        return OfficeImageReader.IsCompleteJpegPicture(data, imageStart, imageEnd);
    }

    private static bool IsStartOfFrame(byte marker) => marker is
        0xC0 or 0xC1 or 0xC2 or 0xC3 or 0xC5 or 0xC6 or 0xC7 or
        0xC9 or 0xCA or 0xCB or 0xCD or 0xCE or 0xCF;

    private static bool IsValidStartOfFrame(byte[] data, int payloadOffset, int payloadLength) {
        if (payloadLength < 9) return false;
        int components = data[payloadOffset + 5];
        ushort height = OfficeProvenanceBinary.ReadUInt16(data, payloadOffset + 1, littleEndian: false);
        ushort width = OfficeProvenanceBinary.ReadUInt16(data, payloadOffset + 3, littleEndian: false);
        return components > 0 && payloadLength == 6 + 3 * components && width != 0 && height != 0;
    }

    private static bool IsValidStartOfScan(byte[] data, int payloadOffset, int payloadLength) {
        if (payloadLength < 6) return false;
        int components = data[payloadOffset];
        return components > 0 && payloadLength == 1 + 2 * components + 3;
    }

    private static bool IsC2paSequenceStart(byte[] data, int payloadOffset, int payloadLength) =>
        payloadLength >= 8 && data[payloadOffset] == 0x4A && data[payloadOffset + 1] == 0x50 &&
        OfficeProvenanceBinary.ReadUInt32(data, payloadOffset + 4, littleEndian: false) == 1;

    private static bool IsC2paContinuationFragment(byte[] data, int payloadOffset, int payloadLength) =>
        payloadLength >= 8 && data[payloadOffset] == 0x4A && data[payloadOffset + 1] == 0x50 &&
        OfficeProvenanceBinary.ReadUInt32(data, payloadOffset + 4, littleEndian: false) > 1;

    private static void SortBySourceOffset<T>(List<T>? items) {
        if (items == null || items.Count < 2) return;
        IEnumerable<T> ordered = items.OrderBy(item => GetSourceOffset(item switch {
            OfficeProvenanceEvidence evidence => evidence.Location,
            OfficeProvenanceChange change => change.Location,
            _ => string.Empty
        }));
        T[] snapshot = ordered.ToArray();
        items.Clear();
        items.AddRange(snapshot);
    }

    private static int GetSourceOffset(string location) {
        int marker = location.IndexOf('@');
        if (marker < 0) return int.MaxValue;
        int value = 0;
        int index = marker + 1;
        bool found = false;
        while (index < location.Length && location[index] >= '0' && location[index] <= '9') {
            found = true;
            value = checked(value * 10 + location[index++] - '0');
        }
        return found ? value : int.MaxValue;
    }

    private static bool TryGetC2paSequence(
        byte[] data,
        int segmentStart,
        int payloadOffset,
        int payloadLength,
        OfficeProvenanceOptions options,
        ref int markerCount,
        out int sequenceEnd,
        out int manifestLength,
        out bool structurallyValid,
        out OfficeC2paManifestSummary? manifest,
        out byte[]? store) {
        manifest = null;
        store = null;
        sequenceEnd = segmentStart;
        manifestLength = 0;
        structurallyValid = false;
        if (payloadLength < 8 || data[payloadOffset] != 0x4A || data[payloadOffset + 1] != 0x50 ||
            OfficeProvenanceBinary.ReadUInt32(data, payloadOffset + 4, littleEndian: false) != 1) return false;
        int firstFragmentLength = payloadLength - 8;
        bool completeFirstFragment = OfficeC2paManifestStore.IsValid(
            data, payloadOffset + 8, firstFragmentLength, options.MaxManifestBytes, options.MaxContainerEntries,
            out int declaredManifestLength);
        int boxHeaderLength = GetJumbfHeaderLength(data, payloadOffset + 8, firstFragmentLength);
        if (!completeFirstFragment &&
            (boxHeaderLength == 0 || !HasC2paDescriptionPrefix(data, payloadOffset + 8, firstFragmentLength, boxHeaderLength))) return false;
        bool hasDeclaredLength = completeFirstFragment || TryReadDeclaredJumbfLength(
            data,
            payloadOffset + 8,
            firstFragmentLength,
            options.MaxManifestBytes,
            out declaredManifestLength);

        long collected = firstFragmentLength;
        int current = payloadOffset + payloadLength;
        byte instanceHigh = data[payloadOffset + 2];
        byte instanceLow = data[payloadOffset + 3];
        uint expectedSequence = 2;
        while (!completeFirstFragment && (!hasDeclaredLength || collected < declaredManifestLength)) {
            if (!TryReadMarker(data, current, out byte marker, out int nextPayloadOffset, out int nextPayloadLength, out int nextEnd) ||
                marker != 0xEB || nextPayloadLength < 8 ||
                data[nextPayloadOffset] != 0x4A || data[nextPayloadOffset + 1] != 0x50 ||
                data[nextPayloadOffset + 2] != instanceHigh || data[nextPayloadOffset + 3] != instanceLow ||
                OfficeProvenanceBinary.ReadUInt32(data, nextPayloadOffset + 4, littleEndian: false) != expectedSequence) break;
            ReserveMarker(ref markerCount, options.MaxContainerEntries);
            int repeatedHeader = GetRepeatedHeaderLength(data, payloadOffset + 8, boxHeaderLength, nextPayloadOffset, nextPayloadLength);
            int fragmentLength = nextPayloadLength - 8 - repeatedHeader;
            collected += fragmentLength;
            current = nextEnd;
            expectedSequence++;
        }
        sequenceEnd = current;
        manifestLength = hasDeclaredLength ? declaredManifestLength : checked((int)Math.Min(collected, int.MaxValue));
        structurallyValid = completeFirstFragment;
        if (completeFirstFragment) {
            manifest = OfficeC2paManifestStore.TryDescribe(data, payloadOffset + 8, declaredManifestLength);
            // Bytes behind the store in the same segment stay part of the copy, so a verifier can see them.
            if (options.CaptureC2paStores) store = OfficeC2paStoreLocation.Copy(data, payloadOffset + 8, firstFragmentLength);
        }
        if (!structurallyValid && hasDeclaredLength && collected == declaredManifestLength) {
            byte[] reassembled = new byte[declaredManifestLength];
            Buffer.BlockCopy(data, payloadOffset + 8, reassembled, 0, firstFragmentLength);
            int destinationOffset = firstFragmentLength;
            int fragmentOffset = payloadOffset + payloadLength;
            while (fragmentOffset < sequenceEnd) {
                if (!TryReadMarker(data, fragmentOffset, out _, out int nextPayloadOffset, out int nextPayloadLength, out int nextEnd)) {
                    throw new InvalidDataException("JPEG APP11 sequence changed during bounded reassembly.");
                }
                int repeatedHeader = GetRepeatedHeaderLength(data, payloadOffset + 8, boxHeaderLength, nextPayloadOffset, nextPayloadLength);
                int fragmentLength = nextPayloadLength - 8 - repeatedHeader;
                Buffer.BlockCopy(data, nextPayloadOffset + 8 + repeatedHeader, reassembled, destinationOffset, fragmentLength);
                destinationOffset += fragmentLength;
                fragmentOffset = nextEnd;
            }
            store = reassembled;
            structurallyValid = OfficeC2paManifestStore.IsValid(
                reassembled, 0, reassembled.Length, options.MaxManifestBytes, options.MaxContainerEntries, out _);
            if (structurallyValid) manifest = OfficeC2paManifestStore.TryDescribe(reassembled, 0, reassembled.Length);
        }
        return true;
    }

    private static int GetRepeatedHeaderLength(byte[] data, int firstHeader, int headerLength, int payloadOffset, int payloadLength) {
        // JPEG JUMBF continuations repeat the superbox header after their JP/instance/sequence prefix.
        // Retain support for the unprefixed fragments accepted by earlier OfficeIMO versions.
        if (headerLength == 0 || payloadLength < 8 + headerLength) return 0;
        for (int i = 0; i < headerLength; i++) if (data[firstHeader + i] != data[payloadOffset + 8 + i]) return 0;
        return headerLength;
    }

    private static bool TryReadDeclaredJumbfLength(byte[] data, int offset, int available, long maximum, out int length) {
        length = 0;
        if (available < 8 || !OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "jumb")) return false;
        uint value = OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false);
        if (value == 0) return false;
        if (value == 1) {
            if (available < 16) return false;
            ulong extended = OfficeProvenanceBinary.ReadUInt64(data, offset + 8, littleEndian: false);
            if (extended > (ulong)maximum || extended > int.MaxValue) return false;
            length = (int)extended;
            return length >= 46;
        }
        if (value > maximum || value > int.MaxValue) return false;
        length = (int)value;
        return length >= 38;
    }

    private static int GetJumbfHeaderLength(byte[] data, int offset, int available) {
        if (available < 8 || !OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "jumb")) return 0;
        return OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false) == 1 && available >= 16 ? 16 : 8;
    }

    private static bool HasC2paDescriptionPrefix(byte[] data, int offset, int available, int boxHeaderLength) {
        int descriptionOffset = offset + boxHeaderLength;
        if (boxHeaderLength is not (8 or 16) || available < boxHeaderLength + 8 ||
            !OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "jumb") ||
            !OfficeProvenanceBinary.MatchesAscii(data, descriptionOffset + 4, "jumd")) return false;
        uint descriptionLength32 = OfficeProvenanceBinary.ReadUInt32(data, descriptionOffset, littleEndian: false);
        int descriptionHeaderLength;
        ulong descriptionLength;
        if (descriptionLength32 == 1) {
            if (available < boxHeaderLength + 16) return false;
            descriptionHeaderLength = 16;
            descriptionLength = OfficeProvenanceBinary.ReadUInt64(data, descriptionOffset + 8, littleEndian: false);
        } else {
            if (descriptionLength32 == 0) return false;
            descriptionHeaderLength = 8;
            descriptionLength = descriptionLength32;
        }
        if (descriptionLength < (ulong)(descriptionHeaderLength + 22) ||
            available < boxHeaderLength + descriptionHeaderLength + 22) return false;
        byte[] uuid = { 0x63, 0x32, 0x70, 0x61, 0x00, 0x11, 0x00, 0x10, 0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71 };
        int descriptionPayloadOffset = descriptionOffset + descriptionHeaderLength;
        for (int index = 0; index < uuid.Length; index++) if (data[descriptionPayloadOffset + index] != uuid[index]) return false;
        int togglesOffset = descriptionPayloadOffset + uuid.Length;
        return (data[togglesOffset] & 0x02) != 0 &&
            OfficeProvenanceBinary.MatchesAscii(data, togglesOffset + 1, "c2pa") &&
            data[togglesOffset + 5] == 0;
    }

    internal static bool TryReadMarker(byte[] data, int start, out byte marker, out int payloadOffset, out int payloadLength, out int end) {
        marker = 0;
        payloadOffset = payloadLength = 0;
        end = start;
        if (start < 0 || start >= data.Length || data[start] != 0xFF) return false;
        int offset = start;
        while (offset < data.Length && data[offset] == 0xFF) offset++;
        if (offset >= data.Length) return false;
        marker = data[offset++];
        if (marker == 0x00) return false;
        if (marker == 0x01 || marker == 0xD8 || marker == 0xD9 || (marker >= 0xD0 && marker <= 0xD7)) {
            end = offset;
            return true;
        }
        if (data.Length - offset < 2) return false;
        int segmentLength = (data[offset] << 8) | data[offset + 1];
        if (segmentLength < 2 || segmentLength > data.Length - offset) return false;
        payloadOffset = offset + 2;
        payloadLength = segmentLength - 2;
        end = offset + segmentLength;
        return true;
    }

    private static int FindNextStart(byte[] data, int offset) {
        for (int index = Math.Max(0, offset); index + 1 < data.Length; index++) {
            if (data[index] == 0xFF && data[index + 1] == 0xD8) return index;
        }
        return -1;
    }

    private static int FindNextCompleteStart(byte[] data, int offset, int maximumEntries) {
        int lookaheadMarkers = 0;
        int candidate = FindNextStart(data, offset);
        while (candidate >= 0) {
            ReserveMarker(ref lookaheadMarkers, maximumEntries);
            if (TryFindCompleteImageEnd(data, candidate, ref lookaheadMarkers, maximumEntries, out _)) return candidate;
            candidate = FindNextStart(data, candidate + 2);
        }
        return -1;
    }

    private static bool TryFindCompleteImageEnd(
        byte[] data,
        int imageStart,
        ref int markerCount,
        int maximumEntries,
        out int imageEnd) {
        imageEnd = imageStart;
        int offset = imageStart + 2;
        while (offset < data.Length) {
            if (!TryReadMarker(data, offset, out byte marker, out _, out _, out int segmentEnd)) return false;
            ReserveMarker(ref markerCount, maximumEntries);
            if (marker == 0xD8) return false;
            if (marker == 0xD9) {
                imageEnd = segmentEnd;
                return true;
            }
            if (marker == 0xDA) return TryFindCompleteScanEnd(data, offset, ref markerCount, maximumEntries, out imageEnd);
            offset = segmentEnd;
        }
        return false;
    }

    private static bool TryFindCompleteScanEnd(
        byte[] data,
        int scanStart,
        ref int markerCount,
        int maximumEntries,
        out int imageEnd) {
        imageEnd = scanStart;
        if (!TryReadMarker(data, scanStart, out byte marker, out _, out _, out int offset) || marker != 0xDA) return false;
        while (offset < data.Length - 1) {
            if (data[offset] != 0xFF) { offset++; continue; }
            while (offset < data.Length && data[offset] == 0xFF) offset++;
            if (offset >= data.Length) return false;
            byte value = data[offset++];
            if (value == 0x00 || value == 0x01 || (value >= 0xD0 && value <= 0xD7)) continue;
            ReserveMarker(ref markerCount, maximumEntries);
            if (value == 0xD9) {
                imageEnd = offset;
                return true;
            }
            if (value == 0xD8 || data.Length - offset < 2) return false;
            int length = (data[offset] << 8) | data[offset + 1];
            if (length < 2 || length > data.Length - offset) return false;
            offset += length;
        }
        return false;
    }

    private static int FindEnd(byte[] data, int scanStart, ref int markerCount, int maximumEntries,
        List<(int Start, int End)>? comments = null) {
        if (!TryReadMarker(data, scanStart, out byte marker, out _, out _, out int offset) || marker != 0xDA) {
            throw new InvalidDataException("JPEG scan marker is invalid.");
        }
        while (offset < data.Length - 1) {
            if (data[offset] != 0xFF) { offset++; continue; }
            int markerOffset = offset;
            while (offset < data.Length && data[offset] == 0xFF) offset++;
            if (offset >= data.Length) break;
            byte value = data[offset++];
            if (value == 0x00 || value == 0x01 || (value >= 0xD0 && value <= 0xD7)) continue;
            ReserveMarker(ref markerCount, maximumEntries);
            if (value == 0xD9) return offset;
            if (value == 0xD8) throw new InvalidDataException($"Unexpected JPEG SOI marker in scan data at offset {markerOffset}.");
            if (data.Length - offset < 2) break;
            int length = (data[offset] << 8) | data[offset + 1];
            if (length < 2 || length > data.Length - offset) break;
            if (value == 0xFE) comments?.Add((offset - 2, offset + length));
            offset += length;
        }
        throw new InvalidDataException("JPEG scan does not contain an end marker.");
    }

    private static void ReserveMarker(ref int markerCount, int maximumEntries) {
        if (markerCount >= maximumEntries) {
            throw OfficeProvenanceLimitException.Create("MaxContainerEntries", maximumEntries, $"The JPEG exceeds the configured container entry limit of {maximumEntries}.");
        }
        markerCount++;
    }
}
