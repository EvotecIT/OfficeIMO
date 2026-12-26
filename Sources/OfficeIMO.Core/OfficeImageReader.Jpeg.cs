using OfficeIMO.Core.Internal;

using OfficeIMO.Drawing;

namespace OfficeIMO;

public static partial class OfficeImageReader {
    private const string JpegXmpIdentifier = "http://ns.adobe.com/xap/1.0/\0";

    private static bool TryReadJpeg(byte[] data, out OfficeImageInfo info) =>
        TryReadJpeg(data, CancellationToken.None, out info);

    private static bool TryReadJpeg(byte[] data, CancellationToken cancellationToken, out OfficeImageInfo info) {
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        if (data.Length < 4 || data[0] != 0xFF || data[1] != 0xD8) {
            return false;
        }

        double dpiX = 96.0;
        double dpiY = 96.0;
        int offset = 2;

        while (offset < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            if (data[offset] != 0xFF) {
                return false;
            }

            OfficeJpegReader.SkipFillBytes(
                new OfficeByteView(data), ref offset, cancellationToken);

            if (offset >= data.Length) {
                break;
            }

            byte marker = data[offset++];
            if (marker == 0xD9 || marker == 0xDA) {
                return false;
            }
            if (marker == 0x01) {
                continue;
            }
            if (marker == 0x00 || marker == 0xD8 || (marker >= 0xD0 && marker <= 0xD7)) {
                return false;
            }

            if (offset + 2 > data.Length) {
                return false;
            }

            int segmentLength = ReadUInt16BigEndian(data, offset);
            if (segmentLength < 2 || offset + segmentLength > data.Length) {
                return false;
            }

            int segmentStart = offset + 2;
            int segmentDataLength = segmentLength - 2;

            if (marker == 0xE0 && HasJpegSegmentPrefix(data, segmentStart, segmentDataLength, "JFIF\0")) {
                if (TryReadJfifSegment(
                    data,
                    segmentStart,
                    segmentDataLength,
                    out byte units,
                    out int xDensity,
                    out int yDensity)) {
                    if (xDensity > 0 && yDensity > 0) {
                        if (units == 1) {
                            dpiX = xDensity;
                            dpiY = yDensity;
                        } else if (units == 2) {
                            dpiX = xDensity * 2.54;
                            dpiY = yDensity * 2.54;
                        }
                    }
                }
            }

            if (IsStartOfFrame(marker)) {
                if (!TryReadJpegFrameHeader(
                    data,
                    segmentStart,
                    segmentDataLength,
                    out int width,
                    out int height)) {
                    return false;
                }
                info = new OfficeImageInfo(OfficeImageFormat.Jpeg, width, height, dpiX, dpiY) {
                    JpegComponentCount = data[segmentStart + 5],
                    JpegSampleBits = data[segmentStart]
                };
                return true;
            }

            offset += segmentLength;
        }

        return false;
    }

    private static bool TryReadJpegFrameHeader(
        byte[] data,
        int segmentStart,
        int segmentDataLength,
        out int width,
        out int height) {
        width = 0;
        height = 0;
        if (segmentDataLength < 9) return false;

        int componentCount = data[segmentStart + 5];
        if (componentCount == 0 || segmentDataLength != 6 + (componentCount * 3)) return false;
        if (data[segmentStart] == 0) return false;

        height = ReadUInt16BigEndian(data, segmentStart + 1);
        width = ReadUInt16BigEndian(data, segmentStart + 3);
        return width > 0 && height > 0;
    }

    internal static bool IsStartOfFrame(byte marker) =>
        marker is 0xC0 or 0xC1 or 0xC2 or 0xC3 or 0xC5 or 0xC6 or 0xC7 or 0xC9 or 0xCA or 0xCB or 0xCD or 0xCE or 0xCF;

    /// <summary>
    /// Checks that the main picture is complete. Phones store a video, a gain map or private blocks after its end marker, and not all of
    /// them are listed in the file. Readers that only show the picture pass <paramref name="allowAppendedData"/>, others need the exact file.
    /// </summary>
    internal static bool HasCompleteJpegPayload(
        byte[] data,
        CancellationToken cancellationToken,
        bool requireManagedFrame,
        bool validateMetadata,
        bool allowAppendedData = false) {
        long remainingPixels = OfficeRasterGuards.MaxPixels;
        return HasCompleteJpegPayload(data, 0, data.Length, cancellationToken,
            requireManagedFrame, validateMetadata, allowMultiPicture: true, decodeImages: false, ref remainingPixels, allowAppendedData);
    }

    private static bool HasCompleteJpegContent(byte[] data, CancellationToken cancellationToken) {
        long remainingPixels = OfficeRasterGuards.MaxPixels;
        return HasCompleteJpegPayload(data, 0, data.Length, cancellationToken,
            requireManagedFrame: false, validateMetadata: true, allowMultiPicture: true, decodeImages: true, ref remainingPixels);
    }

    private static bool HasCompleteJpegPayload(
        byte[] data, int imageStart, int imageEnd, CancellationToken cancellationToken,
        bool requireManagedFrame, bool validateMetadata, bool allowMultiPicture, bool decodeImages, ref long remainingPixels,
        bool allowAppendedData = false) {
        cancellationToken.ThrowIfCancellationRequested();
        if (imageEnd - imageStart < 12 || data[imageStart] != 0xFF || data[imageStart + 1] != 0xD8) return false;
        bool hasFrame = false;
        bool hasScan = false;
        bool currentScanHasEntropyData = false;
        bool inScan = false;
        bool seenExif = false;
        bool seenJfif = false;
        bool seenXmp = false;
        bool declaresVideo = false;
        int mpfStart = 0;
        int mpfLength = 0;
        byte[][]? iccSegments = null;
        int offset = imageStart + 2;
        while (offset < imageEnd) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (inScan && data[offset] != 0xFF) {
                currentScanHasEntropyData = true;
                offset++;
                continue;
            }
            if (data[offset] != 0xFF) return false;
            OfficeJpegReader.SkipFillBytes(
                new OfficeByteView(data).Slice(0, imageEnd), ref offset, cancellationToken);
            if (offset >= imageEnd) return false;

            byte marker = data[offset++];
            if (inScan) {
                if (marker == 0x00) {
                    currentScanHasEntropyData = true;
                    continue;
                }
                if (marker >= 0xD0 && marker <= 0xD7) continue;
                if (!currentScanHasEntropyData) return false;
                inScan = false;
            }

            if (marker == 0xD9) {
                if (!hasFrame || !hasScan || validateMetadata && !HasValidJpegIccProfile(iccSegments, cancellationToken)) return false;
                if (decodeImages && !OfficeJpegCodec.TryDecode(new OfficeByteView(data).Slice(imageStart, offset - imageStart),
                    cancellationToken, data.LongLength - (offset - imageStart), out _)) return false;
                if (allowAppendedData || allowMultiPicture && declaresVideo) return true;
                bool complete = mpfStart == 0 || !allowMultiPicture
                    ? offset == imageEnd
                    : HasCompleteMultiPictureJpeg(data, mpfStart, mpfLength, offset, imageEnd,
                        cancellationToken, requireManagedFrame, validateMetadata, decodeImages, ref remainingPixels);
                return complete;
            }
            if (marker == 0x01) continue;
            if (marker == 0x00 || marker == 0xD8 || (marker >= 0xD0 && marker <= 0xD7) || offset + 2 > imageEnd) {
                return false;
            }

            int segmentLength = ReadUInt16BigEndian(data, offset);
            if (segmentLength < 2 || offset + segmentLength > imageEnd) return false;
            int segmentStart = offset + 2;
            int segmentDataLength = segmentLength - 2;
            if (IsStartOfFrame(marker)) {
                if (hasFrame || requireManagedFrame && marker is not (0xC0 or 0xC1 or 0xC2 or 0xC3 or 0xC9 or 0xCA or 0xCB) ||
                    !TryReadJpegFrameHeader(data, segmentStart, segmentDataLength, out int width, out int height) ||
                    requireManagedFrame && !OfficeJpegReader.IsSupportedRgbaFrameHeader(
                        data, segmentStart, segmentDataLength, marker)) return false;
                if (decodeImages) {
                    long pixels = (long)width * height;
                    if (pixels > remainingPixels) return false;
                    remainingPixels -= pixels;
                }
                hasFrame = true;
            } else if (marker == 0xE0 && HasJpegSegmentPrefix(
                data,
                segmentStart,
                segmentDataLength,
                "JFIF\0")) {
                if (validateMetadata && (seenJfif || hasFrame || !TryReadJfifSegment(
                    data,
                    segmentStart,
                    segmentDataLength,
                    out _,
                    out _,
                    out _))) return false;
                seenJfif = true;
            } else if (marker == 0xE1 && HasJpegSegmentPrefix(data, segmentStart, segmentDataLength, "Exif\0\0")) {
                if (validateMetadata && (seenExif || !OfficeTiffStructureValidator.TryValidateExif(
                    data,
                    segmentStart + 6,
                    segmentDataLength - 6))) {
                    return false;
                }
                seenExif = true;
            } else if (marker == 0xE1 && HasJpegSegmentPrefix(
                data,
                segmentStart,
                segmentDataLength,
                JpegXmpIdentifier)) {
                int packetOffset = segmentStart + JpegXmpIdentifier.Length;
                int packetLength = segmentDataLength - JpegXmpIdentifier.Length;
                if (validateMetadata && (seenXmp || !OfficeXmpPacketValidator.TryValidate(
                    data,
                    packetOffset,
                    packetLength))) {
                    return false;
                }
                seenXmp = true;
                declaresVideo = DeclaresAppendedVideo(data, packetOffset, packetLength);
            } else if (marker == 0xE2 && HasJpegSegmentPrefix(
                data,
                segmentStart,
                segmentDataLength,
                "ICC_PROFILE\0")) {
                if (!validateMetadata) {
                    offset += segmentLength;
                    continue;
                }
                if (segmentDataLength <= 14) return false;
                int sequence = data[segmentStart + 12];
                int segmentCount = data[segmentStart + 13];
                if (sequence <= 0 || segmentCount <= 0 || sequence > segmentCount) return false;
                if (iccSegments == null) {
                    iccSegments = new byte[segmentCount][];
                } else if (iccSegments.Length != segmentCount) {
                    return false;
                }
                if (iccSegments[sequence - 1] != null) return false;
                int profilePartLength = segmentDataLength - 14;
                var profilePart = new byte[profilePartLength];
                Buffer.BlockCopy(data, segmentStart + 14, profilePart, 0, profilePartLength);
                iccSegments[sequence - 1] = profilePart;
            } else if (marker == 0xE2 && HasJpegSegmentPrefix(data, segmentStart, segmentDataLength, "MPF\0")) {
                if (!allowAppendedData && (mpfStart != 0 || !OfficeTiffStructureValidator.TryValidate(
                    data, segmentStart + 4, segmentDataLength - 4, cancellationToken))) return false;
                mpfStart = segmentStart + 4;
                mpfLength = segmentDataLength - 4;
            } else if (marker == 0xDA) {
                if (!hasFrame || segmentDataLength < 6) return false;
                int componentCount = data[segmentStart];
                if (componentCount == 0 || segmentDataLength != 4 + (componentCount * 2)) return false;
                hasScan = true;
                currentScanHasEntropyData = false;
                inScan = true;
            }

            offset += segmentLength;
        }
        return false;
    }

    // Motion photos say in their XMP that a video follows the picture: MotionPhoto, or MicroVideo in older files.
    private static bool DeclaresAppendedVideo(byte[] data, int offset, int length) {
        ReadOnlySpan<byte> packet = data.AsSpan(offset, length);
        return HasFlag(packet, "MotionPhoto") || HasFlag(packet, "MicroVideo");

        static bool HasFlag(ReadOnlySpan<byte> packet, string name) {
            byte[] key = System.Text.Encoding.ASCII.GetBytes(name);
            for (int at = packet.IndexOf(key); at >= 0; at = packet.IndexOf(key)) {
                packet = packet.Slice(at + key.Length);
                if (packet.Length > 2 && (packet[0] == '=' && packet[1] is (byte)'"' or (byte)'\'' && packet[2] == '1' ||
                    packet[0] == '>' && packet[1] == '1')) return true;
            }
            return false;
        }
    }

    private static bool HasJpegSegmentPrefix(
        byte[] data,
        int offset,
        int count,
        string prefix) {
        if (count < prefix.Length) return false;
        for (int index = 0; index < prefix.Length; index++) {
            if (data[offset + index] != (byte)prefix[index]) return false;
        }
        return true;
    }

    private static bool TryReadJfifSegment(
        byte[] data,
        int offset,
        int length,
        out byte units,
        out int xDensity,
        out int yDensity) {
        units = 0;
        xDensity = 0;
        yDensity = 0;
        if (length < 14 || data[offset + 5] != 1 || data[offset + 6] > 2) return false;
        units = data[offset + 7];
        xDensity = ReadUInt16BigEndian(data, offset + 8);
        yDensity = ReadUInt16BigEndian(data, offset + 10);
        int thumbnailWidth = data[offset + 12];
        int thumbnailHeight = data[offset + 13];
        long expectedLength = 14L + 3L * thumbnailWidth * thumbnailHeight;
        return units <= 2 && xDensity > 0 && yDensity > 0 && expectedLength == length;
    }

    private static bool HasValidJpegIccProfile(
        byte[][]? segments,
        CancellationToken cancellationToken) {
        if (segments == null) return true;
        int profileLength = 0;
        for (int index = 0; index < segments.Length; index++) {
            byte[]? segment = segments[index];
            if (segment == null || segment.Length > OfficeRasterGuards.MaxEncodedBytes - profileLength) {
                return false;
            }
            profileLength += segment.Length;
        }
        var profile = new byte[profileLength];
        int offset = 0;
        for (int index = 0; index < segments.Length; index++) {
            byte[] segment = segments[index];
            int sourceOffset = 0;
            while (sourceOffset < segment.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(64 * 1024, segment.Length - sourceOffset);
                Buffer.BlockCopy(segment, sourceOffset, profile, offset, count);
                sourceOffset += count;
                offset += count;
            }
        }
        return OfficeIccProfileValidator.TryValidate(profile, 0, profile.Length);
    }
}
