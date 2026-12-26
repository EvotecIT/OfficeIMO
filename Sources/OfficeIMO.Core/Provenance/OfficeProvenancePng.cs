using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Provenance;

internal static class OfficeProvenancePng {
    private const int SignatureLength = 8;

    internal static void Inspect(byte[] data, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        Walk(data, options, context, output: null, removalOptions: null, changes: null, inspectedStructureValid: null);
    }

    internal static byte[] Remove(
        byte[] data,
        OfficeProvenanceRemovalOptions options,
        OfficeProvenanceReport before,
        List<OfficeProvenanceChange> changes,
        out bool reserialized) {
        reserialized = false;
        if (!options.RemoveC2paManifests && !options.RemoveAiSourceMetadata) {
            return OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        }
        using var output = new OfficeProvenanceBoundedMemoryStream(
            options.EffectiveMaxOutputBytes,
            EstimateRemovalOutputCapacity(data, options));
        output.Write(data, 0, SignatureLength);
        // Every carrier's validity includes the image structure, so any valid carrier in the
        // inspection of these same bytes proves it without decoding the scanlines again.
        bool inspectedStructureValid = before.Evidence.Any(evidence => evidence.IsStructurallyValid);
        reserialized = Walk(data, options.Limits, context: null, output, options, changes, inspectedStructureValid);
        return output.ToArray();
    }

    private static int EstimateRemovalOutputCapacity(byte[] data, OfficeProvenanceRemovalOptions options) {
        if (!options.RemoveC2paManifests || data.Length <= SignatureLength) return data.Length;
        int offset = SignatureLength;
        int c2paCount = 0;
        int c2paBytes = 0;
        while (offset <= data.Length - 12) {
            uint payloadValue = OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false);
            if (payloadValue > int.MaxValue) return data.Length;
            long totalValue = 12L + payloadValue;
            if (totalValue > data.Length - offset) return data.Length;
            int total = (int)totalValue;
            if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "caBX")) {
                c2paCount++;
                c2paBytes = total;
            }
            offset += total;
            if (OfficeProvenanceBinary.MatchesAscii(data, offset - total + 4, "IEND")) break;
        }
        return c2paCount == 1 ? Math.Max(0, data.Length - c2paBytes) : data.Length;
    }

    private static bool Walk(
        byte[] data,
        OfficeProvenanceOptions options,
        OfficeProvenanceContext? context,
        Stream? output,
        OfficeProvenanceRemovalOptions? removalOptions,
        List<OfficeProvenanceChange>? changes,
        bool? inspectedStructureValid) {
        bool reserialized = false;
        int c2paCount = CountC2paChunks(data, options, context, out int xmpCount, out int generatorCount,
            out Dictionary<int, KeyValuePair<string, string>> generatorTexts, out bool validChunkStructure);
        // Decoding only establishes carrier validity, so carrier-free images are never decoded.
        bool validStructure = inspectedStructureValid ?? (
            (c2paCount != 0 || xmpCount != 0 || generatorCount != 0) && validChunkStructure && ValidateDecodedPayload(data, options, context!));
        int offset = SignatureLength;
        bool foundEnd = false;
        bool foundHeader = false;
        bool foundImageData = false;
        int chunkCount = 0;
        while (offset < data.Length) {
            if (++chunkCount > options.MaxContainerEntries) {
                throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "PNG exceeds the configured chunk-entry limit.");
            }
            if (data.Length - offset < 12) throw new InvalidDataException("PNG contains a truncated chunk.");
            uint payloadValue = OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false);
            if (payloadValue > int.MaxValue || payloadValue > options.MaxManifestBytes && OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "caBX")) {
                throw OfficeProvenanceLimitException.Create("MaxManifestBytes", options.MaxManifestBytes, "PNG provenance chunk exceeds the configured manifest limit.");
            }
            int payloadLength = checked((int)payloadValue);
            long totalValue = 12L + payloadLength;
            if (totalValue > data.Length - offset) throw new InvalidDataException("PNG chunk length exceeds the remaining asset.");
            int total = (int)totalValue;
            string type = System.Text.Encoding.ASCII.GetString(data, offset + 4, 4);
            bool isC2pa = type == "caBX";
            if (isC2pa) {
                bool valid = c2paCount == 1 && validStructure && foundHeader && !foundImageData && HasValidCrc(data, offset, payloadLength) &&
                    OfficeC2paManifestStore.IsValid(
                        data, offset + 8, payloadLength, options.MaxManifestBytes, options.MaxContainerEntries, out _);
                string location = $"PNG/caBX@{offset}";
                context?.Add(new OfficeProvenanceEvidence(OfficeProvenanceCarrierKind.C2paManifest, location, valid, payloadLength)
                    .WithManifest(valid ? OfficeC2paManifestStore.TryDescribe(data, offset + 8, payloadLength) : null)
                    .WithStore(OfficeC2paStoreLocation.Create(options, data, offset + 8, payloadLength, offset, total)));
                bool remove = output != null && removalOptions != null && changes != null && removalOptions.RemoveC2paManifests &&
                    (valid || !removalOptions.RequireStructurallyValidCarrier);
                if (remove) changes!.Add(new OfficeProvenanceChange(OfficeProvenanceCarrierKind.C2paManifest, location, total));
                else output?.Write(data, offset, total);
            } else if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "iTXt") &&
                TryGetXmpPacket(data, offset + 8, payloadLength, options, out int packetOffset, out int packetLength, out bool fieldsValid)) {
                bool carrierValid = xmpCount == 1 && validStructure && fieldsValid && HasValidCrc(data, offset, payloadLength);
                byte[] packet = new byte[packetLength];
                Buffer.BlockCopy(data, packetOffset, packet, 0, packetLength);
                string location = $"PNG/iTXt-XMP@{offset}";
                if (context != null) OfficeProvenanceXmp.Inspect(packet, options, context, location, carrierValid);
                if (output != null && removalOptions != null && changes != null &&
                    (carrierValid || !removalOptions.RequireStructurallyValidCarrier) &&
                    OfficeProvenanceXmp.TryRemoveAiDeclarations(packet, removalOptions, location, changes, out byte[] cleaned)) {
                    int prefixLength = packetOffset - (offset + 8);
                    byte[] rewrittenPayload = new byte[prefixLength + cleaned.Length];
                    Buffer.BlockCopy(data, offset + 8, rewrittenPayload, 0, prefixLength);
                    Buffer.BlockCopy(cleaned, 0, rewrittenPayload, prefixLength, cleaned.Length);
                    WriteChunk(output, "iTXt", rewrittenPayload);
                    reserialized = true;
                } else {
                    output?.Write(data, offset, total);
                }
            } else if (type == "eXIf" && payloadLength > 8) {
                byte[] tiff = new byte[payloadLength];
                Buffer.BlockCopy(data, offset + 8, tiff, 0, payloadLength);
                string location = $"PNG/eXIf@{offset}";
                bool valid = validStructure && foundHeader && HasValidCrc(data, offset, payloadLength);
                if (context != null) {
                    OfficeProvenanceTiff.InspectGeneratorFields(tiff, options, context, location, valid, decodingAlreadyCharged: true);
                }
                if (output != null && removalOptions != null && changes != null &&
                    OfficeProvenanceTiff.TryRemoveGeneratorFields(tiff, removalOptions, location, changes, valid, out byte[] cleaned)) {
                    WriteChunk(output, "eXIf", cleaned);
                    reserialized = true;
                } else {
                    output?.Write(data, offset, total);
                }
            } else if (generatorTexts.TryGetValue(offset, out KeyValuePair<string, string> generatorText)) {
                // Text chunks are ancillary and position-independent, so dropping one leaves the image and every other chunk intact.
                bool valid = validStructure && foundHeader && HasValidCrc(data, offset, payloadLength);
                string location = $"PNG/{type}-{generatorText.Key}@{offset}";
                context?.Add(new OfficeProvenanceEvidence(
                    OfficeProvenanceCarrierKind.AiGeneratorMetadata,
                    location,
                    valid,
                    payloadLength,
                    generatorText.Value,
                    OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia));
                bool remove = output != null && removalOptions != null && changes != null && removalOptions.RemoveAiSourceMetadata &&
                    (valid || !removalOptions.RequireStructurallyValidCarrier);
                if (remove) changes!.Add(new OfficeProvenanceChange(OfficeProvenanceCarrierKind.AiGeneratorMetadata, location, total));
                else output?.Write(data, offset, total);
            } else {
                output?.Write(data, offset, total);
            }
            if (type == "IHDR") {
                foundHeader = true;
            }
            else if (type == "IDAT") foundImageData = true;
            offset += total;
            if (type == "IEND") { foundEnd = true; break; }
        }
        if (!foundEnd) throw new InvalidDataException("PNG does not contain an IEND chunk.");
        if (offset < data.Length) output?.Write(data, offset, data.Length - offset);
        return reserialized;
    }

    private static int CountC2paChunks(
        byte[] data,
        OfficeProvenanceOptions options,
        OfficeProvenanceContext? context,
        out int xmpCount,
        out int generatorCount,
        out Dictionary<int, KeyValuePair<string, string>> generatorTexts,
        out bool validStructure) {
        int offset = SignatureLength;
        int chunkCount = 0;
        int c2paCount = 0;
        xmpCount = 0;
        generatorCount = 0;
        generatorTexts = new Dictionary<int, KeyValuePair<string, string>>();
        long inflatedTextBytes = 0;
        int headerCount = 0;
        bool validLeadingHeader = false;
        bool validEnd = false;
        bool allChunksHaveValidCrc = true;
        bool foundEnd = false;
        bool foundImageData = false;
        bool imageDataSequenceEnded = false;
        bool imageDataIsContiguous = true;
        bool allChunkTypesValid = true;
        bool hasUnknownCriticalChunk = false;
        int paletteCount = 0;
        bool paletteIsValid = true;
        byte headerBitDepth = 0;
        byte headerColorType = byte.MaxValue;
        while (offset < data.Length) {
            if (++chunkCount > options.MaxContainerEntries) {
                throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "PNG exceeds the configured chunk-entry limit.");
            }
            if (data.Length - offset < 12) throw new InvalidDataException("PNG contains a truncated chunk.");
            uint payloadValue = OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false);
            if (payloadValue > int.MaxValue) throw new InvalidDataException("PNG chunk length exceeds the supported asset bounds.");
            int payloadLength = (int)payloadValue;
            long totalValue = 12L + payloadLength;
            if (totalValue > data.Length - offset) throw new InvalidDataException("PNG chunk length exceeds the remaining asset.");
            allChunksHaveValidCrc &= HasValidCrc(data, offset, payloadLength);
            allChunkTypesValid &= IsValidChunkType(data, offset + 4);
            hasUnknownCriticalChunk |= IsCriticalChunk(data[offset + 4]) &&
                !IsKnownCriticalChunk(data, offset + 4);
            if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "caBX")) c2paCount++;
            if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "iTXt") &&
                HasXmpKeyword(data, offset + 8, payloadLength)) xmpCount++;
            if (TryGetAiGeneratorKeyword(data, offset + 4, offset + 8, payloadLength, out string? settings)) {
                generatorTexts.Add(offset, new KeyValuePair<string, string>(settings!, settings!));
                generatorCount++;
            } else if (TryGetAiGeneratorLabel(
                data, offset + 4, offset + 8, payloadLength, options, context, ref inflatedTextBytes, out KeyValuePair<string, string> label)) {
                generatorTexts.Add(offset, label);
                generatorCount++;
            } else if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "eXIf") && HasExifGeneratorFields(data, offset + 8, payloadLength, options, context)) {
                generatorCount++;
            }
            if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "IHDR")) {
                headerCount++;
                validLeadingHeader = headerCount == 1 && offset == SignatureLength && payloadLength == 13 &&
                    HasValidCrc(data, offset, payloadLength) && IsValidHeader(data, offset + 8);
                if (payloadLength == 13) {
                    headerBitDepth = data[offset + 16];
                    headerColorType = data[offset + 17];
                }
            }
            if (OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "PLTE")) {
                paletteCount++;
                int maximumPaletteLength = headerColorType == 3 && headerBitDepth <= 8
                    ? 3 * (1 << headerBitDepth)
                    : 768;
                paletteIsValid &= headerCount == 1 && !foundImageData && paletteCount == 1 &&
                    headerColorType is not (0 or 4) && payloadLength >= 3 && payloadLength <= maximumPaletteLength &&
                    payloadLength % 3 == 0;
            }
            bool isImageData = OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "IDAT");
            if (isImageData) {
                if (imageDataSequenceEnded) imageDataIsContiguous = false;
                foundImageData = true;
            } else if (foundImageData) {
                imageDataSequenceEnded = true;
            }
            bool isEnd = OfficeProvenanceBinary.MatchesAscii(data, offset + 4, "IEND");
            if (isEnd) validEnd = payloadLength == 0 && HasValidCrc(data, offset, payloadLength) &&
                offset + (int)totalValue == data.Length;
            offset += (int)totalValue;
            if (isEnd) { foundEnd = true; break; }
        }
        if (!foundEnd) throw new InvalidDataException("PNG does not contain an IEND chunk.");
        bool requiredPalettePresent = headerColorType != 3 || paletteCount == 1;
        validStructure = headerCount == 1 && validLeadingHeader && requiredPalettePresent && paletteIsValid &&
            foundImageData && imageDataIsContiguous && validEnd && allChunksHaveValidCrc &&
            allChunkTypesValid && !hasUnknownCriticalChunk;
        return c2paCount;
    }

    private static bool ValidateDecodedPayload(byte[] data, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        // The container check is part of the budget calculation; an image whose decode cannot be bounded is not decoded.
        // Malformed structure is rejected by the chunk pre-pass before this point, so a container that preserves a
        // malformed nested image never discards a charge already made here.
        // Text chunks are inflated during container validation, so the decoded text draws from the same budget and
        // compressed text is never inflated past what remains of it.
        long remainingBytes = Math.Max(0, options.MaxExpandedContainerBytes - context.ExpandedInspectionBytes);
        bool budgeted = OfficePngReader.TryGetProvenanceDecodeBudget(
            data, options.CancellationToken, options.MaxContainerEntries, remainingBytes, out long decodedBytes, out long textBytes,
            out OfficePngContainerValidation containerValidation);
        const string limitMessage = "PNG decoding exceeds the configured expanded-byte limit.";
        if (textBytes > remainingBytes) throw OfficeProvenanceLimitException.Create("MaxExpandedContainerBytes", null, limitMessage);
        context.ReserveExpandedBytes(textBytes, limitMessage);
        if (!budgeted) return false;
        context.ReserveExpandedBytes(decodedBytes, limitMessage);
        // The container was just validated within the budget; the scanline check reuses that instead of inflating text again.
        return OfficePngReader.TryValidateDecodedPayload(data, options.CancellationToken, containerValidation: containerValidation);
    }

    private static bool IsValidChunkType(byte[] data, int offset) {
        for (int index = 0; index < 4; index++) {
            byte value = data[offset + index];
            if (!((value >= (byte)'A' && value <= (byte)'Z') ||
                  (value >= (byte)'a' && value <= (byte)'z'))) return false;
        }
        return data[offset + 2] >= (byte)'A' && data[offset + 2] <= (byte)'Z';
    }

    private static bool IsCriticalChunk(byte firstTypeByte) =>
        firstTypeByte >= (byte)'A' && firstTypeByte <= (byte)'Z';

    private static bool IsKnownCriticalChunk(byte[] data, int offset) =>
        OfficeProvenanceBinary.MatchesAscii(data, offset, "IHDR") ||
        OfficeProvenanceBinary.MatchesAscii(data, offset, "PLTE") ||
        OfficeProvenanceBinary.MatchesAscii(data, offset, "IDAT") ||
        OfficeProvenanceBinary.MatchesAscii(data, offset, "IEND");

    private static bool IsValidHeader(byte[] data, int payloadOffset) {
        uint width = OfficeProvenanceBinary.ReadUInt32(data, payloadOffset, littleEndian: false);
        uint height = OfficeProvenanceBinary.ReadUInt32(data, payloadOffset + 4, littleEndian: false);
        byte bitDepth = data[payloadOffset + 8];
        byte colorType = data[payloadOffset + 9];
        bool validBitDepth = colorType switch {
            0 => bitDepth is 1 or 2 or 4 or 8 or 16,
            2 => bitDepth is 8 or 16,
            3 => bitDepth is 1 or 2 or 4 or 8,
            4 or 6 => bitDepth is 8 or 16,
            _ => false
        };
        return width != 0 && height != 0 && validBitDepth &&
            data[payloadOffset + 10] == 0 &&
            data[payloadOffset + 11] == 0 &&
            data[payloadOffset + 12] is 0 or 1;
    }

    /// <summary>
    /// Text-chunk keywords that AI image tools use for their generation settings: <c>parameters</c> (Stable Diffusion web UIs),
    /// <c>prompt</c> and <c>workflow</c> (ComfyUI graphs), and <c>invokeai_metadata</c>, <c>invokeai_graph</c> and <c>sd-metadata</c>
    /// (InvokeAI). PNG keywords are case-sensitive, so only these exact spellings match.
    /// </summary>
    private static readonly string[] AiGeneratorKeywords = {
        "parameters", "prompt", "workflow", "invokeai_metadata", "invokeai_graph", "sd-metadata"
    };

    /// <summary>Only an EXIF block that holds AI generator fields is a carrier, so an ordinary eXIf chunk does not cause a decode.</summary>
    private static bool HasExifGeneratorFields(
        byte[] data, int payloadOffset, int payloadLength, OfficeProvenanceOptions options, OfficeProvenanceContext? context) {
        if (payloadLength <= 8) return false;
        byte[] tiff = new byte[payloadLength];
        Buffer.BlockCopy(data, payloadOffset, tiff, 0, payloadLength);
        return OfficeProvenanceTiff.HasGeneratorFields(tiff, options, context);
    }

    private static bool TryGetAiGeneratorKeyword(byte[] data, int typeOffset, int payloadOffset, int payloadLength, out string? keyword) {
        keyword = null;
        if (!OfficeProvenanceBinary.MatchesAscii(data, typeOffset, "tEXt") &&
            !OfficeProvenanceBinary.MatchesAscii(data, typeOffset, "zTXt") &&
            !OfficeProvenanceBinary.MatchesAscii(data, typeOffset, "iTXt")) return false;
        foreach (string candidate in AiGeneratorKeywords) {
            if (payloadLength > candidate.Length &&
                OfficeProvenanceBinary.MatchesAscii(data, payloadOffset, candidate) &&
                data[payloadOffset + candidate.Length] == 0) {
                keyword = candidate;
                return true;
            }
        }
        return false;
    }

    /// <summary>Predefined PNG keywords, other than <c>Software</c>, whose text can be nothing but an AI label.</summary>
    private static readonly string[] LabelKeywords = { "Software", "Comment", "Description", "Source", "Author" };

    /// <summary>
    /// Reads the <c>Software</c>, <c>Comment</c>, <c>Description</c>, <c>Source</c> and <c>Author</c> text chunks for an AI product
    /// or generation settings. <paramref name="label"/> holds the keyword and what the text declares.
    /// </summary>
    private static bool TryGetAiGeneratorLabel(
        byte[] data,
        int typeOffset,
        int payloadOffset,
        int payloadLength,
        OfficeProvenanceOptions options,
        OfficeProvenanceContext? context,
        ref long inflatedBytes,
        out KeyValuePair<string, string> label) {
        label = default;
        bool compressed = OfficeProvenanceBinary.MatchesAscii(data, typeOffset, "zTXt");
        bool international = OfficeProvenanceBinary.MatchesAscii(data, typeOffset, "iTXt");
        if (!compressed && !international && !OfficeProvenanceBinary.MatchesAscii(data, typeOffset, "tEXt")) return false;
        string? keyword = Array.Find(LabelKeywords, candidate => payloadLength > candidate.Length &&
            OfficeProvenanceBinary.MatchesAscii(data, payloadOffset, candidate) && data[payloadOffset + candidate.Length] == 0);
        if (keyword == null) return false;
        int end = payloadOffset + payloadLength;
        int cursor = payloadOffset + keyword.Length + 1;
        if (compressed) {
            if (cursor >= end || data[cursor++] != 0) return false;
        } else if (international) {
            if (end - cursor < 2 || data[cursor] > 1 || data[cursor + 1] != 0) return false;
            compressed = data[cursor] == 1;
            cursor += 2;
            for (int field = 0; field < 2; field++) {
                int terminator = Array.IndexOf(data, (byte)0, cursor, end - cursor);
                if (terminator < 0) return false;
                cursor = terminator + 1;
            }
        }
        string? text;
        if (compressed) {
            byte[]? inflated = InflateText(data, cursor, end - cursor, options, context, ref inflatedBytes);
            if (inflated == null) return false;
            text = OfficeProvenanceAiGenerators.DecodeText(inflated, 0, inflated.Length);
        } else {
            // Removal always follows an inspection with the same limits, so its rereads are covered by this charge.
            context?.ReserveExpandedBytes(end - cursor, "PNG text exceeds the configured expanded-byte limit.");
            text = OfficeProvenanceAiGenerators.DecodeText(data, cursor, end - cursor);
        }
        string? value = keyword != "Software" ? OfficeProvenanceAiGenerators.DescribeLabel(text, keyword)
            : OfficeProvenanceAiGenerators.TryMatch(text, out string product) ? product : null;
        if (value == null) return false;
        label = new KeyValuePair<string, string>(keyword, value);
        return true;
    }

    /// <summary>
    /// Inflates one text chunk within the expanded-byte budget. Text over the size the PNG reader accepts, and damaged streams,
    /// return null; both are charged at the limit because the decoder does not report how far it got.
    /// </summary>
    private static byte[]? InflateText(
        byte[] data, int offset, int length, OfficeProvenanceOptions options, OfficeProvenanceContext? context, ref long inflatedBytes) {
        const string limitMessage = "PNG text exceeds the configured expanded-byte limit.";
        long remaining = Math.Max(0, options.MaxExpandedContainerBytes - (context?.ExpandedInspectionBytes ?? inflatedBytes));
        int maximum = (int)Math.Min(OfficePngContainerValidator.MaximumPngTextBytes, Math.Max(1L, remaining));
        byte[]? text = null;
        long charge = maximum;
        try {
            var compressed = new byte[length];
            Buffer.BlockCopy(data, offset, compressed, 0, length);
            text = OfficeZlibCodec.Decompress(compressed, maximum, cancellationToken: options.CancellationToken);
            charge = text.Length;
        } catch (OfficeDecompressionSizeLimitException) {
            if (maximum < OfficePngContainerValidator.MaximumPngTextBytes) charge = remaining + 1L;
        } catch (Exception exception) when (exception is ArgumentException or FormatException or InvalidDataException or NotSupportedException or OverflowException) {
        }
        if (charge > remaining) throw OfficeProvenanceLimitException.Create("MaxExpandedContainerBytes", options.MaxExpandedContainerBytes, limitMessage);
        context?.ReserveExpandedBytes(charge, limitMessage);
        inflatedBytes += charge;
        return text;
    }

    private static bool HasXmpKeyword(byte[] data, int payloadOffset, int payloadLength) {
        const string keyword = "XML:com.adobe.xmp";
        return payloadLength > keyword.Length &&
            OfficeProvenanceBinary.MatchesAscii(data, payloadOffset, keyword) &&
            data[payloadOffset + keyword.Length] == 0;
    }

    private static bool TryGetXmpPacket(
        byte[] data,
        int payloadOffset,
        int payloadLength,
        OfficeProvenanceOptions options,
        out int packetOffset,
        out int packetLength,
        out bool fieldsValid) {
        packetOffset = packetLength = 0;
        fieldsValid = false;
        const string keyword = "XML:com.adobe.xmp";
        if (payloadLength < keyword.Length + 5 || !OfficeProvenanceBinary.MatchesAscii(data, payloadOffset, keyword) ||
            data[payloadOffset + keyword.Length] != 0) return false;
        int cursor = payloadOffset + keyword.Length + 1;
        int end = payloadOffset + payloadLength;
        if (cursor + 2 > end || data[cursor++] != 0 || data[cursor++] != 0) return false;
        int languageStart = cursor;
        int terminator = Array.IndexOf(data, (byte)0, cursor, end - cursor);
        if (terminator < 0) return false;
        bool languageValid = IsValidLanguageTag(data, languageStart, terminator);
        cursor = terminator + 1;
        int translatedKeywordStart = cursor;
        terminator = Array.IndexOf(data, (byte)0, cursor, end - cursor);
        if (terminator < 0) return false;
        bool translatedKeywordValid = IsValidUtf8(data, translatedKeywordStart, terminator - translatedKeywordStart);
        cursor = terminator + 1;
        packetOffset = cursor;
        packetLength = end - cursor;
        if (packetLength > options.MaxManifestBytes) {
            throw OfficeProvenanceLimitException.Create("MaxManifestBytes", options.MaxManifestBytes, "PNG XMP packet exceeds the configured manifest limit.");
        }
        fieldsValid = languageValid && translatedKeywordValid && IsValidUtf8(data, packetOffset, packetLength);
        return packetLength > 0;
    }

    private static bool IsValidLanguageTag(byte[] data, int start, int end) {
        if (start == end) return true;
        int subtagLength = 0;
        for (int index = start; index < end; index++) {
            byte value = data[index];
            if (value == (byte)'-') {
                if (subtagLength is < 1 or > 8) return false;
                subtagLength = 0;
                continue;
            }
            if ((value < (byte)'A' || value > (byte)'Z') &&
                (value < (byte)'a' || value > (byte)'z') &&
                (value < (byte)'0' || value > (byte)'9')) return false;
            subtagLength++;
        }
        return subtagLength is >= 1 and <= 8;
    }

    private static bool IsValidUtf8(byte[] data, int offset, int count) {
        try {
            _ = new System.Text.UTF8Encoding(false, true).GetCharCount(data, offset, count);
            return true;
        } catch (System.Text.DecoderFallbackException) {
            return false;
        }
    }

    private static void WriteChunk(Stream output, string type, byte[] payload) {
        byte[] header = new byte[8];
        OfficeProvenanceBinary.WriteUInt32(header, 0, (uint)payload.Length, littleEndian: false);
        System.Text.Encoding.ASCII.GetBytes(type).CopyTo(header, 4);
        output.Write(header, 0, header.Length);
        output.Write(payload, 0, payload.Length);
        uint crc = ComputeCrc(header, 4, 4, payload);
        byte[] trailer = new byte[4];
        OfficeProvenanceBinary.WriteUInt32(trailer, 0, crc, littleEndian: false);
        output.Write(trailer, 0, trailer.Length);
    }

    private static uint ComputeCrc(byte[] header, int offset, int count, byte[] payload) {
        uint crc = OfficeCrc32.Append(OfficeCrc32.Begin(), header, offset, count);
        crc = OfficeCrc32.Append(crc, payload, 0, payload.Length);
        return OfficeCrc32.Complete(crc);
    }

    private static bool HasValidCrc(byte[] data, int chunkOffset, int payloadLength) {
        uint expected = OfficeProvenanceBinary.ReadUInt32(data, chunkOffset + 8 + payloadLength, littleEndian: false);
        return OfficeCrc32.Compute(data, chunkOffset + 4, payloadLength + 4) == expected;
    }
}
