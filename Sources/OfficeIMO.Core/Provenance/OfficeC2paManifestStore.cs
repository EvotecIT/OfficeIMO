namespace OfficeIMO.Provenance;

internal static partial class OfficeC2paManifestStore {
    private static readonly byte[] ManifestStoreUuid = {
        0x63, 0x32, 0x70, 0x61, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    private static readonly byte[] StandardManifestUuid = {
        0x63, 0x32, 0x6D, 0x61, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    /// <summary>An older type for standard manifests: readers accept it, writers no longer use it.</summary>
    private static readonly byte[] LegacyManifestUuid = {
        0x63, 0x32, 0x6D, 0x64, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    private static readonly byte[] UpdateManifestUuid = {
        0x63, 0x32, 0x75, 0x6D, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    private static readonly byte[] ClaimUuid = {
        0x63, 0x32, 0x63, 0x6C, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    private static readonly byte[] AssertionStoreUuid = {
        0x63, 0x32, 0x61, 0x73, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    private static readonly byte[] ClaimSignatureUuid = {
        0x63, 0x32, 0x63, 0x73, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };
    private static readonly byte[] DataBoxStoreUuid = {
        0x63, 0x32, 0x64, 0x62, 0x00, 0x11, 0x00, 0x10,
        0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71
    };

    internal static bool IsValid(
        byte[] data,
        int offset,
        int availableLength,
        long maximumBytes,
        int maximumEntries,
        out int storeLength) {
        storeLength = 0;
        int visitedBoxes = 0;
        if (offset < 0 || availableLength < 0 || offset > data.Length - availableLength) return false;
        if (availableLength > maximumBytes) {
            throw OfficeProvenanceLimitException.Create("MaxManifestBytes", null, "C2PA manifest store exceeds the configured manifest limit.");
        }
        if (availableLength < 38) return false;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength || declaredLength > int.MaxValue) {
            return false;
        }

        int totalLength = (int)declaredLength;
        int childOffset = offset + headerLength;
        int childAvailable = totalLength - headerLength;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        if (!TryReadBox(data, childOffset, childAvailable, out int childHeaderLength, out ulong childLength, out string childType) ||
            childType != "jumd" || childLength < (ulong)(childHeaderLength + 22) || childLength > (ulong)childAvailable) {
            return false;
        }

        int payloadOffset = childOffset + childHeaderLength;
        if (!Matches(data, payloadOffset, ManifestStoreUuid)) return false;
        int togglesOffset = payloadOffset + ManifestStoreUuid.Length;
        int descriptionEnd = childOffset + (int)childLength;
        if (!TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out string storeLabel) ||
            storeLabel != "c2pa") {
            return false;
        }

        int storeEnd = offset + totalLength;
        int nextChildOffset = childOffset + (int)childLength;
        bool hasManifest = false;
        var manifestLabels = new HashSet<string>(StringComparer.Ordinal);
        while (nextChildOffset < storeEnd) {
            if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
            int remaining = storeEnd - nextChildOffset;
            if (!TryReadBox(data, nextChildOffset, remaining, out _, out ulong nextChildLength, out string nextChildType) ||
                nextChildLength > int.MaxValue) {
                return false;
            }
            if (nextChildType != "jumb" || !IsManifestSuperbox(
                data, nextChildOffset, (int)nextChildLength, ref visitedBoxes, maximumEntries, out string manifestLabel) ||
                !manifestLabels.Add(manifestLabel)) return false;
            hasManifest = true;
            nextChildOffset += (int)nextChildLength;
        }
        if (nextChildOffset != storeEnd || !hasManifest) return false;

        storeLength = totalLength;
        return true;
    }

    private static bool IsManifestSuperbox(
        byte[] data,
        int offset,
        int availableLength,
        ref int visitedBoxes,
        int maximumEntries,
        out string manifestLabel) {
        manifestLabel = string.Empty;
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        int descriptionAvailable = availableLength - headerLength;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        if (!TryReadBox(data, descriptionOffset, descriptionAvailable, out int descriptionHeaderLength,
            out ulong descriptionLength, out string descriptionType) || descriptionType != "jumd" ||
            descriptionLength < (ulong)(descriptionHeaderLength + 18)) return false;
        int payloadOffset = descriptionOffset + descriptionHeaderLength;
        if (!Matches(data, payloadOffset, StandardManifestUuid) && !Matches(data, payloadOffset, LegacyManifestUuid) &&
            !Matches(data, payloadOffset, UpdateManifestUuid)) return false;
        int togglesOffset = payloadOffset + StandardManifestUuid.Length;
        int descriptionEnd = descriptionOffset + (int)descriptionLength;
        if (!TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out manifestLabel)) return false;

        int manifestEnd = offset + availableLength;
        int cursor = descriptionEnd;
        int requiredChild = 0;
        bool hasDataBoxStore = false;
        var childLabels = new HashSet<string>(StringComparer.Ordinal);
        while (cursor < manifestEnd) {
            if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
            int remaining = manifestEnd - cursor;
            if (!TryReadBox(data, cursor, remaining, out _, out ulong childLength, out string childType) ||
                childLength > int.MaxValue) return false;
            if (childType != "jumb" ||
                !TryReadSuperboxLabel(data, cursor, (int)childLength, out string childLabel) ||
                !childLabels.Add(childLabel)) return false;
            if (childType == "jumb" && HasDescriptionUuid(data, cursor, (int)childLength, AssertionStoreUuid)) {
                if (requiredChild != 0) return false;
                if (!IsAssertionStoreSuperbox(data, cursor, (int)childLength, ref visitedBoxes, maximumEntries)) return false;
                requiredChild = 1;
            } else if (childType == "jumb" && HasDescriptionUuid(data, cursor, (int)childLength, ClaimUuid)) {
                if (requiredChild != 1) return false;
                if (!IsClaimSuperbox(data, cursor, (int)childLength, ref visitedBoxes, maximumEntries)) return false;
                requiredChild = 2;
            } else if (childType == "jumb" && HasDescriptionUuid(data, cursor, (int)childLength, ClaimSignatureUuid)) {
                if (requiredChild != 2) return false;
                if (!IsClaimSignatureSuperbox(data, cursor, (int)childLength, ref visitedBoxes, maximumEntries)) return false;
                requiredChild = 3;
            } else if (childType == "jumb" && HasDescriptionUuid(data, cursor, (int)childLength, DataBoxStoreUuid)) {
                if (requiredChild != 3 || hasDataBoxStore) return false;
                if (!IsExtensionSuperbox(
                    data, cursor, (int)childLength, ref visitedBoxes, maximumEntries, "c2pa.databoxes", "cbor")) return false;
                hasDataBoxStore = true;
            } else if (childType != "jumb" || !IsExtensionSuperbox(
                data, cursor, (int)childLength, ref visitedBoxes, maximumEntries, expectedLabel: null, requiredChildType: null)) {
                // C2PA permits private and future extension superboxes, but not arbitrary raw
                // content or padding boxes as direct manifest children.
                return false;
            }
            cursor += (int)childLength;
        }
        return cursor == manifestEnd && requiredChild == 3;
    }

    private static bool TryReadSuperboxLabel(byte[] data, int offset, int availableLength, out string label) {
        label = string.Empty;
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        if (!TryReadBox(data, descriptionOffset, availableLength - headerLength, out int descriptionHeaderLength,
                out ulong descriptionLength, out string descriptionType) || descriptionType != "jumd" ||
            descriptionLength < (ulong)(descriptionHeaderLength + 18)) return false;
        int togglesOffset = descriptionOffset + descriptionHeaderLength + 16;
        int descriptionEnd = descriptionOffset + (int)descriptionLength;
        return TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out label);
    }

    private static bool IsExtensionSuperbox(
        byte[] data,
        int offset,
        int availableLength,
        ref int visitedBoxes,
        int maximumEntries,
        string? expectedLabel,
        string? requiredChildType) {
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries) ||
            !TryReadBox(data, descriptionOffset, availableLength - headerLength, out int descriptionHeaderLength,
                out ulong descriptionLength, out string descriptionType) || descriptionType != "jumd" ||
            descriptionLength < (ulong)(descriptionHeaderLength + 18)) return false;
        int togglesOffset = descriptionOffset + descriptionHeaderLength + 16;
        int descriptionEnd = descriptionOffset + (int)descriptionLength;
        if (!TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out string label) ||
            expectedLabel != null && label != expectedLabel) return false;

        int cursor = descriptionEnd;
        int end = offset + availableLength;
        bool hasContent = false;
        while (cursor < end) {
            if (!TryReserveBox(ref visitedBoxes, maximumEntries) ||
                !TryReadBox(data, cursor, end - cursor, out _, out ulong childLength, out string childType) ||
                childLength > int.MaxValue) return false;
            if (requiredChildType != null && childType != requiredChildType) return false;
            hasContent = true;
            cursor += (int)childLength;
        }
        return cursor == end && hasContent;
    }

    private static bool IsAssertionStoreSuperbox(
        byte[] data,
        int offset,
        int availableLength,
        ref int visitedBoxes,
        int maximumEntries) {
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        if (!TryReadBox(data, descriptionOffset, availableLength - headerLength, out int descriptionHeaderLength,
            out ulong descriptionLength, out string descriptionType) || descriptionType != "jumd" ||
            descriptionLength < (ulong)(descriptionHeaderLength + AssertionStoreUuid.Length + 2)) return false;
        int payloadOffset = descriptionOffset + descriptionHeaderLength;
        if (!Matches(data, payloadOffset, AssertionStoreUuid)) return false;
        int togglesOffset = payloadOffset + AssertionStoreUuid.Length;
        int descriptionEnd = descriptionOffset + (int)descriptionLength;
        if (!TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out string assertionStoreLabel) ||
            assertionStoreLabel != "c2pa.assertions") {
            return false;
        }

        int storeEnd = offset + availableLength;
        int cursor = descriptionEnd;
        bool hasAssertion = false;
        var assertionLabels = new HashSet<string>(StringComparer.Ordinal);
        while (cursor < storeEnd) {
            if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
            int remaining = storeEnd - cursor;
            if (!TryReadBox(data, cursor, remaining, out int childHeaderLength, out ulong childLength, out string childType) ||
                childType != "jumb" || childLength > int.MaxValue) return false;
            int childDescriptionOffset = cursor + childHeaderLength;
            if (!TryReserveBox(ref visitedBoxes, maximumEntries) ||
                !TryReadBox(data, childDescriptionOffset, (int)childLength - childHeaderLength, out int childDescriptionHeaderLength,
                    out ulong childDescriptionLength, out string childDescriptionType) || childDescriptionType != "jumd" ||
                childDescriptionLength < (ulong)(childDescriptionHeaderLength + 18)) return false;
            int childTogglesOffset = childDescriptionOffset + childDescriptionHeaderLength + 16;
            int childDescriptionEnd = childDescriptionOffset + (int)childDescriptionLength;
            if (!TryReadDescriptionFields(data, childTogglesOffset, childDescriptionEnd, out string assertionLabel) ||
                !assertionLabels.Add(assertionLabel)) return false;
            int contentOffset = childDescriptionEnd;
            int contentAvailable = cursor + (int)childLength - contentOffset;
            if (contentAvailable < 8 || !TryReserveBox(ref visitedBoxes, maximumEntries) ||
                !TryReadBox(data, contentOffset, contentAvailable, out int contentHeaderLength, out ulong contentLength, out string contentType) ||
                !IsAssertionContentType(contentType) ||
                contentType == "uuid" && contentLength <= (ulong)(contentHeaderLength + 16) ||
                contentLength <= (ulong)contentHeaderLength) return false;
            if (contentType == "bfdb") {
                // Embedded-file assertions contain a description followed by a binary data box.
                // Bounds and box budgets apply to both; a lone descriptor is not a complete assertion.
                int binaryOffset = contentOffset + (int)contentLength;
                int binaryAvailable = contentAvailable - (int)contentLength;
                if (!TryReserveBox(ref visitedBoxes, maximumEntries) ||
                    !TryReadBox(data, binaryOffset, binaryAvailable, out int binaryHeaderLength,
                        out ulong binaryLength, out string binaryType) || binaryType != "bidb" ||
                    binaryLength <= (ulong)binaryHeaderLength || binaryLength != (ulong)binaryAvailable) return false;
            } else if (contentType == "bidb" || contentLength != (ulong)contentAvailable) return false;
            hasAssertion = true;
            cursor += (int)childLength;
        }
        return cursor == storeEnd && hasAssertion;
    }

    private static bool IsAssertionContentType(string contentType) =>
        contentType is "cbor" or "json" or "bfdb" or "bidb" or "uuid" or "xml ";

    private static bool HasDescriptionUuid(byte[] data, int offset, int availableLength, byte[] uuid) {
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        return TryReadBox(data, descriptionOffset, availableLength - headerLength, out int descriptionHeaderLength,
            out ulong descriptionLength, out string descriptionType) && descriptionType == "jumd" &&
            descriptionLength >= (ulong)(descriptionHeaderLength + uuid.Length) &&
            Matches(data, descriptionOffset + descriptionHeaderLength, uuid);
    }

    private static bool IsClaimSuperbox(
        byte[] data,
        int offset,
        int availableLength,
        ref int visitedBoxes,
        int maximumEntries) {
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        if (!TryReadBox(data, descriptionOffset, availableLength - headerLength, out int descriptionHeaderLength,
            out ulong descriptionLength, out string descriptionType) || descriptionType != "jumd" ||
            descriptionLength < (ulong)(descriptionHeaderLength + ClaimUuid.Length + 2)) return false;
        int payloadOffset = descriptionOffset + descriptionHeaderLength;
        if (!Matches(data, payloadOffset, ClaimUuid)) return false;
        int togglesOffset = payloadOffset + ClaimUuid.Length;
        int descriptionEnd = descriptionOffset + (int)descriptionLength;
        if (!TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out string label)) return false;
        if (label != "c2pa.claim" && label != "c2pa.claim.v2") return false;
        int contentOffset = descriptionEnd;
        int contentAvailable = offset + availableLength - contentOffset;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        return TryReadBox(data, contentOffset, contentAvailable, out int contentHeaderLength,
            out ulong contentLength, out string contentType) && contentType == "cbor" &&
            contentLength > (ulong)contentHeaderLength && contentLength == (ulong)contentAvailable;
    }

    private static bool IsClaimSignatureSuperbox(
        byte[] data,
        int offset,
        int availableLength,
        ref int visitedBoxes,
        int maximumEntries) {
        if (!TryReadBox(data, offset, availableLength, out int headerLength, out ulong declaredLength, out string type) ||
            type != "jumb" || declaredLength != (ulong)availableLength) return false;
        int descriptionOffset = offset + headerLength;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        if (!TryReadBox(data, descriptionOffset, availableLength - headerLength, out int descriptionHeaderLength,
            out ulong descriptionLength, out string descriptionType) || descriptionType != "jumd" ||
            descriptionLength < (ulong)(descriptionHeaderLength + ClaimSignatureUuid.Length + 2)) return false;
        int payloadOffset = descriptionOffset + descriptionHeaderLength;
        if (!Matches(data, payloadOffset, ClaimSignatureUuid)) return false;
        int togglesOffset = payloadOffset + ClaimSignatureUuid.Length;
        int descriptionEnd = descriptionOffset + (int)descriptionLength;
        if (!TryReadDescriptionFields(data, togglesOffset, descriptionEnd, out string signatureLabel) ||
            signatureLabel != "c2pa.signature") {
            return false;
        }
        int contentOffset = descriptionEnd;
        int contentAvailable = offset + availableLength - contentOffset;
        if (!TryReserveBox(ref visitedBoxes, maximumEntries)) return false;
        return TryReadBox(data, contentOffset, contentAvailable, out int contentHeaderLength,
            out ulong contentLength, out string contentType) && contentType == "cbor" &&
            contentLength > (ulong)contentHeaderLength && contentLength == (ulong)contentAvailable;
    }

    private static bool TryReserveBox(ref int visitedBoxes, int maximumEntries) {
        if (visitedBoxes >= maximumEntries) {
            throw OfficeProvenanceLimitException.Create("MaxContainerEntries", maximumEntries, "C2PA manifest store exceeds the configured container-entry limit.");
        }
        visitedBoxes++;
        return true;
    }

    private static bool TryReadDescriptionFields(
        byte[] data,
        int togglesOffset,
        int descriptionEnd,
        out string label) {
        label = string.Empty;
        if (togglesOffset < 0 || togglesOffset >= descriptionEnd || descriptionEnd > data.Length) return false;
        byte toggles = data[togglesOffset];
        if ((toggles & 0xE0) != 0 || (toggles & 0x03) != 0x03) return false;
        int labelOffset = togglesOffset + 1;
        if (labelOffset >= descriptionEnd || data[labelOffset] == 0) return false;
        int terminator = Array.IndexOf(data, (byte)0, labelOffset, descriptionEnd - labelOffset);
        if (terminator < 0) return false;
        try {
            label = OfficeProvenanceBinary.DecodeUtf8(data, labelOffset, terminator - labelOffset);
        } catch (System.Text.DecoderFallbackException) {
            return false;
        }
        if (!IsValidC2paLabel(label)) return false;
        int cursor = terminator + 1;
        if ((toggles & 0x04) != 0) cursor += 4;
        if ((toggles & 0x08) != 0) cursor += 32;
        if ((toggles & 0x10) != 0) {
            // C2PA's private description field is a standard c2sh salt box (16 or 32 bytes).
            int available = descriptionEnd - cursor;
            if (!TryReadBox(data, cursor, available, out int header, out ulong length, out string type) ||
                header != 8 || type != "c2sh" || length != (ulong)available || length is not (24 or 40)) return false;
            cursor = descriptionEnd;
        }
        return cursor == descriptionEnd;
    }

    private static bool IsValidC2paLabel(string label) {
        for (int index = 0; index < label.Length; index++) {
            int scalar;
            char current = label[index];
            if (char.IsHighSurrogate(current)) {
                if (index + 1 >= label.Length || !char.IsLowSurrogate(label[index + 1])) return false;
                scalar = char.ConvertToUtf32(current, label[++index]);
            } else {
                if (char.IsLowSurrogate(current)) return false;
                scalar = current;
            }
            if (scalar <= 0x1F || scalar is >= 0x7F and <= 0x9F ||
                scalar is '/' or ';' or '?' or '#' or 0xFEFF or 0xFFFF) return false;
        }
        return true;
    }

    internal static bool TryReadBox(
        byte[] data,
        int offset,
        int availableLength,
        out int headerLength,
        out ulong declaredLength,
        out string type) {
        headerLength = 0;
        declaredLength = 0;
        type = string.Empty;
        if (availableLength < 8 || offset < 0 || offset > data.Length - availableLength) return false;
        uint length32 = OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false);
        type = System.Text.Encoding.ASCII.GetString(data, offset + 4, 4);
        if (length32 == 1) {
            if (availableLength < 16) return false;
            declaredLength = OfficeProvenanceBinary.ReadUInt64(data, offset + 8, littleEndian: false);
            headerLength = 16;
        } else if (length32 == 0) {
            declaredLength = (ulong)availableLength;
            headerLength = 8;
        } else {
            declaredLength = length32;
            headerLength = 8;
        }
        return declaredLength >= (ulong)headerLength && declaredLength <= (ulong)availableLength;
    }

    private static bool Matches(byte[] data, int offset, byte[] expected) {
        if (offset < 0 || expected.Length > data.Length - offset) return false;
        for (int index = 0; index < expected.Length; index++) {
            if (data[offset + index] != expected[index]) return false;
        }
        return true;
    }
}
