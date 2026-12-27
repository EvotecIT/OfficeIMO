namespace OfficeIMO.Pdf;

internal static partial class PdfIncrementalUpdater {
    // DER object identifiers of the digests that a seed value dictionary can name.
    private static readonly (string Name, byte[] Identifier)[] SeedValueDigests = {
        ("SHA1", new byte[] { 0x2B, 0x0E, 0x03, 0x02, 0x1A }),
        ("SHA256", new byte[] { 0x60, 0x86, 0x48, 0x01, 0x65, 0x03, 0x04, 0x02, 0x01 }),
        ("SHA384", new byte[] { 0x60, 0x86, 0x48, 0x01, 0x65, 0x03, 0x04, 0x02, 0x02 }),
        ("SHA512", new byte[] { 0x60, 0x86, 0x48, 0x01, 0x65, 0x03, 0x04, 0x02, 0x03 }),
        ("RIPEMD160", new byte[] { 0x2B, 0x24, 0x03, 0x02, 0x01 })
    };

    /// <summary>Reads the digests that the field filled by a prepared signature requires. Null when it leaves the choice open.</summary>
    private static IReadOnlyList<string>? ReadRequiredDigests(Dictionary<int, PdfIndirectObject> objects, int signatureObjectNumber) {
        foreach (PdfIndirectObject item in objects.Values) {
            if (item.Value is PdfDictionary field && field.Items.TryGetValue("V", out PdfObject? value) &&
                value is PdfReference reference && reference.ObjectNumber == signatureObjectNumber &&
                field.Items.TryGetValue("SV", out PdfObject? seedObject) && ResolveDictionary(objects, seedObject) is PdfDictionary seed) {
                return ReadRequiredDigests(objects, seed);
            }
        }
        return null;
    }

    private static IReadOnlyList<string>? ReadRequiredDigests(Dictionary<int, PdfIndirectObject> objects, PdfDictionary seed) {
        if (((ReadWholeNumber(objects, seed, "Ff") ?? 0) & 0x40) == 0) return null;
        IReadOnlyList<string> digests = ReadTextEntries(objects, seed, "DigestMethod") ??
            throw new NotSupportedException("The signature field requires digest methods that cannot be read, which is not supported.");
        return digests.Count == 0 ? null : digests;
    }

    /// <summary>Refuses a finished signature whose digest is not one that the signature field requires.</summary>
    private static void EnsureRequiredDigest(byte[] signature, IReadOnlyList<string>? required) {
        if (required is null) return;
        string? digest = ReadSignerDigest(signature);
        if (digest is not null && required.Contains(digest, StringComparer.Ordinal)) return;
        throw new NotSupportedException("The signature field requires the digest " + string.Join(" or ", required) +
            (digest is null ? ", and the digest of the signature cannot be read." : ", and the signature uses " + digest + "."));
    }

    /// <summary>Reads the digest of the only signer in a CMS signature. Null when the signature has another form.</summary>
    private static string? ReadSignerDigest(byte[] signature) {
        var position = new DerCursor(signature, 0, signature.Length);
        // ContentInfo { contentType, [0] SignedData { version, digestAlgorithms, encapContentInfo, [0] certificates?, [1] crls?, signerInfos } }
        if (!position.Enter(0x30) || !position.Skip(0x06) || !position.Enter(0xA0) || !position.Enter(0x30) ||
            !position.Skip(0x02) || !position.Skip(0x31) || !position.Skip(0x30)) return null;
        position.Skip(0xA0);
        position.Skip(0xA1);
        // SignerInfo { version, signer identifier, digestAlgorithm { algorithm, parameters? }, ... }
        if (!position.Enter(0x31)) return null;
        DerCursor signers = position;
        if (!signers.Skip(0x30) || !signers.IsAtEnd || !position.Enter(0x30) || !position.Skip(0x02) ||
            !position.Skip(0x30) && !position.Skip(0x80) || !position.Enter(0x30) || !position.Enter(0x06)) return null;
        ReadOnlySpan<byte> identifier = position.Remaining;
        foreach ((string name, byte[] known) in SeedValueDigests) {
            if (identifier.SequenceEqual(known)) return name;
        }
        return "another algorithm";
    }

    /// <summary>Walks the elements of a DER value without reading past the element it is in.</summary>
    private struct DerCursor {
        private readonly byte[] _data;
        private int _offset;
        private int _end;

        internal DerCursor(byte[] data, int offset, int end) { _data = data; _offset = offset; _end = end; }

        internal bool IsAtEnd => _offset == _end;
        internal ReadOnlySpan<byte> Remaining => _data.AsSpan(_offset, _end - _offset);

        /// <summary>Moves into the next element when it has the tag.</summary>
        internal bool Enter(byte tag) {
            if (!TryRead(tag, out int start, out int end)) return false;
            _offset = start;
            _end = end;
            return true;
        }

        /// <summary>Moves past the next element when it has the tag.</summary>
        internal bool Skip(byte tag) {
            if (!TryRead(tag, out _, out int end)) return false;
            _offset = end;
            return true;
        }

        private bool TryRead(byte tag, out int start, out int end) {
            start = end = 0;
            if (_end - _offset < 2 || _data[_offset] != tag) return false;
            int length = _data[_offset + 1];
            start = _offset + 2;
            if (length >= 0x80) {
                int count = length & 0x7F;
                if (count is 0 or > 3 || _end - start < count) return false;
                length = 0;
                for (int index = 0; index < count; index++) length = (length << 8) | _data[start++];
            }
            end = start + length;
            return end <= _end;
        }
    }
}
