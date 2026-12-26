using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>The embedded manifest store of a file and the bytes its carrier occupies.</summary>
/// <remarks>
/// Finding the wrong bytes cannot produce a valid verdict: the content binding covers every byte outside the carrier, so
/// it only matches the file the store was signed for.
/// </remarks>
internal sealed class C2paCarrier {
    private const int MaximumCandidates = 4096;
    private const int MaximumPrefixLength = 256;
    private const int MaximumExpandedBytes = 256 * 1024 * 1024;

    private C2paCarrier(byte[] store, int offset, int length) {
        Store = store;
        Offset = offset;
        Length = length;
    }

    internal byte[] Store { get; }
    internal int Offset { get; }
    /// <summary>Zero when the carrier has no byte range of its own.</summary>
    internal int Length { get; }

    /// <summary>Returns the one store that belongs to the file itself. Without findings, a null result means there is none.</summary>
    internal static C2paCarrier? Find(byte[] data, OfficeProvenanceReport report, C2paFindings findings) {
        List<OfficeProvenanceEvidence> embedded = report.Evidence.Where(item => item.Carrier == OfficeProvenanceCarrierKind.C2paManifest).ToList();
        switch (report.Format) {
            case OfficeProvenanceAssetFormat.Pdf:
                List<(int, int, byte[])> embeddedStores = FindPdfStores(data);
                if (embeddedStores.Count == 0) ExplainMissingPdfStore(data, findings);
                return Select(embeddedStores, data, findings,
                    "The PDF contains more than one Content Credentials store. This verifier checks PDFs with a single one.");
            case OfficeProvenanceAssetFormat.Svg when embedded.Count == 1:
                CheckStructure(embedded[0], findings);
                List<(int, int, byte[])> stores = FindSvgStores(data);
                if (stores.Count == 0) findings.Unverified("manifest.unsupported", "The credential in this SVG file cannot be located exactly, so it was not checked.");
                return Select(stores, data, findings, "The SVG file contains more than one Content Credentials store.");
            case OfficeProvenanceAssetFormat.Html:
            case OfficeProvenanceAssetFormat.StructuredText:
            case OfficeProvenanceAssetFormat.UnstructuredText:
                if (embedded.Count > 0) {
                    findings.Unverified("manifest.unsupported", "This verifier does not check Content Credentials embedded in text and HTML files.");
                    return null;
                }
                break;
            case OfficeProvenanceAssetFormat.Unknown:
                findings.Unverified("manifest.unsupported", "This verifier does not check Content Credentials in this file format.");
                return null;
        }

        // Pictures after the first one in a JPEG file, and files inside a package, have credentials of their own.
        List<OfficeProvenanceEvidence> own = embedded.Where(item => report.Format switch {
            OfficeProvenanceAssetFormat.Jpeg => IsInFirstPicture(item),
            OfficeProvenanceAssetFormat.ZipPackage => item.Store != null,
            _ => true
        }).ToList();
        bool isMedia = report.Format is OfficeProvenanceAssetFormat.Avif or OfficeProvenanceAssetFormat.Heic or OfficeProvenanceAssetFormat.Mp4;
        if (isMedia && own.Count == 2 && own.All(item => item.IsStructurallyValid)) {
            findings.Unverified("manifest.unsupported", "The credential was updated in a second place in the file, which this verifier does not read.");
            return null;
        }
        if (own.Count > 1) {
            findings.Failure("manifest.multiple", "The file contains more than one Content Credentials store.");
            return null;
        }
        if (own.Count == 0) {
            if (embedded.Count > 0) {
                findings.Unverified("manifest.embeddedAsset", "Only pictures inside the file carry Content Credentials. Save such a picture to check it.");
            } else if (report.Evidence.Any(item => item.Carrier == OfficeProvenanceCarrierKind.C2paExternalManifest)) {
                findings.Unverified("manifest.inaccessible", "The Content Credentials are kept outside the file, and this verifier does not fetch them.");
            }
            return null;
        }
        OfficeProvenanceEvidence evidence = own[0];
        if (evidence.Store == null) {
            findings.Unverified("manifest.malformed", isMedia
                ? "The file has hashes for its content but no credential. It can be one part of a video that is split across files."
                : "The Content Credentials in this file cannot be read.");
            return null;
        }
        CheckStructure(evidence, findings);
        return report.Format == OfficeProvenanceAssetFormat.ZipPackage
            ? FromZip(data, evidence.Store.Store)
            : new C2paCarrier(evidence.Store.Store, evidence.Store.RegionOffset, evidence.Store.RegionLength);
    }

    /// <summary>Whether a credential in a JPEG file belongs to the file and not to a further picture in it.</summary>
    internal static bool IsInFirstPicture(OfficeProvenanceEvidence evidence) => evidence.Location.StartsWith("JPEG[0]/", StringComparison.Ordinal);

    /// <summary>The binding does not cover the carrier itself, so damage there has to be reported on its own.</summary>
    private static void CheckStructure(OfficeProvenanceEvidence evidence, C2paFindings findings) {
        if (evidence.IsStructurallyValid || evidence.Store?.IsInLastTiffDirectory == true) return;
        findings.Unverified("manifest.structure", "The file or the place that holds the Content Credentials is damaged.");
    }

    private static C2paCarrier? Select(List<(int Offset, int Length, byte[] Store)> stores, byte[] data, C2paFindings findings, string ambiguous) {
        if (stores.Count == 1) return new C2paCarrier(stores[0].Store, stores[0].Offset, stores[0].Length);
        if (stores.Count > 1) findings.Unverified("manifest.multiple", ambiguous);
        return null;
    }

    private static C2paCarrier FromZip(byte[] data, byte[] store) {
        C2paZipPackage? package = C2paZipPackage.TryRead(data);
        C2paZipEntry? entry = package?.Entries.First(item => item.IsStore);
        return entry is C2paZipEntry found && found.Length >= store.Length
            ? new C2paCarrier(store, found.Offset + found.Length - store.Length, store.Length)
            : new C2paCarrier(store, 0, 0);
    }

    /// <summary>
    /// Finds manifest stores that are the whole content of an uncompressed PDF stream, which is how they are embedded.
    /// A store inside a picture in the PDF does not start its stream and is left alone.
    /// </summary>
    private static List<(int Offset, int Length, byte[] Store)> FindPdfStores(byte[] data) {
        byte[] type = Encoding.ASCII.GetBytes("jumb"), keyword = Encoding.ASCII.GetBytes("stream"), end = Encoding.ASCII.GetBytes("endstream");
        var stores = new List<(int, int, byte[])>();
        int zeroStart = 0, zeroEnd = 0; // The last run of padding, so stores that end in the same one do not read it again.
        for (int found = IndexOf(data, type, 4); found >= 0; found = IndexOf(data, type, found + 1)) {
            int offset = found - 4, before = offset;
            if (before > 0 && data[before - 1] == '\n') before--;
            if (before > 0 && data[before - 1] == '\r') before--;
            if (before == offset || before < keyword.Length || !Matches(data, keyword, before - keyword.Length) ||
                !OfficeC2paManifestStore.TryOpenSuperbox(data, offset, data.Length - offset, out _, out string label, out _, out int storeEnd) ||
                label != "c2pa" || OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false) == 0) continue;
            if (storeEnd < zeroStart || storeEnd > zeroEnd) {
                zeroStart = zeroEnd = storeEnd;
                while (zeroEnd < data.Length && data[zeroEnd] == 0) zeroEnd++;
            }
            int regionEnd = zeroEnd;
            int after = regionEnd;
            if (after < data.Length && data[after] == '\r') after++;
            if (after < data.Length && data[after] == '\n') after++;
            if (!Matches(data, end, after)) continue;
            stores.Add((offset, regionEnd - offset, OfficeC2paStoreLocation.Copy(data, offset, regionEnd - offset)));
            if (stores.Count > 1) return stores;
        }
        return stores;
    }

    /// <summary>
    /// A PDF can name a credential whose stream is damaged or was compressed by another program. That is not the same as
    /// having none, so the name is looked up on its own, also in the compressed object streams of newer files.
    /// </summary>
    private static void ExplainMissingPdfStore(byte[] data, C2paFindings findings) {
        const string relationship = "/AFRelationship", manifest = "/C2PA_Manifest";
        byte[] keyword = Encoding.ASCII.GetBytes("stream"), closing = Encoding.ASCII.GetBytes("endstream");
        bool named = FindEntry(data, relationship, manifest, 0) >= 0;
        byte[] header = Encoding.ASCII.GetBytes(" obj"), filter = Encoding.ASCII.GetBytes("/Filter"), lengthName = Encoding.ASCII.GetBytes("/Length");
        bool encrypted = IndexOf(data, Encoding.ASCII.GetBytes("/Encrypt"), 0) >= 0;
        int remaining = MaximumExpandedBytes;
        // Every search goes on from where the last one ended, so repeated markers in a crafted file cost no extra time.
        int start = 0;
        for (int found = FindEntry(data, "/Type", "/ObjStm", 0); found >= 0 && !named; found = FindEntry(data, "/Type", "/ObjStm", start)) {
            int previous = start;
            start = IndexOf(data, keyword, found);
            if (start < 0) break;
            int dictionary = found;
            while (dictionary > previous && !Matches(data, header, dictionary)) dictionary--;
            // Without a filter the objects are plain text, which was searched already.
            bool filtered = false;
            int length = -1;
            for (; dictionary < start; dictionary++) {
                filtered |= Matches(data, filter, dictionary);
                if (length < 0 && Matches(data, lengthName, dictionary)) length = ReadDirectNumber(data, dictionary + lengthName.Length, start);
            }
            start += keyword.Length;
            if (!encrypted && !filtered) continue;
            if (start < data.Length && data[start] == '\r') start++;
            if (start < data.Length && data[start] == '\n') start++;
            // The keyword can also occur inside the compressed data. A length kept in another object is not looked up.
            int end = length >= 0 && length <= data.Length - start && IsStreamEnd(data, closing, start + length) ? start + length : IndexOf(data, closing, start);
            byte[]? expanded = end < 0 ? null : TryInflate(data, start, end, ref remaining);
            if (expanded == null) {
                findings.Unverified("manifest.unsupported", "Parts of this PDF are encrypted, damaged or stored in a way this verifier does not read, so it cannot tell whether the file has a credential.");
                return;
            }
            named = FindEntry(expanded, relationship, manifest, 0) >= 0;
        }
        if (named) findings.Unverified("manifest.unsupported", "The PDF refers to a credential that is damaged or stored in a way this verifier does not read.");
    }

    /// <summary>Reads the number behind a dictionary key, or returns -1 for anything else, such as a reference to another object.</summary>
    private static int ReadDirectNumber(byte[] data, int offset, int end) {
        int cursor = offset, digits = 0;
        long value = 0;
        while (cursor < end && data[cursor] <= ' ') cursor++;
        if (cursor == offset) return -1;
        for (; cursor < end && data[cursor] is >= (byte)'0' and <= (byte)'9' && digits < 10; cursor++, digits++) value = value * 10 + data[cursor] - '0';
        while (cursor < end && data[cursor] <= ' ') cursor++;
        return digits > 0 && value <= int.MaxValue && cursor < end && data[cursor] is (byte)'/' or (byte)'>' ? (int)value : -1;
    }

    private static bool IsStreamEnd(byte[] data, byte[] closing, int offset) {
        if (offset < data.Length && data[offset] == '\r') offset++;
        if (offset < data.Length && data[offset] == '\n') offset++;
        return Matches(data, closing, offset);
    }

    /// <summary>Expands a complete zlib stream, or returns null when it is cut off, damaged or something else.</summary>
    private static byte[]? TryInflate(byte[] data, int start, int end, ref int remaining) {
        // The line end in front of the closing keyword is not part of the stream, but not every program writes one.
        for (int trimmed = 0; trimmed <= 2 && end - trimmed > start; trimmed++) {
            if (trimmed > 0 && data[end - trimmed] is not ((byte)'\r' or (byte)'\n')) break;
            try {
                byte[] expanded = OfficeZlibCodec.Decompress(OfficeC2paStoreLocation.Copy(data, start, end - trimmed - start), remaining);
                remaining -= expanded.Length;
                return expanded;
            } catch (OfficeDecompressionSizeLimitException) {
                throw new C2paLimitException("The compressed objects of this PDF are too large to search for a credential.");
            } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException) {
                // Tried again without the line end.
            }
        }
        return null;
    }

    /// <summary>Finds a dictionary entry with this name as its value, rather than the same word in other text.</summary>
    private static int FindEntry(byte[] data, string key, string value, int offset) {
        byte[] name = Encoding.ASCII.GetBytes(key), expected = Encoding.ASCII.GetBytes(value);
        for (int found = IndexOf(data, expected, offset); found >= 0; found = IndexOf(data, expected, found + 1)) {
            int before = found, after = found + expected.Length;
            while (before > offset && data[before - 1] <= ' ') before--;
            if (Matches(data, name, before - name.Length) && (after == data.Length || data[after] is <= (byte)' ' or (byte)'/' or (byte)'>')) return found;
        }
        return -1;
    }

    /// <summary>Finds the Base64 text of <c>manifest</c> elements in the raw bytes of an SVG file, since the binding uses byte offsets.</summary>
    private static List<(int Offset, int Length, byte[] Store)> FindSvgStores(byte[] data) {
        byte[] name = Encoding.ASCII.GetBytes("manifest");
        var stores = new List<(int, int, byte[])>();
        int candidates = 0, next;
        for (int found = IndexOf(data, name, 1); found >= 0; found = IndexOf(data, name, next)) {
            next = found + name.Length;
            if (++candidates > MaximumCandidates) throw new C2paLimitException("The SVG file contains too many elements that could hold a credential.");
            // Only the name of an opening tag counts, not the same word in a namespace or another attribute.
            int open = found - 1;
            if (data[open] == ':') while (open > 0 && found - open < MaximumPrefixLength && data[open] is not ((byte)'<' or (byte)'>' or (byte)'"' or (byte)'\'' or (byte)'=' or <= (byte)' ')) open--;
            if (data[open] != '<' || next >= data.Length || data[next] is not ((byte)'>' or <= (byte)' ')) continue;
            int start = Array.IndexOf(data, (byte)'>', next) + 1, end = start == 0 ? -1 : Array.IndexOf(data, (byte)'<', start);
            if (end < 0) break;
            next = end;
            byte[] store;
            try {
                store = Convert.FromBase64String(Encoding.ASCII.GetString(data, start, end - start));
            } catch (FormatException) {
                continue;
            }
            if (OfficeC2paManifestStore.TryOpenSuperbox(store, 0, store.Length, out _, out string label, out _, out _) && label == "c2pa") {
                stores.Add((start, end - start, store));
            }
        }
        return stores;
    }

    private static bool Matches(byte[] data, byte[] expected, int offset) {
        if (offset < 0 || expected.Length > data.Length - offset) return false;
        for (int index = 0; index < expected.Length; index++) if (data[offset + index] != expected[index]) return false;
        return true;
    }

    private static int IndexOf(byte[] data, byte[] expected, int offset) {
        while (offset <= data.Length - expected.Length) {
            offset = Array.IndexOf(data, expected[0], offset, data.Length - expected.Length + 1 - offset);
            if (offset < 0) return -1;
            if (Matches(data, expected, offset)) return offset;
            offset++;
        }
        return -1;
    }
}
