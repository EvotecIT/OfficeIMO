using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>The embedded manifest store of a file and the bytes its carrier occupies.</summary>
/// <remarks>
/// Finding the wrong bytes cannot produce a valid verdict: the content binding covers every byte outside the carrier, so
/// it only matches the file the store was signed for.
/// </remarks>
internal sealed class C2paCarrier {
    // The box that carries Content Credentials in HEIC, AVIF and MP4 files.
    private static readonly byte[] IsoMediaUuid = { 0xD8, 0xFE, 0xC3, 0xD6, 0x1B, 0x0E, 0x48, 0x3C, 0x92, 0x97, 0x58, 0x28, 0x87, 0x7E, 0xC4, 0x81 };
    private const int MaximumCandidates = 4096;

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
                return Select(FindPdfStores(data), data, findings,
                    "The PDF contains more than one Content Credentials store. This verifier checks PDFs with a single one.");
            case OfficeProvenanceAssetFormat.Svg when embedded.Count == 1:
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
                if (IndexOf(data, IsoMediaUuid, 0) >= 0 || !IsIsoMedia(data)) {
                    findings.Unverified("manifest.unsupported", "This verifier does not check Content Credentials in this file format.");
                }
                return null;
        }

        // Pictures after the first one in a JPEG file, and files inside a package, have credentials of their own.
        List<OfficeProvenanceEvidence> own = embedded.Where(item => report.Format switch {
            OfficeProvenanceAssetFormat.Jpeg => item.Location.StartsWith("JPEG[0]/", StringComparison.Ordinal),
            OfficeProvenanceAssetFormat.ZipPackage => item.Store != null,
            _ => true
        }).ToList();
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
            findings.Failure("manifest.malformed", "The Content Credentials in this file cannot be read.");
            return null;
        }
        return report.Format == OfficeProvenanceAssetFormat.ZipPackage
            ? FromZip(data, evidence.Store.Store)
            : new C2paCarrier(evidence.Store.Store, evidence.Store.RegionOffset, evidence.Store.RegionLength);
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

    private static bool IsIsoMedia(byte[] data) => OfficeProvenanceBinary.MatchesAscii(data, 4, "ftyp");

    /// <summary>
    /// Finds manifest stores that are the whole content of an uncompressed PDF stream, which is how they are embedded.
    /// A store inside a picture in the PDF does not start its stream and is left alone.
    /// </summary>
    private static List<(int Offset, int Length, byte[] Store)> FindPdfStores(byte[] data) {
        byte[] type = Encoding.ASCII.GetBytes("jumb"), keyword = Encoding.ASCII.GetBytes("stream"), end = Encoding.ASCII.GetBytes("endstream");
        var stores = new List<(int, int, byte[])>();
        for (int found = IndexOf(data, type, 4); found >= 0; found = IndexOf(data, type, found + 1)) {
            int offset = found - 4, before = offset;
            if (before > 0 && data[before - 1] == '\n') before--;
            if (before > 0 && data[before - 1] == '\r') before--;
            if (before == offset || before < keyword.Length || !Matches(data, keyword, before - keyword.Length) ||
                !OfficeC2paManifestStore.TryOpenSuperbox(data, offset, data.Length - offset, out _, out string label, out _, out int storeEnd) ||
                label != "c2pa" || OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false) == 0) continue;
            int regionEnd = storeEnd;
            while (regionEnd < data.Length && data[regionEnd] == 0) regionEnd++;
            int after = regionEnd;
            if (after < data.Length && data[after] == '\r') after++;
            if (after < data.Length && data[after] == '\n') after++;
            if (!Matches(data, end, after)) continue;
            stores.Add((offset, regionEnd - offset, OfficeC2paStoreLocation.Copy(data, offset, regionEnd - offset)));
            if (stores.Count > 1) return stores;
        }
        return stores;
    }

    /// <summary>Finds the Base64 text of <c>manifest</c> elements in the raw bytes of an SVG file, since the binding uses byte offsets.</summary>
    private static List<(int Offset, int Length, byte[] Store)> FindSvgStores(byte[] data) {
        byte[] name = Encoding.ASCII.GetBytes("manifest");
        var stores = new List<(int, int, byte[])>();
        int candidates = 0;
        for (int found = IndexOf(data, name, 1); found >= 0; found = IndexOf(data, name, found + name.Length)) {
            if (++candidates > MaximumCandidates) throw new C2paLimitException("The SVG file contains too many elements that could hold a credential.");
            int open = found;
            while (open > 0 && data[open] is not ((byte)'<' or (byte)'>')) open--;
            int start = Array.IndexOf(data, (byte)'>', found);
            if (data[open] != '<' || data[open + 1] == '/' || start < 0) continue;
            int end = Array.IndexOf(data, (byte)'<', ++start);
            if (end < 0) continue;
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
