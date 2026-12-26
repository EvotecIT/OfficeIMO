using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Adds a credential to a ZIP package. All other files keep their bytes, except the list of content types in Office files.</summary>
internal static class C2paPackageWriter {
    private const string ContentTypes = "[Content_Types].xml", MediaType = "application/c2pa";

    /// <summary>Returns the package with an empty credential of the given length, or null when its layout is not supported.</summary>
    internal static byte[]? Reserve(byte[] data, int storeLength) {
        C2paZipPackage? package = C2paZipPackage.TryRead(data, requireStore: false);
        if (package == null) return null;
        int end = data.Length - 22 - package.CommentLength;
        using var output = new MemoryStream(data.Length + storeLength + 512);
        using var directory = new MemoryStream();
        int count = 0;
        // The entries stay in their order: some formats want a certain file first.
        var locals = new Dictionary<int, (int Offset, byte[]? Content)>();
        foreach (C2paZipEntry entry in package.Entries) {
            if (entry.IsStore) continue;
            byte[]? replaced = entry.Name == ContentTypes ? DeclareMediaType(data, entry) : null;
            locals.Add(entry.Offset, ((int)output.Length, replaced));
            if (replaced == null) output.Write(data, entry.Offset, entry.Length);
            else WriteLocal(output, entry.Name, replaced);
        }
        for (int cursor = package.DirectoryOffset; cursor < end;) {
            int nameLength = OfficeProvenanceBinary.ReadUInt16(data, cursor + 28, true);
            int total = 46 + nameLength + OfficeProvenanceBinary.ReadUInt16(data, cursor + 30, true) + OfficeProvenanceBinary.ReadUInt16(data, cursor + 32, true);
            if (locals.TryGetValue((int)OfficeProvenanceBinary.ReadUInt32(data, cursor + 42, true), out (int Offset, byte[]? Content) local)) {
                byte[] header = local.Content == null
                    ? OfficeC2paStoreLocation.Copy(data, cursor, total)
                    : CreateDirectoryHeader(ContentTypes, local.Content);
                OfficeProvenanceBinary.WriteUInt32(header, 42, (uint)local.Offset, true);
                directory.Write(header, 0, header.Length);
                count++;
            }
            cursor += total;
        }
        var store = new byte[storeLength];
        byte[] own = CreateDirectoryHeader(C2paZipPackage.StoreName, store);
        OfficeProvenanceBinary.WriteUInt32(own, 42, checked((uint)output.Length), true);
        WriteLocal(output, C2paZipPackage.StoreName, store);
        directory.Write(own, 0, own.Length);
        if (++count >= ushort.MaxValue) return null;

        byte[] record = OfficeC2paStoreLocation.Copy(data, end, data.Length - end);
        OfficeProvenanceBinary.WriteUInt16(record, 8, (ushort)count, true);
        OfficeProvenanceBinary.WriteUInt16(record, 10, (ushort)count, true);
        OfficeProvenanceBinary.WriteUInt32(record, 12, (uint)directory.Length, true);
        OfficeProvenanceBinary.WriteUInt32(record, 16, (uint)output.Length, true);
        directory.WriteTo(output);
        output.Write(record, 0, record.Length);
        return output.ToArray();
    }

    /// <summary>Describes the files and the directory of a package that has room for its credential.</summary>
    internal static List<KeyValuePair<object, object>> CreateBinding(byte[] data, C2paWorkBudget budget) {
        C2paZipPackage package = C2paZipPackage.TryRead(data) ?? throw new InvalidDataException("The package cannot be read after adding the credential.");
        object[] files = package.Entries.Where(entry => !entry.IsStore && !entry.IsFolder).Select(entry => (object)C2paCborWriter.Map(
            ("uri", entry.Name), ("hash", C2paStore.Hash(data, entry.Offset, entry.Length, C2paManifestWriter.HashAlgorithm, budget)))).ToArray();
        byte[] directory = C2paManifestWriter.Join(
            OfficeC2paStoreLocation.Copy(data, package.DirectoryOffset, package.StoreCrcOffset - package.DirectoryOffset),
            OfficeC2paStoreLocation.Copy(data, package.StoreCrcOffset + 4, data.Length - package.StoreCrcOffset - 4));
        return C2paCborWriter.Map(("alg", C2paManifestWriter.HashAlgorithm), ("uris", files),
            ("zip_central_directory_hash", C2paStore.Hash(directory, 0, directory.Length, C2paManifestWriter.HashAlgorithm, budget)));
    }

    /// <summary>Puts the finished credential into the room made for it.</summary>
    internal static void Fill(byte[] data, byte[] store) {
        C2paZipPackage package = C2paZipPackage.TryRead(data)!;
        C2paZipEntry entry = package.Entries.First(item => item.IsStore);
        int start = entry.Offset + entry.Length - store.Length;
        Buffer.BlockCopy(store, 0, data, start, store.Length);
        uint checksum = OfficeIMO.Drawing.OfficeCrc32.Compute(data, start, store.Length);
        OfficeProvenanceBinary.WriteUInt32(data, entry.Offset + 14, checksum, true);
        OfficeProvenanceBinary.WriteUInt32(data, package.StoreCrcOffset, checksum, true);
    }

    /// <summary>Office files list the type of every file they contain. Null when nothing has to change.</summary>
    private static byte[]? DeclareMediaType(byte[] data, C2paZipEntry entry) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(data, writable: false), System.IO.Compression.ZipArchiveMode.Read);
        using Stream content = archive.GetEntry(entry.Name)!.Open();
        byte[] xml = OfficeProvenanceBinary.ReadBounded(content, 16 * 1024 * 1024, CancellationToken.None);
        int position = C2paCarrierWriter.FindRootContent(xml, out string prefix);
        XDocument types = XDocument.Load(new MemoryStream(xml, writable: false));
        if (types.Root!.Elements().Any(item => item.Name.LocalName == "Default" &&
            string.Equals((string?)item.Attribute("Extension"), "c2pa", StringComparison.OrdinalIgnoreCase))) return null;
        return C2paCarrierWriter.Replace(xml, position, position,
            Encoding.ASCII.GetBytes("<" + prefix + "Default Extension=\"c2pa\" ContentType=\"" + MediaType + "\"/>"));
    }

    private static void WriteLocal(MemoryStream output, string name, byte[] content) {
        byte[] encoded = Encoding.UTF8.GetBytes(name);
        var header = new byte[30];
        OfficeProvenanceBinary.WriteUInt32(header, 0, 0x04034B50, true);
        WriteDescription(header, 4, content, encoded.Length);
        output.Write(header, 0, header.Length);
        output.Write(encoded, 0, encoded.Length);
        output.Write(content, 0, content.Length);
    }

    private static byte[] CreateDirectoryHeader(string name, byte[] content) {
        byte[] encoded = Encoding.UTF8.GetBytes(name);
        var header = new byte[46 + encoded.Length];
        OfficeProvenanceBinary.WriteUInt32(header, 0, 0x02014B50, true);
        OfficeProvenanceBinary.WriteUInt16(header, 4, 20, true);
        WriteDescription(header, 6, content, encoded.Length);
        encoded.CopyTo(header, 46);
        return header;
    }

    /// <summary>The fields that both kinds of header share, for a file that is stored without compression.</summary>
    private static void WriteDescription(byte[] header, int offset, byte[] content, int nameLength) {
        OfficeProvenanceBinary.WriteUInt16(header, offset, 20, true);
        OfficeProvenanceBinary.WriteUInt16(header, offset + 8, 0x0021, true); // 1 January 1980, the first date a ZIP file can hold.
        OfficeProvenanceBinary.WriteUInt32(header, offset + 10, OfficeIMO.Drawing.OfficeCrc32.Compute(content, 0, content.Length), true);
        OfficeProvenanceBinary.WriteUInt32(header, offset + 14, (uint)content.Length, true);
        OfficeProvenanceBinary.WriteUInt32(header, offset + 18, (uint)content.Length, true);
        OfficeProvenanceBinary.WriteUInt16(header, offset + 22, (ushort)nameLength, true);
    }
}
