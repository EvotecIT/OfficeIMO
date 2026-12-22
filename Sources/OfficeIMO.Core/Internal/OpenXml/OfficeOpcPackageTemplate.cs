namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// A package that many documents start from: its bytes, its ZIP directory and its commonly read parts, already parsed.
/// Each package opened from it copies the parsed parts it uses, so documents never share anything they can edit.
/// </summary>
/// <remarks>Nothing changes after construction, so any number of threads may open packages from one template.</remarks>
internal sealed class OfficeOpcPackageTemplate {
    private readonly OfficeZipPackageReader _zip;
    private readonly OfficeXmlNamespaces.Table _namespaces = new();

    /// <summary>Reads the directory of <paramref name="bytes"/> and parses the parts <paramref name="parsesPart"/> accepts.</summary>
    /// <param name="bytes">The package. The template keeps the array, which must not change.</param>
    /// <param name="parsesPart">Whether documents commonly read the part of this name as XML.</param>
    internal OfficeOpcPackageTemplate(byte[] bytes, Func<string, bool> parsesPart) {
        Bytes = bytes;
        _zip = OfficeZipPackageReader.Open(OpenBytes());
        var entries = new Entry[_zip.Count];
        for (int index = 0; index < entries.Length; index++) {
            string member = _zip.GetName(index);
            string name = "/" + member;
            entries[index] = new Entry(name, member, OfficeOpcPackage.GetPartIdentity(name), parsesPart(name) ? Parse(member) : null);
        }
        Entries = entries;
    }

    internal byte[] Bytes { get; }

    internal Entry[] Entries { get; }

    /// <summary>A stream over the package bytes that lets the ZIP reader use them in place.</summary>
    internal MemoryStream OpenBytes() => new(Bytes, 0, Bytes.Length, writable: false, publiclyVisible: true);

    internal OfficeZipPackageReader OpenZip(MemoryStream source, bool leaveOpen) => _zip.Reopen(source, leaveOpen);

    internal OfficeXmlNamespaces.Table CopyNamespaces() => _namespaces.Copy();

    private OfficeXmlTree Parse(string member) {
        if (!_zip.TryRead(member, out OfficePooledBytes content)) throw new InvalidDataException("The package has no part '/" + member + "'.");
        using (content) {
            // The parsed tree keeps its bytes for good, so they don't come from the pool.
            var bytes = new byte[content.Length];
            Buffer.BlockCopy(content.Array, 0, bytes, 0, bytes.Length);
            return OfficeXmlTree.Parse(bytes, bytes.Length, _namespaces);
        }
    }

    internal readonly struct Entry(string name, string member, string identity, OfficeXmlTree? tree) {
        internal string Name { get; } = name;
        internal string Member { get; } = member;
        internal string Identity { get; } = identity;
        internal OfficeXmlTree? Tree { get; } = tree;
    }
}
