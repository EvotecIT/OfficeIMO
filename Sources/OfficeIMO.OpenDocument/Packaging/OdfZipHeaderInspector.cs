namespace OfficeIMO.OpenDocument;

internal static class OdfZipHeaderInspector {
    /// <summary>
    /// Whether the package starts with a stored <c>mimetype</c> entry without an extra field, which lets other software recognize
    /// the file from its first bytes. Files packed again with an ordinary ZIP program do not, and are otherwise complete.
    /// </summary>
    internal static bool StartsWithPlainMimetype(byte[] package) {
        const int headerLength = 30;
        byte[] name = Encoding.ASCII.GetBytes("mimetype");
        if (package.Length < headerLength + name.Length) return false;
        if (package[0] != 'P' || package[1] != 'K' || package[2] != 3 || package[3] != 4) return false;
        return ReadUInt16(package, 8) == 0 && ReadUInt16(package, 26) == name.Length && ReadUInt16(package, 28) == 0
            && package.AsSpan(headerLength, name.Length).SequenceEqual(name);
    }

    private static int ReadUInt16(byte[] bytes, int offset) => bytes[offset] | (bytes[offset + 1] << 8);
}
