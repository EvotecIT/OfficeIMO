using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>
/// Opens sections that OneNote wraps in a compound file when a sensitivity label is applied (MS-OFFCRYPTO 2.1.1).
/// A label without encryption stores the section unchanged in the root <c>UnencryptedPackage</c> stream; a label with
/// encryption needs the rights-management service and is refused.
/// </summary>
internal static class OneNoteLabelContainer {
    private static readonly byte[] CompoundSignature = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
    private const string UnencryptedPackage = "UnencryptedPackage";
    private const string EncryptedPackage = "EncryptedPackage";
    // MS-OFFCRYPTO 2.2.10: rights-protected content outside ECMA-376, OneNote included.
    private const string DrmContent = "\u0009DRMContent";
    private const string LabelInfo = "\u0006DataSpaces/TransformInfo/LabelInfo";

    /// <summary>Returns the wrapped section stream, or null when <paramref name="stream"/> is not a compound file.</summary>
    internal static Stream? TryUnwrap(Stream stream, OneNoteLoadOptions options, out string? labelInfo) {
        labelInfo = null;
        if (!stream.CanRead || !stream.CanSeek || !StartsWithCompoundSignature(stream)) return null;
        if (options.MaxInputBytes.HasValue && stream.Length - stream.Position > options.MaxInputBytes.Value) {
            throw OneNoteInput.Limit("ONENOTE_INPUT_LIMIT", nameof(OneNoteLoadOptions.MaxInputBytes), options.MaxInputBytes, "OneNote input exceeds MaxInputBytes.");
        }
        long start = stream.Position;
        byte[] bytes = new byte[checked((int)(stream.Length - start))];
        try {
            int offset = 0;
            while (offset < bytes.Length) {
                int read = stream.Read(bytes, offset, bytes.Length - offset);
                if (read == 0) throw OneNoteInput.Invalid("ONENOTE_TRUNCATED", "The OneNote compound file ended early.");
                offset += read;
            }
        } finally {
            stream.Position = start;
        }
        if (!OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error) || compound == null) {
            throw OneNoteInput.Invalid("ONENOTE_COMPOUND_CONTAINER", "The compound file could not be read: " + error);
        }
        if (compound.Streams.ContainsKey(EncryptedPackage) || compound.Streams.ContainsKey(DrmContent)) {
            throw OneNoteInput.Invalid("ONENOTE_RIGHTS_PROTECTED",
                "The section is protected by a sensitivity label that encrypts it. Opening it needs the rights-management service, so it is not read.");
        }
        if (!compound.Streams.TryGetValue(UnencryptedPackage, out byte[]? package)) {
            throw OneNoteInput.Invalid("ONENOTE_COMPOUND_CONTAINER", "The compound file does not contain a OneNote section.");
        }
        if (compound.Streams.TryGetValue(LabelInfo, out byte[]? label)) labelInfo = DecodeXml(label);
        if (package.Length >= CompoundSignature.Length && package.Take(CompoundSignature.Length).SequenceEqual(CompoundSignature)) {
            throw OneNoteInput.Invalid("ONENOTE_COMPOUND_CONTAINER", "The labelled section contains another compound file instead of a OneNote section.");
        }
        return new MemoryStream(package, writable: false);
    }

    private static bool StartsWithCompoundSignature(Stream stream) {
        long start = stream.Position;
        try {
            var buffer = new byte[CompoundSignature.Length];
            int total = 0;
            while (total < buffer.Length) {
                int read = stream.Read(buffer, total, buffer.Length - total);
                if (read == 0) return false;
                total += read;
            }
            return buffer.SequenceEqual(CompoundSignature);
        } finally {
            stream.Position = start;
        }
    }

    private static string DecodeXml(byte[] data) {
        using (var reader = new StreamReader(new MemoryStream(data, writable: false), System.Text.Encoding.UTF8, detectEncodingFromByteOrderMarks: true)) {
            return reader.ReadToEnd();
        }
    }
}
