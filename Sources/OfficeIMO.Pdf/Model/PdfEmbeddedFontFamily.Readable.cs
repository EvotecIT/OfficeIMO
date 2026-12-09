namespace OfficeIMO.Pdf;

public sealed partial class PdfEmbeddedFontFamily {
    /// <summary>
    /// Creates a font family from the faces that the PDF engine can read, leaving out faces whose font program is
    /// damaged or unsupported.
    /// </summary>
    /// <param name="familyName">Family name used for generated PDF font resource names.</param>
    /// <param name="regular">Optional regular face bytes.</param>
    /// <param name="bold">Optional bold face bytes.</param>
    /// <param name="italic">Optional italic face bytes.</param>
    /// <param name="boldItalic">Optional bold-italic face bytes.</param>
    /// <param name="fontFamily">The family, or null when no face can be read.</param>
    /// <param name="faces">
    /// Validated faces shared across calls, so a face array supplied for several families is copied and checked once,
    /// whether it is readable or not. Null validates the faces for this call only.
    /// </param>
    /// <returns>True when at least one face can be read.</returns>
    /// <remarks>
    /// The first readable face, in regular, bold, italic and bold-italic order, becomes the regular face. The bytes are
    /// copied, so later changes to the supplied arrays do not affect the family.
    /// </remarks>
    internal static bool TryFromReadableFaces(
        string familyName,
        byte[]? regular,
        byte[]? bold,
        byte[]? italic,
        byte[]? boldItalic,
        out PdfEmbeddedFontFamily? fontFamily,
        ReadableFaceCache? faces = null) {
        fontFamily = null;
        if (string.IsNullOrWhiteSpace(familyName)) return false;
        faces ??= new ReadableFaceCache();
        byte[]? readableRegular = faces.ReadableCopy(regular);
        byte[]? readableBold = faces.ReadableCopy(bold);
        byte[]? readableItalic = faces.ReadableCopy(italic);
        byte[]? readableBoldItalic = faces.ReadableCopy(boldItalic);
        byte[]? first = readableRegular ?? readableBold ?? readableItalic ?? readableBoldItalic;
        if (first == null) return false;
        fontFamily = FromOwnedFaces(familyName, first, readableBold, readableItalic, readableBoldItalic);
        return true;
    }

    /// <summary>
    /// Readable snapshots of face arrays, keyed by the array instance. A rejected face is remembered as well, so it is
    /// not copied and checked again. Families built from one snapshot share it; their public face accessors copy.
    /// </summary>
    internal sealed class ReadableFaceCache {
        private readonly System.Collections.Generic.Dictionary<byte[], byte[]?> _faces = new(ArrayIdentity.Instance);

        internal byte[]? ReadableCopy(byte[]? face) {
            if (face == null || face.Length == 0 || face.LongLength > PdfFontInput.MaximumFontFaceBytes) return null;
            if (_faces.TryGetValue(face, out byte[]? known)) return known;
            byte[] snapshot = (byte[])face.Clone();
            byte[]? readable = HasUsableProgram(snapshot) ? snapshot : null;
            _faces[face] = readable;
            return readable;
        }

        private sealed class ArrayIdentity : System.Collections.Generic.IEqualityComparer<byte[]> {
            internal static readonly ArrayIdentity Instance = new();
            public bool Equals(byte[]? x, byte[]? y) => ReferenceEquals(x, y);
            public int GetHashCode(byte[] obj) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj);
        }
    }
}
