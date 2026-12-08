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
        out PdfEmbeddedFontFamily? fontFamily) {
        fontFamily = null;
        if (string.IsNullOrWhiteSpace(familyName)) return false;
        var copies = new System.Collections.Generic.List<(byte[] Source, byte[]? Copy)>(4);
        byte[]? readableRegular = ReadableCopy(regular, copies);
        byte[]? readableBold = ReadableCopy(bold, copies);
        byte[]? readableItalic = ReadableCopy(italic, copies);
        byte[]? readableBoldItalic = ReadableCopy(boldItalic, copies);
        byte[]? first = readableRegular ?? readableBold ?? readableItalic ?? readableBoldItalic;
        if (first == null) return false;
        fontFamily = FromOwnedFaces(familyName, first, readableBold, readableItalic, readableBoldItalic);
        return true;
    }

    // A face supplied for several styles is copied and parsed once.
    private static byte[]? ReadableCopy(byte[]? face, System.Collections.Generic.List<(byte[] Source, byte[]? Copy)> copies) {
        if (face == null || face.Length == 0 || face.LongLength > PdfFontInput.MaximumFontFaceBytes) return null;
        foreach ((byte[] source, byte[]? copy) in copies) {
            if (ReferenceEquals(source, face)) return copy;
        }
        byte[] snapshot = (byte[])face.Clone();
        byte[]? readable = HasUsableProgram(snapshot) ? snapshot : null;
        copies.Add((face, readable));
        return readable;
    }
}
