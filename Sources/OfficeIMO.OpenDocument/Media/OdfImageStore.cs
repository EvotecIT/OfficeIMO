namespace OfficeIMO.OpenDocument;

using OfficeIMO.Drawing;

internal static class OdfImageStore {
    internal static byte[] ReadFile(string path, ref string? fileName) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var file = new FileInfo(path);
        if (!file.Exists) throw new FileNotFoundException("The image file does not exist.", path);
        if (file.Length > OfficeRasterGuards.MaxEncodedBytes) throw new ArgumentException("Image data exceeds the shared encoded image size limit.", nameof(path));
        fileName ??= file.Name;
        return File.ReadAllBytes(file.FullName);
    }

    internal static byte[] ReadStream(Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The image stream must be readable.", nameof(stream));
        using var buffer = new MemoryStream();
        byte[] chunk = new byte[81920];
        int read;
        while ((read = stream.Read(chunk, 0, chunk.Length)) > 0) {
            if (buffer.Length + read > OfficeRasterGuards.MaxEncodedBytes)
                throw new ArgumentException("Image data exceeds the shared encoded image size limit.", nameof(stream));
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }

    internal static string Add(OdfDocument document, byte[] data, string? fileName) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(data);
        if (data.Length == 0) throw new ArgumentException("Image data cannot be empty.", nameof(data));
        if (fileName != null) ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        if (!OfficeRasterGuards.IsEncodedPayloadWithinLimits(data.Length))
            throw new ArgumentException("Image data exceeds the shared encoded image size limit.", nameof(data));

        // Validate, hash and store one owned snapshot; callers may reuse their input buffer after embedding.
        data = (byte[])data.Clone();
        if (!OfficeImageReader.TryValidateContent(data, fileName, out OfficeImageInfo info)) {
            throw new ArgumentException("Image data must contain a complete supported image payload.", nameof(data));
        }
        if (!OdfImageFormats.TryGetExtension(info.Format, out string extension)) {
            throw new NotSupportedException("Supported image formats are PNG, JPEG, GIF, SVG, BMP, TIFF, and WebP.");
        }
        if (OdfImageFormats.TryNormalizeStoredExtension(fileName, out string declaredExtension) &&
            !string.Equals(declaredExtension, extension, StringComparison.Ordinal)) {
            throw new ArgumentException("Image file extension does not match the detected payload format.", nameof(fileName));
        }
        OdfImageFormats.TryGetMediaType(extension, out string mediaType);
        string hash;
        using (var algorithm = System.Security.Cryptography.SHA256.Create()) {
            hash = BitConverter.ToString(algorithm.ComputeHash(data)).Replace("-", string.Empty).ToLowerInvariant();
        }
        string path = "Pictures/" + hash.Substring(0, 24) + extension;
        if (!document.Package.ContainsEntry(path)) {
            document.Package.AddOrReplaceEntry(path, data, mediaType);
        }
        return path;
    }

}
