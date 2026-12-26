using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OfficeIMO.Rtf;

namespace OfficeIMO.Rtf.Markdown;

public static partial class RtfMarkdownConverterExtensions {
    /// <summary>
    /// Writes Markdown with its pictures to <paramref name="stream"/>. With a <paramref name="destinationPath"/>, the pictures become
    /// files beside it and are handed to the current conversion sidecars; without one they are embedded. Picture callbacks the caller
    /// set are used instead.
    /// </summary>
    internal static async Task<OfficeConversionReport> SaveAsMarkdownWithPicturesAsync(RtfDocument document, Stream stream, string? destinationPath,
        RtfMarkdownExportOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        using var assets = new OfficeConversionAssets(cancellationToken);
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        if (effective.ImagePathFactory == null && effective.ImageExporter == null) {
            // Rename numbers the Markdown file only, so pictures written beside it could replace another document's.
            if (destinationPath == null || effective.FileConflict == OfficeFileConflictPolicy.Rename) EmbedPictures(effective);
            else SavePicturesBeside(effective, Path.GetFullPath(destinationPath));
        }

        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        OfficeConversionFailures.Run(report, () => {
            assets.Check(effective, () => bytes.LongLength);
            assets.Publish(effective.FileConflict);
        });
        report = await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    private static void EmbedPictures(RtfMarkdownExportOptions options) =>
        options.ImagePathFactory = (image, _) => {
            (OfficeImageFormat format, byte[] bytes) = GetPicture(image);
            return "data:" + OfficeImageInfo.GetContentType(format) + ";base64," + Convert.ToBase64String(bytes);
        };

    private static void SavePicturesBeside(RtfMarkdownExportOptions options, string markdownPath) {
        string directory = Path.GetDirectoryName(markdownPath)!;
        string prefix = Path.GetFileNameWithoutExtension(markdownPath) + "-image-";
        string fileName = string.Empty;
        byte[] picture = Array.Empty<byte>();
        // The converter asks for the path of a picture and exports it right after.
        options.ImagePathFactory = (image, index) => {
            (OfficeImageFormat format, picture) = GetPicture(image);
            fileName = prefix + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + OfficeImageInfo.GetDefaultExtension(format);
            return OfficeMarkdownLinkPath.Encode(fileName);
        };
        options.ImageExporter = (_, _, _) => {
            byte[] bytes = picture;
            if (bytes.Length > 0) OfficeConversionAssets.WriteFile(Path.Combine(directory, fileName), output => output.Write(bytes, 0, bytes.Length));
        };
    }

    // RTF stores a bitmap without its file header, which no Markdown viewer reads. Bitmaps with a palette or compression, which
    // the PNG conversion doesn't read, get the header back.
    private static (OfficeImageFormat Format, byte[] Bytes) GetPicture(RtfImage image) {
        byte[] data = image.Data;
        if (image.Format != OfficeImageFormat.Dib) return (image.Format, data);
        if (OfficeImagePngConverter.TryConvertDibToPng(data, out byte[] png)) return (OfficeImageFormat.Png, png);
        return TryAddBitmapFileHeader(data, out byte[] bitmap) ? (OfficeImageFormat.Bmp, bitmap) : (image.Format, data);
    }

    private static bool TryAddBitmapFileHeader(byte[] dib, out byte[] bitmap) {
        const int fileHeader = 14;
        bitmap = Array.Empty<byte>();
        if (dib.Length < 40 || BitConverter.ToInt32(dib, 0) is not (>= 40 and <= 124 and var header)) return false;
        int depth = BitConverter.ToUInt16(dib, 14), compression = BitConverter.ToInt32(dib, 16), colors = BitConverter.ToInt32(dib, 32);
        if (colors == 0 && depth <= 8) colors = 1 << depth;
        // Only the oldest header keeps the color masks behind it.
        int masks = header == 40 ? compression switch { 3 => 12, 6 => 16, _ => 0 } : 0;
        if (colors is < 0 or > 256 || header + masks + colors * 4 >= dib.Length) return false;

        bitmap = new byte[fileHeader + dib.Length];
        bitmap[0] = (byte)'B';
        bitmap[1] = (byte)'M';
        BitConverter.GetBytes(bitmap.Length).CopyTo(bitmap, 2);
        BitConverter.GetBytes(fileHeader + header + masks + colors * 4).CopyTo(bitmap, 10);
        dib.CopyTo(bitmap, fileHeader);
        return true;
    }
}
