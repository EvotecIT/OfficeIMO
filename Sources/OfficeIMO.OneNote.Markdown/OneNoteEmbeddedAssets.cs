using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote.Markdown;

/// <summary>Creates self-contained <c>data:</c> URIs for images and ink that no caller resolver placed.</summary>
internal static class OneNoteEmbeddedAssets {
    internal const long MaxEmbeddedImageBytes = 32L * 1024L * 1024L;

    internal static Func<OneNoteBinaryElement, string?>? Compose(Func<OneNoteBinaryElement, string?>? resolver, bool embed) {
        if (!embed) return resolver;
        return element => resolver?.Invoke(element) ?? CreateDataUri(element);
    }

    internal static string? CreateDataUri(OneNoteBinaryElement element) {
        if (element is OneNoteInk ink) {
            if (ink.Strokes.Count == 0) return null;
            return "data:image/svg+xml;base64," + Convert.ToBase64String(Encoding.UTF8.GetBytes(ink.ToSvg()));
        }
        if (element is not OneNoteImage image || image.Payload == null) return null;
        if (image.Payload.Length > MaxEmbeddedImageBytes) return null;
        byte[] bytes;
        try {
            bytes = image.Payload.ToArray(MaxEmbeddedImageBytes);
        } catch (Exception exception) when (exception is IOException || exception is InvalidDataException) {
            return null;
        }
        if (!OfficeImageReader.TryIdentifyByContent(bytes, image.FileName, out OfficeImageInfo info) ||
            !OfficeImageInfo.IsBrowserPreviewSafeFormat(info.Format)) return null;
        return "data:" + OfficeImageInfo.GetContentType(info.Format) + ";base64," + Convert.ToBase64String(bytes);
    }
}
