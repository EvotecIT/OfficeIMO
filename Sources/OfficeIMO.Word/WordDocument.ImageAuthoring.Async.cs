using OfficeIMO.Drawing;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Downloads a bounded remote image and embeds it in a new paragraph.</summary>
    /// <remarks>The remote loader enforces the network, redirect, time and response-size policy in <see cref="WordImageOptions.RemoteImageOptions"/>.</remarks>
    public async Task<WordImage> AddImageAsync(Uri uri, OfficeLength? width = null, OfficeLength? height = null,
        WordImageOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(uri);
        var resolved = options?.Clone() ?? new WordImageOptions();
        OfficeRemoteImage image = await OfficeRemoteImageLoader.LoadAsync(uri.AbsoluteUri, resolved.RemoteImageOptions, cancellationToken).ConfigureAwait(false);
        resolved.FileName ??= image.FileName;
        using var stream = new MemoryStream(image.ToBytes());
        return AddParagraph().AddImage(stream, width, height, resolved);
    }
}
