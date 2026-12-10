using System.Text;

namespace OfficeIMO.Core.Internal;

/// <summary>Resolves Windows code pages, double-byte ones included, without the host registering an encoding provider.</summary>
/// <remarks>
/// The provider is asked directly instead of being registered with <see cref="Encoding.RegisterProvider"/>, so reading a
/// document never changes the encodings the rest of the process sees.
/// </remarks>
internal static class OfficeCodePages {
    /// <summary>Returns the encoding for <paramref name="codePage"/>, strict by default.</summary>
    /// <exception cref="ArgumentException">The code page is unknown.</exception>
    /// <exception cref="NotSupportedException">The code page is not available on this runtime.</exception>
    internal static Encoding GetEncoding(int codePage, EncoderFallback? encoderFallback = null, DecoderFallback? decoderFallback = null) {
        encoderFallback ??= EncoderFallback.ExceptionFallback;
        decoderFallback ??= DecoderFallback.ExceptionFallback;
        return CodePagesEncodingProvider.Instance.GetEncoding(codePage, encoderFallback, decoderFallback)
            ?? Encoding.GetEncoding(codePage, encoderFallback, decoderFallback);
    }
}
