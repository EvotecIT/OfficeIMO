using System.Text;

namespace OfficeIMO.Core.Internal;

/// <summary>
/// Resolves encodings like <see cref="Encoding.GetEncoding(int)"/>, including the Windows and legacy code pages that
/// modern .NET does not ship in <see cref="Encoding"/>, without the host registering an encoding provider.
/// </summary>
/// <remarks>
/// The code-page provider is asked directly instead of being registered with <see cref="Encoding.RegisterProvider"/>,
/// so reading or writing a document never changes the encodings the rest of the process sees. Each overload keeps the
/// fallback behaviour of the matching <see cref="Encoding.GetEncoding(int)"/> overload.
/// </remarks>
internal static class OfficeCodePages {
    internal static Encoding GetEncoding(int codePage) =>
        CodePagesEncodingProvider.Instance.GetEncoding(codePage) ?? Encoding.GetEncoding(codePage);

    internal static Encoding GetEncoding(int codePage, EncoderFallback encoderFallback, DecoderFallback decoderFallback) =>
        CodePagesEncodingProvider.Instance.GetEncoding(codePage, encoderFallback, decoderFallback)
            ?? Encoding.GetEncoding(codePage, encoderFallback, decoderFallback);

    internal static Encoding GetEncoding(string name) =>
        CodePagesEncodingProvider.Instance.GetEncoding(name) ?? Encoding.GetEncoding(name);

    internal static Encoding GetEncoding(string name, EncoderFallback encoderFallback, DecoderFallback decoderFallback) =>
        CodePagesEncodingProvider.Instance.GetEncoding(name, encoderFallback, decoderFallback)
            ?? Encoding.GetEncoding(name, encoderFallback, decoderFallback);
}
