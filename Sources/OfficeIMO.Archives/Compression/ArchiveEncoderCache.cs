using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives.Compression;

/// <summary>The encoders one archive writer keeps between members of the same level, so each member doesn't allocate its
/// own tables.</summary>
/// <remarks>A member takes an encoder out and puts it back only after it finished, so an encoder whose member failed or
/// was cancelled is never used again. The writer drops the cache when it closes.</remarks>
internal sealed class ArchiveEncoderCache {
    private ZstandardBlockEncoder? _zstandard;
    private LzmaArchiveEncoder? _lzma;
    private byte[]? _lzmaInput;
    private BZip2BlockEncoder? _bzip2;
    private byte[]? _bzip2Input;

    internal ZstandardBlockEncoder? TakeZstandard() => Take(ref _zstandard);
    internal void Return(ZstandardBlockEncoder encoder) => _zstandard = encoder;

    /// <summary>Gives pooled buffers back when the writer closes.</summary>
    internal void Release() => Take(ref _zstandard)?.Release();

    internal LzmaArchiveEncoder? TakeLzma(out byte[]? input) {
        input = Take(ref _lzmaInput);
        return Take(ref _lzma);
    }

    internal void Return(LzmaArchiveEncoder encoder, byte[] input) => (_lzma, _lzmaInput) = (encoder, input);

    internal BZip2BlockEncoder? TakeBZip2(out byte[]? input) {
        input = Take(ref _bzip2Input);
        return Take(ref _bzip2);
    }

    internal void Return(BZip2BlockEncoder encoder, byte[] input) => (_bzip2, _bzip2Input) = (encoder, input);

    private static T? Take<T>(ref T? slot) where T : class {
        T? value = slot;
        slot = null;
        return value;
    }
}
