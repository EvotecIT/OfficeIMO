namespace OfficeIMO.Archives.Compression;

/// <summary>A compression stream that can be abandoned: after <see cref="Abort"/>, disposing it neither encodes the
/// data it still holds nor writes the end of the stream.</summary>
internal interface IAbortableWriteStream {
    void Abort();
}
