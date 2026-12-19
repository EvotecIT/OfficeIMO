namespace OfficeIMO.DjVu;

internal sealed class DjVuReadBudget {
    internal readonly DjVuLoadOptions Options;
    internal readonly CancellationToken Cancellation;
    private long _expanded;
    private int _chunks;
    private int _textCharacters;
    private int _textZones;
    private long _retainedBytes;
    private long _iw44CoefficientSamples;
    private long _jb2DecodedSamples;
    private long _jb2CommentBytes;

    private readonly string _workingBytesLimitName;

    // workingBytesLimitName is the option that set MaxCodecBytes when a render narrowed it.
    internal DjVuReadBudget(DjVuLoadOptions options, CancellationToken cancellation,
        string workingBytesLimitName = nameof(DjVuLoadOptions.MaxCodecBytes)) {
        _workingBytesLimitName = workingBytesLimitName;
        Options = options;
        Cancellation = cancellation;
    }

    internal void Expanded(int count) {
        if (count < 0 || count > Options.MaxExpandedBytes - _expanded) throw DjVuLimit.Exceeded(nameof(Options.MaxExpandedBytes), Options.MaxExpandedBytes, (long)_expanded + count);
        _expanded += count;
    }

    internal void Chunk(int depth) {
        Cancellation.ThrowIfCancellationRequested();
        if (depth > Options.MaxDepth) throw DjVuLimit.Exceeded(nameof(Options.MaxDepth), Options.MaxDepth, depth);
        if (++_chunks > Options.MaxChunks) throw DjVuLimit.Exceeded(nameof(Options.MaxChunks), Options.MaxChunks, _chunks);
    }

    internal void TextCharacters(int count) {
        if (count < 0 || count > Options.MaxTextCharacters - _textCharacters) throw DjVuLimit.Exceeded(nameof(Options.MaxTextCharacters), Options.MaxTextCharacters, (long)_textCharacters + count);
        _textCharacters += count;
    }

    internal void TextZone(int depth) {
        Cancellation.ThrowIfCancellationRequested();
        if (depth > Options.MaxTextZoneDepth) throw DjVuLimit.Exceeded(nameof(Options.MaxTextZoneDepth), Options.MaxTextZoneDepth, depth);
        if (++_textZones > Options.MaxTextZones) throw DjVuLimit.Exceeded(nameof(Options.MaxTextZones), Options.MaxTextZones, _textZones);
    }

    internal void WorkingBytes(long bytes) {
        if (bytes < 0 || bytes > Options.MaxCodecBytes - _retainedBytes) throw WorkingBytesLimit((long)_retainedBytes + bytes);
    }

    internal OfficeLimitExceededException WorkingBytesLimit(long? actual = null) =>
        DjVuLimit.Exceeded(_workingBytesLimitName, Options.MaxCodecBytes, actual);

    internal void RetainBytes(long bytes) { WorkingBytes(bytes); _retainedBytes += bytes; }
    internal void ReleaseBytes(long bytes) {
        if (bytes < 0 || bytes > _retainedBytes) throw new InvalidOperationException("Invalid DjVu working-buffer release.");
        _retainedBytes -= bytes;
    }
    internal long RetainedBytes => _retainedBytes;

    internal void Iw44CoefficientSamples(long count) {
        if (count < 0 || count > Options.MaxIw44CoefficientSamples - _iw44CoefficientSamples)
            throw DjVuLimit.Exceeded(nameof(Options.MaxIw44CoefficientSamples), Options.MaxIw44CoefficientSamples, (long)_iw44CoefficientSamples + count);
        _iw44CoefficientSamples += count;
    }

    internal void Jb2DecodedSamples(long count) {
        if (count < 0 || count > Options.MaxJb2DecodedSamples - _jb2DecodedSamples)
            throw DjVuLimit.Exceeded(nameof(Options.MaxJb2DecodedSamples), Options.MaxJb2DecodedSamples, (long)_jb2DecodedSamples + count);
        _jb2DecodedSamples += count;
    }

    internal void Jb2CommentBytes(long count) {
        if (count < 0 || count > Options.MaxJb2CommentBytes - _jb2CommentBytes)
            throw DjVuLimit.Exceeded(nameof(Options.MaxJb2CommentBytes), Options.MaxJb2CommentBytes, (long)_jb2CommentBytes + count);
        _jb2CommentBytes += count;
    }
}
