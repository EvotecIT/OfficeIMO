namespace OfficeIMO.Pdf;

internal sealed class PdfDecodedStreamBudget {
    private readonly int _maximumPerStream;
    private readonly long _maximumTotal;
    private readonly Dictionary<PdfStream, DecodedEntry> _decoded = new();
    private readonly Dictionary<PdfStream, RequiredDecodeFailure> _requiredFailures = new();
    private long _used;
    private PdfTextStreamReader? _annotationText;

    // Pages, forms and metadata share the same remaining bytes and decoded stream caches.
    private readonly object _sync = new();

    internal (string? Markup, string? PlainText) ReadAnnotationRichText(
        Dictionary<int, PdfIndirectObject> objects, PdfStream stream, System.Threading.CancellationToken cancellationToken) {
        lock (_sync) {
            cancellationToken.ThrowIfCancellationRequested();
            _annotationText ??= new PdfTextStreamReader(objects, this);
            return _annotationText.ReadRich(stream, cancellationToken);
        }
    }

    internal PdfDecodedStreamBudget(PdfReadLimits limits, long initialUsedBytes = 0) {
        _maximumPerStream = limits.MaxDecodedStreamBytes;
        _maximumTotal = limits.MaxTotalDecodedStreamBytes;
        if (initialUsedBytes < 0 || initialUsedBytes > _maximumTotal) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, initialUsedBytes);
        }
        _used = initialUsedBytes;
    }

    internal long UsedBytes { get { lock (_sync) return _used; } }

    internal byte[] Decode(PdfStream stream, Dictionary<int, PdfIndirectObject> objects) {
        return Decode(stream, objects, _maximumPerStream);
    }

    internal byte[] Decode(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumRequestedBytes,
        System.Threading.CancellationToken cancellationToken = default) {
        lock (_sync) return DecodeCore(stream, objects, maximumRequestedBytes, requireSupportedFilters: false, cancellationToken);
    }

    internal byte[] DecodeRequired(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumRequestedBytes,
        System.Threading.CancellationToken cancellationToken = default) {
        lock (_sync) return DecodeCore(stream, objects, maximumRequestedBytes, requireSupportedFilters: true, cancellationToken);
    }

    /// <summary>
    /// Decodes a stream whose requested maximum comes from another limit than <see cref="PdfReadLimits.MaxDecodedStreamBytes"/>,
    /// and names that limit when the stream reaches it.
    /// </summary>
    internal byte[] DecodeRequired(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumRequestedBytes,
        string requestedLimitName,
        System.Threading.CancellationToken cancellationToken = default) {
        try {
            return DecodeRequired(stream, objects, maximumRequestedBytes, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
            exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes) &&
            exception.Limit == maximumRequestedBytes) {
            throw PdfReadLimit.Exceeded(requestedLimitName, exception.Limit, exception.Actual);
        }
    }

    internal byte[] DecodeRetainedRequired(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumRequestedBytes,
        System.Threading.CancellationToken cancellationToken = default) {
        lock (_sync) return DecodeRetainedCore(stream, objects, maximumRequestedBytes, cancellationToken);
    }

    private byte[] DecodeRetainedCore(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumRequestedBytes,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        long remaining = _maximumTotal - _used;
        if (remaining <= 0L) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _used + 1L);
        }
        int maximumOutput = (int)Math.Min(_maximumPerStream,
            Math.Min(maximumRequestedBytes, Math.Min(remaining, int.MaxValue)));
        byte[] decoded;
        try {
            decoded = Filters.StreamDecoder.DecodeRequired(
                stream, objects, maximumOutput, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
            exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes) &&
            remaining < Math.Min(_maximumPerStream, (long)maximumRequestedBytes)) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _maximumTotal + 1L);
        }
        cancellationToken.ThrowIfCancellationRequested();
        _used = checked(_used + decoded.LongLength);
        if (_used > _maximumTotal) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _used);
        }
        return decoded;
    }

    private byte[] DecodeCore(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumRequestedBytes,
        bool requireSupportedFilters,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_decoded.TryGetValue(stream, out DecodedEntry? cached)) {
            if (cached.Bytes.Length > maximumRequestedBytes) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedStreamBytes), maximumRequestedBytes, cached.Bytes.Length);
            }
            if (!requireSupportedFilters || cached.RequiredValidated) return cached.Bytes;
            long revalidationRemaining = _maximumTotal - _used;
            if (revalidationRemaining <= 0) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _used + 1);
            }
            int revalidationMaximum = (int)Math.Min(
                _maximumPerStream,
                Math.Min(maximumRequestedBytes, Math.Min(revalidationRemaining, int.MaxValue)));
            byte[] required;
            try {
                ThrowCachedRequiredFailure(stream, revalidationMaximum);
                required = DecodeRequiredAndCacheFailure(stream, objects, revalidationMaximum, cancellationToken);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
                exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes) &&
                revalidationRemaining < Math.Min(_maximumPerStream, (long)maximumRequestedBytes)) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _maximumTotal + 1);
            }
            long revisedUsed = checked(_used + required.LongLength);
            if (revisedUsed > _maximumTotal) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, revisedUsed);
            }
            _used = revisedUsed;
            _decoded[stream] = new DecodedEntry(required, requiredValidated: true);
            return required;
        }
        long remaining = _maximumTotal - _used;
        if (remaining <= 0) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _used + 1);
        }
        int maximumOutput = (int)Math.Min(_maximumPerStream, Math.Min(maximumRequestedBytes, Math.Min(remaining, int.MaxValue)));
        byte[] decoded;
        try {
            if (requireSupportedFilters) ThrowCachedRequiredFailure(stream, maximumOutput);
            decoded = requireSupportedFilters
                ? DecodeRequiredAndCacheFailure(stream, objects, maximumOutput, cancellationToken)
                : Filters.StreamDecoder.Decode(stream, objects, maximumOutput, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf &&
            exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes) &&
            remaining < Math.Min(_maximumPerStream, (long)maximumRequestedBytes)) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _maximumTotal + 1);
        }
        cancellationToken.ThrowIfCancellationRequested();
        _used = checked(_used + decoded.LongLength);
        if (_used > _maximumTotal) {
            throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), _maximumTotal, _used);
        }
        bool requiredValidated = requireSupportedFilters ||
            Filters.StreamDecoder.HasNoEffectiveFilters(stream.Dictionary, objects);
        _decoded.Add(stream, new DecodedEntry(decoded, requiredValidated));
        return decoded;
    }

    private byte[] DecodeRequiredAndCacheFailure(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maximumOutput,
        System.Threading.CancellationToken cancellationToken) {
        try {
            byte[] decoded = Filters.StreamDecoder.DecodeRequired(
                stream,
                objects,
                maximumOutput,
                cancellationToken);
            _requiredFailures.Remove(stream);
            return decoded;
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf && exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes)) {
            _requiredFailures[stream] = RequiredDecodeFailure.ForLimit(maximumOutput, exception.Actual);
            throw;
        } catch (InvalidDataException exception) {
            _requiredFailures[stream] = RequiredDecodeFailure.ForInvalidData(exception.Message);
            throw;
        }
    }

    private void ThrowCachedRequiredFailure(PdfStream stream, int maximumOutput) {
        if (!_requiredFailures.TryGetValue(stream, out RequiredDecodeFailure? failure)) return;
        if (failure.Message != null) throw new InvalidDataException(failure.Message);
        if (maximumOutput <= failure.MaximumOutput) {
            throw PdfReadLimit.Exceeded(
                nameof(PdfReadLimits.MaxDecodedStreamBytes),
                maximumOutput,
                Math.Max(failure.Actual, (long)maximumOutput + 1L));
        }
    }

    private sealed class DecodedEntry {
        internal DecodedEntry(byte[] bytes, bool requiredValidated) {
            Bytes = bytes;
            RequiredValidated = requiredValidated;
        }

        internal byte[] Bytes { get; }
        internal bool RequiredValidated { get; }
    }

    private sealed class RequiredDecodeFailure {
        private RequiredDecodeFailure(int maximumOutput, long actual, string? message) {
            MaximumOutput = maximumOutput;
            Actual = actual;
            Message = message;
        }

        internal int MaximumOutput { get; }
        internal long Actual { get; }
        internal string? Message { get; }

        internal static RequiredDecodeFailure ForLimit(int maximumOutput, long? actual) =>
            new(maximumOutput, actual ?? maximumOutput, message: null);

        internal static RequiredDecodeFailure ForInvalidData(string message) =>
            new(0, 0, message);
    }
}
