using System.Text;

namespace OfficeIMO.Html;

/// <summary>Owns per-stylesheet and operation-wide CSS byte accounting.</summary>
internal sealed class HtmlCssByteBudget {
    private readonly HtmlConversionLimits _limits;
    private long _totalBytes;

    internal HtmlCssByteBudget(HtmlConversionLimits limits) {
        _limits = (limits ?? throw new ArgumentNullException(nameof(limits))).Clone();
    }

    internal bool TryReserve(string css, out OfficeLimitExceededException? exception) {
        return TryReserve(Encoding.UTF8.GetByteCount(css ?? string.Empty), out exception);
    }

    internal bool TryReserve(long bytes, out OfficeLimitExceededException? exception) {
        if (!_limits.MaxCssBytes.HasValue && !_limits.MaxTotalCssBytes.HasValue) {
            exception = null;
            return true;
        }

        if (_limits.MaxCssBytes.HasValue && bytes > _limits.MaxCssBytes.Value) {
            exception = CreateException(
                HtmlConversionDiagnosticCodes.CssSizeLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssBytes),
                bytes,
                _limits.MaxCssBytes.Value);
            return false;
        }

        long nextTotal = _totalBytes + bytes;
        if (_limits.MaxTotalCssBytes.HasValue && nextTotal > _limits.MaxTotalCssBytes.Value) {
            exception = CreateException(
                HtmlConversionDiagnosticCodes.CssTotalSizeLimitExceeded,
                nameof(HtmlConversionLimits.MaxTotalCssBytes),
                nextTotal,
                _limits.MaxTotalCssBytes.Value);
            return false;
        }

        _totalBytes = nextTotal;
        exception = null;
        return true;
    }

    internal void ReserveOrThrow(string css) {
        if (!TryReserve(css, out OfficeLimitExceededException? exception)) throw exception!;
    }

    private static OfficeLimitExceededException CreateException(string code, string source, long actual, long limit) =>
        HtmlDomLimit.Exceeded(code, "CSS exceeded the configured conversion limit.", source, actual, limit);
}
