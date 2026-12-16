using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        internal static void ValidateDocumentLimits(IDocument document, HtmlWordExportOptions options) {
            try {
                HtmlConversionInputGuard.ValidateDocument(document, options.Limits);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
                ThrowLimitExceeded(
                    options,
                    exception.Code!,
                    exception.Message,
                    exception.LimitName,
                    exception.Actual,
                    exception.Limit);
            }
        }

        private void ValidateCssLimit(long bytes, string? source) {
            if (_options.Limits.MaxCssBytes.HasValue && bytes > _options.Limits.MaxCssBytes.Value) {
                ThrowLimitExceeded(_options, "css-size-limit-exceeded", "CSS size exceeded the configured conversion limit.", source ?? "stylesheet", bytes, _options.Limits.MaxCssBytes.Value);
            }

            ReserveCssBytes(bytes, source ?? "stylesheet");
        }

        private void ReserveCssBytes(long length, string source) {
            if (!_options.Limits.MaxTotalCssBytes.HasValue) {
                return;
            }

            var remaining = _options.Limits.MaxTotalCssBytes.Value - _cssBytesUsed;
            if (length > remaining) {
                ThrowLimitExceeded(_options, "css-total-size-limit-exceeded", "Total CSS size exceeded the configured conversion limit.", source, _cssBytesUsed + length, _options.Limits.MaxTotalCssBytes.Value);
            }

            _cssBytesUsed += length;
        }

        private (long? Limit, bool LimitedByTotalBudget) GetCssReadLimit() {
            var limit = _options.Limits.MaxCssBytes;
            var limitedByTotalBudget = false;
            if (_options.Limits.MaxTotalCssBytes.HasValue) {
                var remaining = _options.Limits.MaxTotalCssBytes.Value - _cssBytesUsed;
                if (remaining <= 0) {
                    ThrowLimitExceeded(_options, "css-total-size-limit-exceeded", "Total CSS size exceeded the configured conversion limit.", "MaxTotalCssBytes", _cssBytesUsed, _options.Limits.MaxTotalCssBytes.Value);
                }

                if (!limit.HasValue || remaining < limit.Value) {
                    limit = remaining;
                    limitedByTotalBudget = true;
                }
            }

            return (limit, limitedByTotalBudget);
        }

        private void ValidateTableLimit(HtmlWordExportOptions options, int rows, long columns) {
            if (!options.MaxTableCells.HasValue) {
                return;
            }

            var cells = (long)rows * columns;
            if (cells > options.MaxTableCells.Value) {
                ThrowLimitExceeded(options, "table-size-limit-exceeded", "HTML table size exceeded the configured conversion limit.", "MaxTableCells", cells, options.MaxTableCells.Value);
            }
        }

        internal static void ThrowLimitExceeded(HtmlWordExportOptions options, string code, string message, string source, long? actual, long? limit) {
            var detail = $"Actual={actual}; Limit={limit}";
            AddDiagnostic(options, code, message, source, HtmlWordLimit.Exceeded(code, message, source, actual, limit, detail), OfficeDiagnosticSeverity.Error);
            throw HtmlWordLimit.Exceeded(code, message, source, actual, limit, detail);
        }
    }
}
