namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>Tracks aggregate decoded OfficeArt image bytes for one XLS import.</summary>
    internal sealed class LegacyXlsDecodedImageBudget {
        private readonly int _maximumBytes;
        private int _decodedBytes;

        internal LegacyXlsDecodedImageBudget(int maximumBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumBytes);
            _maximumBytes = maximumBytes;
        }

        internal int RemainingBytes => _maximumBytes - _decodedBytes;

        /// <summary>The same budget for content that is read again later and counted then.</summary>
        internal LegacyXlsDecodedImageBudget Copy() => new(_maximumBytes) { _decodedBytes = _decodedBytes };

        internal void Consume(int bytes) {
            ArgumentOutOfRangeException.ThrowIfNegative(bytes);
            _decodedBytes = checked(_decodedBytes + bytes);
            if (_decodedBytes > _maximumBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxDecodedImageBytes", _maximumBytes, message: $"The legacy XLS decoded-image payload exceeds the configured limit of {_maximumBytes} bytes.");
            }
        }
    }
}
