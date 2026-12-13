using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

/// <summary>Keeps canonical native ODF admission failures terminal during loading and projection.</summary>
internal static class OdfReaderAdmission {
    internal static T Run<T>(Func<T> read) {
        try { return read(); }
        catch (OfficeLimitExceededException exception) when (!ReaderLimit.IsTerminal(exception)) {
            throw ReaderLimit.Exceeded(exception.Owner + "." + exception.LimitName, exception.Limit, exception);
        } catch (OfficePackageSecurityException exception) when (exception.Rule == OfficePackageSecurityRule.CompressionRatio) {
            throw ReaderLimit.NotAdmitted("OpenDocument.MaxCompressionRatio", Whole(exception.Limit), Whole(exception.ObservedValue), exception, exception.Message);
        } catch (OdfEncryptedPackageException exception) when (exception.Reason == OdfEncryptionFailureReason.ResourceLimitExceeded) {
            throw ReaderLimit.NotAdmitted("OpenDocument.Encryption.ResourceLimitExceeded", null, null, exception);
        }
    }

    private static long? Whole(double? value) => value is double number ? (long)Math.Ceiling(Math.Min(number, 1e18)) : null;

    internal static IEnumerable<T> Enumerate<T>(Func<IEnumerable<T>> read) {
        using IEnumerator<T> enumerator = Run(() => read().GetEnumerator());
        while (Run(enumerator.MoveNext)) yield return Run(() => enumerator.Current);
    }
}
