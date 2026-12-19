using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

/// <summary>Keeps canonical native ODF admission failures terminal during loading and projection.</summary>
internal static class OdfReaderAdmission {
    internal static T Run<T>(Func<T> read) {
        try { return read(); }
        catch (OfficeLimitExceededException exception) when (exception.LimitName == nameof(OdfLoadOptions.MaxCompressionRatio)) {
            throw ReaderLimit.NotAdmitted("OpenDocument.MaxCompressionRatio", exception.Limit, exception.Actual, exception, exception.Message);
        } catch (OfficeLimitExceededException exception) when (!ReaderLimit.IsReported(exception)) {
            throw ReaderLimit.Exceeded(exception.Owner + "." + exception.LimitName, exception.Limit, exception);
        }
    }

    internal static IEnumerable<T> Enumerate<T>(Func<IEnumerable<T>> read) {
        using IEnumerator<T> enumerator = Run(() => read().GetEnumerator());
        while (Run(enumerator.MoveNext)) yield return Run(() => enumerator.Current);
    }
}
