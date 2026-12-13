using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    // A native quota must remain terminal even through folder/batch recovery policies.
    private static OfficeLimitExceededException TranslateNativeLimit(OfficeLimitExceededException error) =>
        ReaderLimit.NotAdmitted("Pdf." + error.LimitName, error.Limit, error.Actual, error);

    private static T WithNativeLimits<T>(Func<T> operation) {
        try { return operation(); }
        catch (OfficeLimitExceededException error) when (error.Owner == OfficeLimitOwners.Pdf) { throw TranslateNativeLimit(error); }
    }

    private static IEnumerable<T> WithNativeLimits<T>(IEnumerable<T> source) {
        using IEnumerator<T> iterator = source.GetEnumerator();
        while (true) {
            bool more;
            try { more = iterator.MoveNext(); }
            catch (OfficeLimitExceededException error) when (error.Owner == OfficeLimitOwners.Pdf) { throw TranslateNativeLimit(error); }
            if (!more) yield break;
            yield return iterator.Current;
        }
    }

    private static PdfDocument OpenReaderPdf(string path, ReaderOptions options, ReaderPdfOptions pdfOptions,
        CancellationToken token) => WithNativeLimits(() => PdfDocument.Load(path, CreatePdfLoadOptions(options, pdfOptions), token));

}
