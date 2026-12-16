using OfficeIMO.Epub;
using OfficeIMO.Epub.Image;
using OfficeIMO.Reader.Epub;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static OfficeConversionReport ConvertEpubPdf(Stream source, Stream destination, OfficeConversionOptions options,
        CancellationToken cancellationToken) {
        EpubLoadOptions reading = OfficeDocumentReaderBuilderEpubExtensions.Clone(options.ReaderEpub) ?? new EpubLoadOptions();
        reading.MaxInputBytes = Math.Min(reading.MaxInputBytes, options.MaxInputBytes);
        reading.IncludeRawHtml = true;
        reading.IncludeResourceData = EpubPdfExport.AllowsPackageResources(options.HtmlPdf);
        EpubDocument book = EpubDocument.Load(source, reading, cancellationToken);
        return EpubPdfExport.Write(book, destination, options.HtmlPdf, options.LossPolicy == OfficeLossPolicy.Fail, cancellationToken);
    }
}
