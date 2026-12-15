using OfficeIMO.Epub;

namespace OfficeIMO.Fb2.Tests;

/// <summary>Loads a book and converts it to EPUB through the public API, keeping the report for assertions.</summary>
internal static class EpubImport {
    internal static OfficeConversionResult<EpubPublication> Import(Stream source, string? sourceName = null) =>
        Convert(conversion => Fb2Document.Load(source, new Fb2LoadOptions { SourceName = sourceName }).ToEpub(conversion));

    internal static OfficeConversionResult<EpubPublication> Convert(Func<EpubConversionOptions, EpubPublication> convert) {
        OfficeConversionReport? report = null;
        EpubPublication publication = convert(new EpubConversionOptions { OnReport = finished => report = finished });
        return new OfficeConversionResult<EpubPublication>(publication, report!);
    }
}
