namespace OfficeIMO.Bibliography.Tests;

internal static class BibliographyTestOptions {
    /// <summary>Sets the source format and encoding on caller-supplied load options.</summary>
    internal static BibliographyLoadOptions WithFormat(BibliographyLoadOptions? options, BibliographyFormat? format, Encoding? encoding = null) {
        options ??= new BibliographyLoadOptions();
        options.Format = format;
        if (encoding != null) options.Encoding = encoding;
        return options;
    }
}
