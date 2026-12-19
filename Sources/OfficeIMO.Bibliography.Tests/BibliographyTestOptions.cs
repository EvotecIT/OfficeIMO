using System.Globalization;

namespace OfficeIMO.Bibliography.Tests;

internal static class BibliographyTestOptions {
    /// <summary>Sets the source format and encoding on caller-supplied load options.</summary>
    internal static BibliographyLoadOptions WithFormat(BibliographyLoadOptions? options, BibliographyFormat? format, Encoding? encoding = null) {
        options ??= new BibliographyLoadOptions();
        options.Format = format;
        if (encoding != null) options.Encoding = encoding;
        return options;
    }

    /// <summary>Checks that a load stops at the named option, optionally at a zero-based UTF-16 offset.</summary>
    internal static void AssertLimit(string limitName, Action load, int? offset = null) {
        var exception = Assert.Throws<OfficeLimitExceededException>(load);
        Assert.Equal(BibliographyDocument.LimitOwner, exception.Owner);
        Assert.Equal(limitName, exception.LimitName);
        if (offset.HasValue) Assert.EndsWith("offset " + offset.Value.ToString(CultureInfo.InvariantCulture) + ".", exception.Message, StringComparison.Ordinal);
    }
}
