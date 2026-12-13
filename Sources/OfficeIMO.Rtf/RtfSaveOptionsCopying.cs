namespace OfficeIMO.Rtf;

/// <summary>Copies RTF writer settings for converters that nest them.</summary>
internal static class RtfSaveOptionsCopying {
    internal static RtfSaveOptions Copy(this RtfSaveOptions source) => new RtfSaveOptions {
        IncludeGenerator = source.IncludeGenerator,
        IncludeHtmlEncapsulation = source.IncludeHtmlEncapsulation,
        MaterializeStyleFormatting = source.MaterializeStyleFormatting,
        DefaultFontName = source.DefaultFontName,
        MaximumCharacters = source.MaximumCharacters
    };
}
