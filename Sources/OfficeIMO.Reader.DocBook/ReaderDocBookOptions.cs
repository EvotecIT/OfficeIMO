using OfficeIMO.DocBook;

namespace OfficeIMO.Reader.DocBook;

/// <summary>Options for adapting native DocBook documents to Reader chunks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderDocBookOptions {
    /// <summary>Includes bounded profile diagnostics as chunk warnings.</summary>
    public bool IncludeDiagnostics { get; set; } = true;
    /// <summary>Native bounded read options.</summary>
    public DocBookLoadOptions LoadOptions { get; set; } = new DocBookLoadOptions();
    /// <summary>Bounded shared-model conversion options.</summary>
    public DocBookConversionOptions ConversionOptions { get; set; } = new DocBookConversionOptions();
}

internal static class ReaderDocBookOptionsCloner {
    internal static ReaderDocBookOptions Clone(ReaderDocBookOptions? options) {
        ReaderDocBookOptions source = options ?? new ReaderDocBookOptions();
        DocBookLoadOptions read = source.LoadOptions ?? new DocBookLoadOptions();
        DocBookConversionOptions conversion = source.ConversionOptions ?? new DocBookConversionOptions();
        return new ReaderDocBookOptions { IncludeDiagnostics = source.IncludeDiagnostics, LoadOptions = new DocBookLoadOptions {
            MaxInputBytes = read.MaxInputBytes, MaxXmlCharacters = read.MaxXmlCharacters, MaxDepth = read.MaxDepth,
            MaxElements = read.MaxElements, MaxAttributes = read.MaxAttributes, MaxCharactersFromEntities = read.MaxCharactersFromEntities
        }, ConversionOptions = conversion.Clone() };
    }
}
