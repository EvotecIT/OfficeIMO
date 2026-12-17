using OfficeIMO.Publisher;

namespace OfficeIMO.Reader.Publisher;

/// <summary>Controls native Publisher recovery and its semantic Reader projection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderPublisherOptions {
    /// <summary>Native recovery settings. Item and text ceilings also bound emitted Reader projection work.</summary>
    public PublisherLoadOptions? LoadOptions { get; set; }
    /// <summary>Copies the document's current embedded image bytes into the rich result, including in-memory replacements. Default: false.</summary>
    public bool IncludeAssetPayloads { get; set; }

    internal ReaderPublisherOptions Clone() => new() {
        LoadOptions = (LoadOptions ?? new PublisherLoadOptions()).Snapshot(),
        IncludeAssetPayloads = IncludeAssetPayloads
    };
}
