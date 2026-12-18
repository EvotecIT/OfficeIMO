namespace OfficeIMO.Yaml;

/// <summary>Options for <see cref="YamlDocument.Create(YamlCreateOptions?)"/>: how a new document is written when it is saved.</summary>
[PowerForge.Fluent.Fluent]
public sealed class YamlCreateOptions {
    /// <summary>Whether saving starts the file with a UTF-8 byte order mark. Defaults to <see langword="false"/>.</summary>
    /// <remarks>A loaded document keeps the encoding and byte order mark of its source.</remarks>
    public bool ByteOrderMark { get; set; }
}
