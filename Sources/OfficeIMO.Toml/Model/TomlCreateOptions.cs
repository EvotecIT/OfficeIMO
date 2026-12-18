namespace OfficeIMO.Toml;

/// <summary>Options for <see cref="TomlDocument.Create(TomlCreateOptions?)"/>: how a new document is written when it is saved.</summary>
[PowerForge.Fluent.Fluent]
public sealed class TomlCreateOptions {
    /// <summary>Whether saving starts the file with a UTF-8 byte order mark. Defaults to <see langword="false"/>, as the TOML specification recommends.</summary>
    /// <remarks>A loaded document keeps the byte order mark of its source.</remarks>
    public bool ByteOrderMark { get; set; }
}
