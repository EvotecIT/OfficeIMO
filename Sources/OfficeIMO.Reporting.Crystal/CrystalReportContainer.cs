namespace OfficeIMO.Reporting.Crystal;

/// <summary>Inert compound-directory evidence from a report candidate.</summary>
internal sealed class CrystalReportContainer {
    internal CrystalReportContainer(string sha256, CrystalContainerStream[] streams, CrystalDefinitionEnvelope? definitionEnvelope) {
        Sha256 = sha256;
        Streams = Array.AsReadOnly(streams);
        HasReportDirectory = HasRootStream("Contents") && (HasRootStream("ReportInfo") || HasRootStream("QESession"));
        DefinitionEnvelope = definitionEnvelope;
    }

    /// <summary>Gets the SHA-256 digest of the bytes inspected.</summary>
    internal string Sha256 { get; }

    /// <summary>Gets the named compound payload streams and their declared lengths.</summary>
    internal IReadOnlyList<CrystalContainerStream> Streams { get; }

    /// <summary>Indicates that familiar Crystal root streams are present. This is a directory heuristic.</summary>
    internal bool HasReportDirectory { get; }

    /// <summary>Gets whether the root definition header marks the report content as encrypted.</summary>
    /// <remarks>Reading encrypted content requires a format key supplied through <see cref="CrystalReportLoadOptions"/>.</remarks>
    internal bool IsEncrypted => DefinitionEnvelope?.IsEncrypted == true;

    internal CrystalDefinitionEnvelope? DefinitionEnvelope { get; }

    private bool HasRootStream(string name) =>
        Streams.Any(stream => string.Equals(stream.Path, name, StringComparison.OrdinalIgnoreCase));
}

/// <summary>A named payload entry in a compound report container.</summary>
internal sealed class CrystalContainerStream {
    internal CrystalContainerStream(string path, long length) {
        Path = path;
        Length = length;
    }

    /// <summary>Gets the compound-directory path of the stream.</summary>
    internal string Path { get; }

    /// <summary>Gets the declared stream length in bytes.</summary>
    internal long Length { get; }
}
