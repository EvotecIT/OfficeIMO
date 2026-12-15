using OfficeIMO.Internal;
using OfficeIMO.Epub;
using System.Security.Cryptography;

namespace OfficeIMO.Workflows;

/// <summary>A schema-validated bibliographic ONIX record and the exact EPUB it describes.</summary>
public sealed class BookOnixExportResult {
    internal BookOnixExportResult(byte[] bytes, EpubWriteResult publication,
        IReadOnlyList<OfficeDiagnostic> diagnostics, bool acknowledged) {
        Bytes = bytes; PublicationBytes = publication.Bytes; PublicationReport = publication.Report;
        OnixSha256 = OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes));
        PublicationSha256 = OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(publication.Bytes));
        ImportDiagnostics = Array.AsReadOnly(diagnostics.ToArray()); ImportLossAcknowledged = acknowledged;
    }
    /// <summary>UTF-8 ONIX 3.1 reference-tag XML, at most 1 MiB.</summary>
    public byte[] Bytes { get; }
    /// <summary>Uppercase SHA-256 of Bytes at export time; used to reject altered records during message composition.</summary>
    public string OnixSha256 { get; }
    /// <summary>Exact EPUB bytes the record describes.</summary>
    public byte[] PublicationBytes { get; }
    /// <summary>The EPUB writer's preservation and loss report.</summary>
    public EpubSaveReport PublicationReport { get; }
    /// <summary>Uppercase SHA-256 of <see cref="PublicationBytes"/> at export time; not a signature or retailer receipt.</summary>
    public string PublicationSha256 { get; }
    /// <summary>Retained import findings; schema validation does not erase conversion losses.</summary>
    public IReadOnlyList<OfficeDiagnostic> ImportDiagnostics { get; }
    /// <summary>Whether non-fatal manuscript import losses were acknowledged.</summary>
    public bool ImportLossAcknowledged { get; }
}
