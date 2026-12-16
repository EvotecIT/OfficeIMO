namespace OfficeIMO.Pdf;

/// <summary>Lightweight structural validation result for one PDF signature value.</summary>
public sealed class PdfSignatureValidationResult {
    internal PdfSignatureValidationResult(
        PdfSignatureInfo signature,
        bool hasCompleteByteRangeShape,
        bool byteRangeSegmentsAreOrdered,
        bool byteRangeCoversEndOfFile,
        long? byteRangeCoveredBytes,
        long? byteRangeGapStart,
        long? byteRangeGapLength,
        long? unsignedByteCount,
        double? byteRangeCoverageRatio,
        PdfSignatureCryptographicResult? cryptographicResult,
        PdfPadesLevel padesLevel,
        PdfSignatureRevisionChanges? revisionChanges,
        IReadOnlyList<PdfSignatureValidationFinding> findings) {
        PadesLevel = padesLevel;
        RevisionChanges = revisionChanges;
        Signature = signature;
        HasCompleteByteRangeShape = hasCompleteByteRangeShape;
        ByteRangeSegmentsAreOrdered = byteRangeSegmentsAreOrdered;
        ByteRangeCoversEndOfFile = byteRangeCoversEndOfFile;
        ByteRangeCoveredBytes = byteRangeCoveredBytes;
        ByteRangeGapStart = byteRangeGapStart;
        ByteRangeGapLength = byteRangeGapLength;
        UnsignedByteCount = unsignedByteCount;
        ByteRangeCoverageRatio = byteRangeCoverageRatio;
        CryptographicResult = cryptographicResult;
        Findings = findings;
    }

    /// <summary>
    /// PAdES baseline level established by cryptographic validation. <see cref="PdfPadesLevel.None"/> for document
    /// time-stamps and for signatures validated without a cryptography provider. When a level is not reached, a
    /// <c>pades-baseline-*-not-reached</c> finding explains why.
    /// </summary>
    public PdfPadesLevel PadesLevel { get; }

    /// <summary>Verified object differences for a readable earlier revision, when requested and available.</summary>
    public PdfSignatureRevisionChanges? RevisionChanges { get; }

    /// <summary>Signature metadata read from the PDF.</summary>
    public PdfSignatureInfo Signature { get; }

    /// <summary>True when /ByteRange contains the common four numeric values used by detached PDF signatures.</summary>
    public bool HasCompleteByteRangeShape { get; }

    /// <summary>True when the parsed byte ranges are non-negative, non-overlapping, and ordered.</summary>
    public bool ByteRangeSegmentsAreOrdered { get; }

    /// <summary>True when the final /ByteRange segment ends at the end of the file.</summary>
    public bool ByteRangeCoversEndOfFile { get; }

    /// <summary>Total bytes covered by the parsed /ByteRange values, when readable.</summary>
    public long? ByteRangeCoveredBytes { get; }

    /// <summary>Start of the unsigned gap between the first two /ByteRange segments, when readable.</summary>
    public long? ByteRangeGapStart { get; }

    /// <summary>Length of the unsigned gap between the first two /ByteRange segments, when readable.</summary>
    public long? ByteRangeGapLength { get; }

    /// <summary>Bytes outside the parsed signed byte ranges, when readable.</summary>
    public long? UnsignedByteCount { get; }

    /// <summary>Fraction of input bytes covered by the parsed /ByteRange values, when readable.</summary>
    public double? ByteRangeCoverageRatio { get; }

    /// <summary>Provider-owned CMS, digest, trust, timestamp, and revocation result, when requested.</summary>
    public PdfSignatureCryptographicResult? CryptographicResult { get; }

    /// <summary>True when an optional provider performed cryptographic validation for this signature.</summary>
    public bool HasCryptographicResult => CryptographicResult is not null;

    /// <summary>True when the unsigned /ByteRange gap length matches the full /Contents token span, when both are readable.</summary>
    public bool? ByteRangeGapMatchesContents =>
        ByteRangeGapLength.HasValue && Signature.ContentsEncodedSizeBytes.HasValue
            ? ByteRangeGapLength.Value == Signature.ContentsEncodedSizeBytes.Value
            : null;

    /// <summary>Findings for this signature value.</summary>
    public IReadOnlyList<PdfSignatureValidationFinding> Findings { get; }

    /// <summary>True when this signature has no structural validation errors.</summary>
    public bool IsStructurallyValid => Findings.All(static finding =>
        finding.IsCryptographic || finding.Severity != OfficeDiagnosticSeverity.Error);
}
