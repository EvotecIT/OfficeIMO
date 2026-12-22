using System.Security.Cryptography;
using OfficeIMO;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

namespace OfficeIMO.RealWorldCorpus;

internal static class CorpusWorker {
    private static readonly OfficeDocumentReader Reader = new OfficeDocumentReaderBuilder()
        .AddAllOfficeIMOHandlers()
        .Build();

    public static CorpusWorkerResult Classify(string path, long maxFileBytes) {
        byte[] snapshot = ReadBoundedSnapshot(path, maxFileBytes);
        string sha256 = Convert.ToHexString(SHA256.HashData(snapshot)).ToLowerInvariant();
        ReaderDetectionResult detection = Reader.Detect(snapshot, Path.GetFileName(path),
            CorpusReaderPolicy.CreateDetectionOptions());
        return new CorpusWorkerResult {
            Stage = CorpusOutcomes.Classification,
            Succeeded = true,
            Sha256 = sha256,
            ExtensionKind = detection.ExtensionKind,
            ContentKind = detection.ContentKind,
            ContentConfidence = detection.ContentConfidence,
            DetectedKind = detection.Kind,
            Confidence = detection.Confidence,
            IsMismatch = detection.IsMismatch,
            Evidence = detection.Evidence
        };
    }

    public static CorpusWorkerResult Probe(string path, long maxFileBytes, string expectedSha256) {
        byte[] snapshot = ReadBoundedSnapshot(path, maxFileBytes);
        string actualSha256 = Convert.ToHexString(SHA256.HashData(snapshot)).ToLowerInvariant();
        if (!string.Equals(actualSha256, expectedSha256, StringComparison.Ordinal)) {
            throw new CorpusInputChangedException();
        }
        ValidatePackage(snapshot, Path.GetFileName(path), maxFileBytes);
        OfficeDocumentReadResult result = Reader.ReadDocument(snapshot, Path.GetFileName(path),
            CorpusReaderPolicy.CreateReadOptions(maxFileBytes));
        CorpusPdfEvidence? pdfEvidence = result.Kind == ReaderInputKind.Pdf
            ? PdfCorpusProbe.Probe(snapshot)
            : null;
        return new CorpusWorkerResult {
            Stage = CorpusOutcomes.Probe,
            Succeeded = true,
            DetectedKind = result.Kind,
            ChunkCount = result.Chunks.Count,
            PageCount = result.Pages.Count,
            BlockCount = result.Blocks.Count,
            AssetCount = result.Assets.Count,
            InformationDiagnostics = result.Diagnostics.Count(item => item.Severity == OfficeDiagnosticSeverity.Information),
            WarningDiagnostics = result.Diagnostics.Count(item => item.Severity == OfficeDiagnosticSeverity.Warning),
            ErrorDiagnostics = result.Diagnostics.Count(item => item.Severity == OfficeDiagnosticSeverity.Error),
            PdfEvidence = pdfEvidence,
            DiagnosticCodes = result.Diagnostics.Select(item => item.Code)
                .Where(code => !string.IsNullOrWhiteSpace(code))
                .Distinct(StringComparer.Ordinal)
                .OrderBy(code => code, StringComparer.Ordinal)
                .ToArray()
        };
    }

    public static CorpusWorkerResult ProbeOpenXml(string path, long maxFileBytes, string expectedSha256, bool includeDifferenceText, bool saveRoundTrip = false) {
        byte[] snapshot = ReadBoundedSnapshot(path, maxFileBytes);
        string actualSha256 = Convert.ToHexString(SHA256.HashData(snapshot)).ToLowerInvariant();
        if (!string.Equals(actualSha256, expectedSha256, StringComparison.Ordinal)) {
            throw new CorpusInputChangedException();
        }
        string sourceName = Path.GetFileName(path);
        // The resource limits still apply: a package over a size, count or expansion limit is rejected by policy and
        // neither reader opens it. Malformed packages go on to both readers, since comparing how they fail is the point.
        OfficePackageSecurityReport? inspection = null;
        try {
            inspection = OfficePackageSecurityInspector.Inspect(snapshot, CorpusPackagePolicy.Create(maxFileBytes));
        } catch (Exception exception) when (exception is not (OutOfMemoryException or OfficePackageSecurityException or OfficeLimitExceededException)) {
        }
        if (inspection != null && inspection.Findings.Any(finding => finding.Severity == OfficeDiagnosticSeverity.Error && IsResourceRule(finding.Rule))) {
            OfficePackageSecurityInspector.Validate(snapshot, CorpusPackagePolicy.Create(maxFileBytes));
        }
        ReaderInputKind family = CorpusOpenXmlFamilies.FromExtension(Path.GetExtension(path));
        if (family == ReaderInputKind.Unknown) {
            family = Reader.Detect(snapshot, sourceName, CorpusReaderPolicy.CreateDetectionOptions()).ContentKind;
        }
        return new CorpusWorkerResult {
            Stage = CorpusOutcomes.Probe,
            Succeeded = true,
            DetectedKind = family,
            OpenXmlEvidence = OpenXmlDifferentialProbe.Probe(snapshot, sourceName, family, maxFileBytes, includeDifferenceText, saveRoundTrip)
        };
    }

    public static CorpusWorkerResult ProbeExcelFormulas(CorpusWorkerOptions options) {
        byte[] snapshot = ReadBoundedSnapshot(options.InputPath, options.MaxFileBytes);
        string actualSha256 = Convert.ToHexString(SHA256.HashData(snapshot)).ToLowerInvariant();
        if (!string.Equals(actualSha256, options.ExpectedSha256, StringComparison.Ordinal)) {
            throw new CorpusInputChangedException();
        }
        // A workbook over a package limit still has saved results to count. Counting streams the worksheets without loading
        // the package, within the worker's own time and heap limits.
        if (!options.FormulaInventoryOnly) ValidatePackage(snapshot, Path.GetFileName(options.InputPath), options.MaxFileBytes);
        return new CorpusWorkerResult {
            Stage = CorpusOutcomes.Probe,
            Succeeded = true,
            DetectedKind = ReaderInputKind.Excel,
            ExcelFormulaEvidence = ExcelFormulaLane.Probe(snapshot, options.FormulaEngine, options.FormulaInventoryOnly, options.IncludeDifferenceText)
        };
    }

    private static void ValidatePackage(byte[] snapshot, string sourceName, long maxFileBytes) {
        ReaderDetectionResult detection = Reader.Detect(snapshot, sourceName,
            CorpusReaderPolicy.CreateDetectionOptions());
        if (!IsPackageKind(detection.ContentKind) &&
            !IsPackageKind(detection.Kind)) {
            return;
        }

        OfficePackageSecurityInspector.Validate(snapshot, CorpusPackagePolicy.Create(maxFileBytes));
    }

    private static bool IsResourceRule(OfficePackageSecurityRule rule) => rule is OfficePackageSecurityRule.PackageSize
        or OfficePackageSecurityRule.PartCount or OfficePackageSecurityRule.PartSize
        or OfficePackageSecurityRule.TotalUncompressedSize or OfficePackageSecurityRule.CompressionRatio
        or OfficePackageSecurityRule.RelationshipCount;

    private static bool IsPackageKind(ReaderInputKind kind) =>
        kind is ReaderInputKind.Word or ReaderInputKind.Excel or ReaderInputKind.PowerPoint;

    private static byte[] ReadBoundedSnapshot(string path, long maxFileBytes) {
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        using var snapshot = new MemoryStream((int)Math.Min(maxFileBytes, 1024L * 1024L));
        var buffer = new byte[81920];
        long total = 0;
        while (true) {
            int read = source.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            total = checked(total + read);
            if (total > maxFileBytes) {
                throw new IOException("Corpus input exceeds the configured byte limit.");
            }
            snapshot.Write(buffer, 0, read);
        }
        return snapshot.ToArray();
    }
}

internal sealed class CorpusInputChangedException : IOException {
    internal CorpusInputChangedException()
        : base("Corpus input changed after classification; the recorded hash was not parsed.") { }
}
