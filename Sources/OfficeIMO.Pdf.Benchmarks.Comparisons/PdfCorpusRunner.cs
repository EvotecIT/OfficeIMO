using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Diagnostics;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;
using OfficePdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

internal static partial class PdfCorpusRunner {
    private static readonly JsonSerializerOptions JsonOptions = new() {
        PropertyNameCaseInsensitive = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        WriteIndented = true
    };

    internal static async Task<int> RunAsync(string[] args) {
        string repositoryRoot = GetOption(args, "--repo-root") ?? FindRepositoryRoot();
        string manifestPath = Path.GetFullPath(
            GetOption(args, "--manifest") ??
            Path.Combine(repositoryRoot, "Sources", "OfficeIMO.Pdf.Benchmarks.Comparisons", "Corpus", "pdf-corpus.json"));
        string outputDirectory = Path.GetFullPath(
            GetOption(args, "--output") ??
            Path.Combine(repositoryRoot, "Ignore", "Benchmarks", "PdfComparisons", "corpus"));
        bool download = HasOption(args, "--download");
        bool skipManipulation = HasOption(args, "--skip-manipulation");
        string? additionalManifestPath = GetOption(args, "--additional-manifest");

        PdfCorpusManifest manifest = await ReadManifestAsync(manifestPath).ConfigureAwait(false);
        var entries = new List<PdfCorpusEntry>(manifest.Entries);
        if (!string.IsNullOrWhiteSpace(additionalManifestPath)) {
            PdfCorpusManifest additionalManifest = await ReadManifestAsync(Path.GetFullPath(additionalManifestPath!))
                .ConfigureAwait(false);
            entries.AddRange(additionalManifest.Entries);
        }
        ValidateEntryIds(entries);

        string filesDirectory = Path.Combine(outputDirectory, "files");
        string diagnosticsDirectory = Path.Combine(outputDirectory, "diagnostics");
        Directory.CreateDirectory(filesDirectory);
        Directory.CreateDirectory(diagnosticsDirectory);
        string? only = GetOption(args, "--only");
        if (!string.IsNullOrWhiteSpace(only)) {
            var selectedIds = new HashSet<string>(
                only.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries),
                StringComparer.OrdinalIgnoreCase);
            if (selectedIds.Count == 0) {
                throw new ArgumentException("--only requires at least one corpus entry ID.", nameof(args));
            }
            string[] missingIds = selectedIds
                .Where(selectedId => !entries.Any(entry => string.Equals(entry.Id, selectedId, StringComparison.OrdinalIgnoreCase)))
                .OrderBy(static id => id, StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (missingIds.Length > 0) {
                throw new ArgumentException(
                    $"Unknown corpus entries requested by --only: {string.Join(", ", missingIds)}.",
                    nameof(args));
            }
            entries = entries.Where(entry => selectedIds.Contains(entry.Id)).ToList();
        }

        var results = new List<PdfCorpusResult>(entries.Count);
        using var client = new HttpClient { Timeout = TimeSpan.FromMinutes(5) };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("OfficeIMO-Pdf-Corpus/1.0");
        foreach (PdfCorpusEntry entry in entries) {
            PdfCorpusResult result;
            try {
                string path = await ResolveArtifactAsync(entry, repositoryRoot, filesDirectory, download, client)
                    .ConfigureAwait(false);
                result = ValidateEntry(entry, path, skipManipulation, diagnosticsDirectory);
            } catch (Exception exception) {
                string unresolvedPath = entry.SourcePath ?? entry.Url ?? entry.Generator ?? string.Empty;
                result = new PdfCorpusResult(
                    entry.Id,
                    entry.Producer,
                    entry.Tier,
                    entry.SourceKind,
                    unresolvedPath,
                    0,
                    string.Empty,
                    entry.Features,
                    new PdfCorpusReadResult(false, "unavailable", 0, 0, 0, 0, exception.ToString()),
                    new PdfCorpusManipulationResult(false, "NotRun", 0, 0, 0, Array.Empty<string>(), "Read validation did not complete."));
            }

            results.Add(result);
            string outcome = !result.Read.Success || result.Manipulation.IsFailure
                ? "FAIL"
                : result.Manipulation.Status == "Blocked"
                    ? "BLOCK"
                    : "PASS";
            Console.WriteLine(
                $"{outcome,-5} " +
                $"{result.Id,-40} pages={result.Read.PageCount,4} " +
                $"recall={result.Read.TokenRecall:P1} " +
                $"read={result.Read.ElapsedMilliseconds:N1}ms " +
                $"alloc={result.Read.AllocatedBytes:N0} bytes={result.Bytes:N0}");
            if (!result.Read.Success) {
                Console.WriteLine("  read: " + result.Read.Error);
            }
            if (result.Read.Semantics is PdfCorpusSemanticObservation semantics) {
                Console.WriteLine(
                    $"  semantics: tables={semantics.Tables:N0} images={semantics.Images:N0} " +
                    $"regions={semantics.ImageRegions:N0} figures={semantics.Figures:N0} " +
                    $"vectors={semantics.VectorPrimitives:N0}");
            }
            if (!result.Manipulation.Success) {
                Console.WriteLine($"  manipulation [{result.Manipulation.Status}]: {result.Manipulation.Error}");
            }
        }

        var report = new PdfCorpusReport(
            3,
            DateTimeOffset.UtcNow,
            RuntimeInformation.FrameworkDescription,
            RuntimeInformation.OSDescription,
            results,
            BuildClassSummaries(results));
        string reportPath = Path.Combine(outputDirectory, "pdf-corpus-compatibility.json");
        await File.WriteAllTextAsync(reportPath, JsonSerializer.Serialize(report, JsonOptions)).ConfigureAwait(false);
        Console.WriteLine($"Corpus report: {reportPath}");
        return report.Success ? 0 : 2;
    }

    private static PdfCorpusResult ValidateEntry(
        PdfCorpusEntry entry,
        string path,
        bool skipManipulation,
        string diagnosticsDirectory) {
        byte[] bytes = File.ReadAllBytes(path);
        if (!HasPdfHeader(bytes)) {
            throw new InvalidDataException($"{entry.Id} has no PDF header in its first 1024 bytes.");
        }

        string sha256 = Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant();
        if (!string.IsNullOrWhiteSpace(entry.Sha256) &&
            !string.Equals(entry.Sha256, sha256, StringComparison.OrdinalIgnoreCase)) {
            throw new InvalidDataException(
                $"{entry.Id} SHA-256 mismatch. Expected {entry.Sha256}, observed {sha256}.");
        }

        IReadOnlyList<string> oraclePages = Array.Empty<string>();
        IReadOnlyList<string> officePages = Array.Empty<string>();
        string oracle = "unavailable";
        OfficeIMO.Pdf.PdfDocumentReadResult? officeDocument = null;
        PdfCorpusSemanticObservation? semanticObservation = null;
        OfficeIMO.Pdf.PdfLoadOptions readOptions = new() {
            IncludeArtifactText = true,
            Password = entry.Password
        };
        PdfCorpusReadResult read;
        double recall = 0D;
        double readElapsedMilliseconds = 0D;
        long readAllocatedBytes = 0L;
        try {
            (oraclePages, oracle) = ReadOracleByPage(bytes, entry.Password);
            long allocatedBefore = GC.GetAllocatedBytesForCurrentThread();
            var stopwatch = Stopwatch.StartNew();
            try {
                officeDocument = PdfDocumentReaders.ReadOfficeImoStructured(bytes, readOptions);
                officePages = officeDocument.Pages
                    .Select(static page => string.Join('\n', page.TextBlocks.Select(static block => block.Text)))
                    .ToArray();
                semanticObservation = CreateSemanticObservation(officeDocument);
            } finally {
                stopwatch.Stop();
                readElapsedMilliseconds = stopwatch.Elapsed.TotalMilliseconds;
                readAllocatedBytes = Math.Max(0L, GC.GetAllocatedBytesForCurrentThread() - allocatedBefore);
            }
            File.WriteAllText(
                GetEntryOutputPath(diagnosticsDirectory, entry.Id, "." + oracle + ".txt"),
                string.Join("\n\f\n", oraclePages));
            File.WriteAllText(
                GetEntryOutputPath(diagnosticsDirectory, entry.Id, ".officeimo.txt"),
                string.Join("\n\f\n", officePages));
            if (entry.ExpectedPages.HasValue && oraclePages.Count != entry.ExpectedPages.Value) {
                throw new InvalidDataException(
                    $"{entry.Id} has {oraclePages.Count} pages; expected {entry.ExpectedPages.Value}.");
            }
            if (officePages.Count != oraclePages.Count) {
                throw new InvalidDataException(
                    $"OfficeIMO observed {officePages.Count} pages while PdfPig observed {oraclePages.Count}.");
            }
            recall = TokenRecall(oraclePages, officePages);
            ValidateRequiredText(entry, oraclePages, officePages);
            ValidateExpectedText(entry, officePages);
            ValidatePageExpectations(entry, officeDocument);

            if (recall < entry.MinimumTokenRecall) {
                using var debugInput = new MemoryStream(bytes, writable: false);
                using OfficePdfDocument debugDocument = OfficePdfDocument.Load(debugInput, readOptions);
                WriteSpanDiagnostics(bytes, readOptions, diagnosticsDirectory, entry.Id);
                File.WriteAllText(
                    GetEntryOutputPath(diagnosticsDirectory, entry.Id, ".officeimo.debug.txt"),
                    debugDocument.Debug(new OfficeIMO.Pdf.PdfDebuggerOptions {
                        IncludeDecodedStreamPreviews = true,
                        MaxDecodedStreamPreviewBytes = 64 * 1024
                    }).ToText());
                read = new PdfCorpusReadResult(
                    false,
                    oracle,
                    officePages.Count,
                    officePages.Sum(static text => text.Length),
                    oraclePages.Sum(static text => text.Length),
                    recall,
                    $"OfficeIMO token recall {recall:P2} is below the {entry.MinimumTokenRecall:P2} corpus threshold.",
                    readElapsedMilliseconds,
                    readAllocatedBytes,
                    semanticObservation);
                return CreateResult(entry, path, bytes.Length, sha256, read,
                    new PdfCorpusManipulationResult(false, "NotRun", 0, 0, 0, Array.Empty<string>(), "Read validation failed."));
            }

            read = new PdfCorpusReadResult(
                true,
                oracle,
                officePages.Count,
                officePages.Sum(static text => text.Length),
                oraclePages.Sum(static text => text.Length),
                recall,
                null,
                readElapsedMilliseconds,
                readAllocatedBytes,
                semanticObservation);
        } catch (Exception exception) {
            if (officeDocument is not null) {
                WriteSpanDiagnostics(bytes, readOptions, diagnosticsDirectory, entry.Id);
            }
            read = new PdfCorpusReadResult(
                false,
                oracle,
                officePages.Count,
                officePages.Sum(static text => text.Length),
                oraclePages.Sum(static text => text.Length),
                recall,
                exception.ToString(),
                readElapsedMilliseconds,
                readAllocatedBytes,
                semanticObservation);
            return CreateResult(entry, path, bytes.Length, sha256, read,
                new PdfCorpusManipulationResult(false, "NotRun", 0, 0, 0, Array.Empty<string>(), "Read validation failed."));
        }

        PdfCorpusManipulationResult manipulation = skipManipulation
            ? new PdfCorpusManipulationResult(true, "Skipped", 0, 0, 0, Array.Empty<string>(), null)
            : entry.Password is not null
                ? new PdfCorpusManipulationResult(true, "Skipped", 0, 0, 0, Array.Empty<string>(),
                    "Password-protected sources are read-only in this lane.")
                : ValidateManipulation(bytes, oraclePages, oracle);
        return CreateResult(entry, path, bytes.Length, sha256, read, manipulation);
    }

    private static IReadOnlyList<PdfCorpusClassSummary> BuildClassSummaries(IReadOnlyList<PdfCorpusResult> results) {
        var summaries = new List<PdfCorpusClassSummary>();
        summaries.AddRange(results
            .GroupBy(static result => string.IsNullOrWhiteSpace(result.Tier) ? "unspecified" : result.Tier, StringComparer.OrdinalIgnoreCase)
            .OrderBy(static group => group.Key, StringComparer.OrdinalIgnoreCase)
            .Select(static group => CreateClassSummary("tier", group.Key, group)));
        summaries.AddRange(results
            .SelectMany(static result => result.Features
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Select(feature => (Feature: feature, Result: result)))
            .GroupBy(static item => item.Feature, StringComparer.OrdinalIgnoreCase)
            .OrderBy(static group => group.Key, StringComparer.OrdinalIgnoreCase)
            .Select(static group => CreateClassSummary("feature", group.Key, group.Select(static item => item.Result))));
        return summaries.AsReadOnly();
    }

    private static PdfCorpusClassSummary CreateClassSummary(
        string dimension,
        string name,
        IEnumerable<PdfCorpusResult> source) {
        PdfCorpusResult[] results = source.ToArray();
        int totalPages = results.Sum(static result => result.Read.PageCount);
        double elapsed = results.Sum(static result => result.Read.ElapsedMilliseconds);
        long allocated = results.Sum(static result => result.Read.AllocatedBytes);
        int failedReads = results.Count(static result => !result.Read.Success);
        return new PdfCorpusClassSummary(
            dimension,
            name,
            results.Length,
            results.Length - failedReads,
            failedReads,
            results.Count(static result => string.Equals(result.Manipulation.Status, "Blocked", StringComparison.Ordinal)),
            results.Count(static result => string.Equals(result.Manipulation.Status, "Failed", StringComparison.Ordinal)),
            totalPages,
            elapsed,
            allocated,
            results.Length == 0 ? 0D : (double)failedReads / results.Length,
            totalPages == 0 ? 0D : elapsed / totalPages,
            totalPages == 0 ? 0D : (double)allocated / totalPages);
    }

    private static void ValidateRequiredText(
        PdfCorpusEntry entry,
        IReadOnlyList<string> oraclePages,
        IReadOnlyList<string> officePages) {
        if (entry.RequiredText.Count == 0) {
            return;
        }

        string oracleText = string.Join('\n', oraclePages);
        string officeText = string.Join('\n', officePages);
        foreach (string requiredText in entry.RequiredText) {
            if (!oracleText.Contains(requiredText, StringComparison.OrdinalIgnoreCase)) {
                throw new InvalidDataException(
                    $"{entry.Id} independent extraction did not contain required text '{requiredText}'.");
            }
            if (!officeText.Contains(requiredText, StringComparison.OrdinalIgnoreCase)) {
                throw new InvalidDataException(
                    $"OfficeIMO did not recover required text '{requiredText}' from {entry.Id}.");
            }
        }
    }

    private static void WriteSpanDiagnostics(
        byte[] bytes,
        OfficeIMO.Pdf.PdfLoadOptions? readOptions,
        string diagnosticsDirectory,
        string entryId) {
        const int maxSpans = 10_000;
        using var documentStream = new MemoryStream(bytes, writable: false);
        using OfficeIMO.Pdf.PdfDocument document = OfficeIMO.Pdf.PdfDocument.Load(documentStream, readOptions);
        using var writer = new StreamWriter(GetEntryOutputPath(diagnosticsDirectory, entryId, ".officeimo.spans.txt"));
        int written = 0;
        for (int pageIndex = 0; pageIndex < document.Pages.Count && written < maxSpans; pageIndex++) {
            writer.WriteLine($"PAGE {pageIndex + 1}");
            foreach (OfficeIMO.Pdf.PdfTextSpan span in document.Pages[pageIndex].GetTextSpans()) {
                writer.WriteLine(
                    $"X={span.X:F3} Y={span.Y:F3} A={span.Advance:F3} S={span.FontSize:F3} " +
                    $"F={span.FontResource} B={span.BaseFont ?? "-"} T={JsonSerializer.Serialize(span.Text)}");
                written++;
                if (written >= maxSpans) {
                    writer.WriteLine($"TRUNCATED after {maxSpans} spans");
                    break;
                }
            }
        }
    }

    private static PdfCorpusManipulationResult ValidateManipulation(
        byte[] source,
        IReadOnlyList<string> oraclePages,
        string oracle) {
        try {
            int[] selectedPages = oraclePages.Count switch {
                0 => Array.Empty<int>(),
                1 => new[] { 1 },
                2 => new[] { 2, 1 },
                _ => new[] { oraclePages.Count, (oraclePages.Count + 1) / 2, 1 }
            };
            if (selectedPages.Length == 0) {
                throw new InvalidDataException("The source PDF contains no pages.");
            }

            byte[] selected = PdfManipulationEngines.SelectWithOfficeImo(source, selectedPages);
            IReadOnlyList<string> expected = selectedPages.Select(page => oraclePages[page - 1]).ToArray();
            ValidateManipulatedText("selection", selected, expected, oracle);

            byte[][] split = PdfManipulationEngines.SplitWithOfficeImo(selected, 1);
            if (split.Length != selectedPages.Length) {
                throw new InvalidDataException(
                    $"Split returned {split.Length} documents; expected {selectedPages.Length}.");
            }
            for (int index = 0; index < split.Length; index++) {
                ValidateManipulatedText("split page " + (index + 1), split[index], new[] { expected[index] }, oracle);
            }

            byte[] merged = PdfManipulationEngines.MergeWithOfficeImo(split);
            ValidateManipulatedText("merge", merged, expected, oracle);
            return new PdfCorpusManipulationResult(
                true,
                "Passed",
                selectedPages.Length,
                split.Length,
                expected.Count,
                Array.Empty<string>(),
                null);
        } catch (OfficeIMO.Pdf.PdfMutationBlockedException exception) {
            return new PdfCorpusManipulationResult(
                false,
                "Blocked",
                0,
                0,
                0,
                exception.Plan.BlockerCodes,
                exception.Message);
        } catch (Exception exception) {
            return new PdfCorpusManipulationResult(
                false,
                "Failed",
                0,
                0,
                0,
                Array.Empty<string>(),
                exception.ToString());
        }
    }

    private static void ValidateManipulatedText(
        string operation,
        byte[] pdf,
        IReadOnlyList<string> expectedPages,
        string oracle) {
        // Compare outputs with the extractor that produced the source baseline.
        IReadOnlyList<string> actualPages = oracle == "itext"
            ? ReadITextByPage(pdf, null)
            : ReadPdfPigByPage(pdf, null);
        if (actualPages.Count != expectedPages.Count) {
            throw new InvalidDataException(
                $"OfficeIMO {operation} produced {actualPages.Count} pages; expected {expectedPages.Count}.");
        }

        double recall = TokenRecall(expectedPages, actualPages);
        if (recall < 0.98D) {
            throw new InvalidDataException(
                $"OfficeIMO {operation} retained only {recall:P2} of the independently extracted source tokens.");
        }
    }

    private static PdfCorpusResult CreateResult(
        PdfCorpusEntry entry,
        string path,
        long bytes,
        string sha256,
        PdfCorpusReadResult read,
        PdfCorpusManipulationResult manipulation) =>
        new(entry.Id, entry.Producer, entry.Tier, entry.SourceKind, path, bytes, sha256, entry.Features, read, manipulation);

    private static (IReadOnlyList<string> Pages, string Oracle) ReadOracleByPage(byte[] bytes, string? password = null) {
        try {
            return (ReadPdfPigByPage(bytes, password), "pdfpig");
        } catch {
            return (ReadITextByPage(bytes, password), "itext");
        }
    }

    private static IReadOnlyList<string> ReadPdfPigByPage(byte[] bytes, string? password) {
        using var stream = new MemoryStream(bytes, writable: false);
        using UglyToad.PdfPig.PdfDocument document = UglyToad.PdfPig.PdfDocument.Open(
            stream,
            new UglyToad.PdfPig.ParsingOptions { Password = password ?? string.Empty });
        return document.GetPages().Select(static page => ContentOrderTextExtractor.GetText(page)).ToArray();
    }

    private static IReadOnlyList<string> ReadITextByPage(byte[] bytes, string? password) {
        using var stream = new MemoryStream(bytes, writable: false);
        var properties = new iText.Kernel.Pdf.ReaderProperties();
        if (password is not null) {
            properties.SetPassword(System.Text.Encoding.UTF8.GetBytes(password));
        }
        using var reader = new iText.Kernel.Pdf.PdfReader(stream, properties);
        using var document = new iText.Kernel.Pdf.PdfDocument(reader);
        var pages = new string[document.GetNumberOfPages()];
        for (int page = 1; page <= pages.Length; page++) {
            pages[page - 1] = iText.Kernel.Pdf.Canvas.Parser.PdfTextExtractor.GetTextFromPage(
                document.GetPage(page),
                new iText.Kernel.Pdf.Canvas.Parser.Listener.LocationTextExtractionStrategy());
        }
        return pages;
    }

    internal static double TokenRecall(IReadOnlyList<string> expectedPages, IReadOnlyList<string> actualPages) {
        long expectedTokenCount = 0;
        long matchedTokenCount = 0;
        int pages = Math.Min(expectedPages.Count, actualPages.Count);
        for (int index = 0; index < pages; index++) {
            string[] expected = Tokens(expectedPages[index]);
            string[] actual = Tokens(actualPages[index]);
            expectedTokenCount += expected.Length;
            var actualCounts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (string token in actual) {
                actualCounts.TryGetValue(token, out int count);
                actualCounts[token] = count + 1;
            }
            foreach (string token in expected) {
                if (actualCounts.TryGetValue(token, out int count) && count > 0) {
                    matchedTokenCount++;
                    actualCounts[token] = count - 1;
                }
            }
        }

        return expectedTokenCount == 0 ? 1D : matchedTokenCount / (double)expectedTokenCount;
    }

    private static string[] Tokens(string value) => TokenRegex()
        .Matches(value.Normalize())
        .Select(static match => match.Value.ToUpperInvariant())
        .ToArray();

    private static async Task<string> ResolveArtifactAsync(
        PdfCorpusEntry entry,
        string repositoryRoot,
        string filesDirectory,
        bool download,
        HttpClient client) {
        switch (entry.SourceKind.ToLowerInvariant()) {
            case "repository":
                return Path.GetFullPath(Path.Combine(repositoryRoot,
                    entry.SourcePath ?? throw new InvalidDataException($"{entry.Id} has no sourcePath.")));
            case "local":
                return Path.GetFullPath(entry.SourcePath ?? throw new InvalidDataException($"{entry.Id} has no sourcePath."));
            case "generated":
                return GenerateArtifact(entry, repositoryRoot, filesDirectory);
            case "download":
                return await ResolveDownloadedArtifactAsync(entry, repositoryRoot, filesDirectory, download, client)
                    .ConfigureAwait(false);
            default:
                throw new InvalidDataException($"Unknown PDF corpus source kind '{entry.SourceKind}'.");
        }
    }

    private static async Task<string> ResolveDownloadedArtifactAsync(
        PdfCorpusEntry entry,
        string repositoryRoot,
        string filesDirectory,
        bool download,
        HttpClient client) {
        if (entry.SourcePath is not null) {
            string committed = Path.GetFullPath(Path.Combine(repositoryRoot, entry.SourcePath));
            if (File.Exists(committed)) {
                string? committedError = GetDownloadValidationError(
                    entry,
                    await File.ReadAllBytesAsync(committed).ConfigureAwait(false));
                if (committedError is not null) {
                    throw new InvalidDataException($"Committed corpus artifact {entry.Id} is invalid: {committedError}");
                }
                return committed;
            }
        }

        string target = GetEntryOutputPath(filesDirectory, entry.Id, ".pdf");
        if (File.Exists(target)) {
            byte[] cachedPayload = await File.ReadAllBytesAsync(target).ConfigureAwait(false);
            string? cacheError = GetDownloadValidationError(entry, cachedPayload);
            if (cacheError is null) {
                return target;
            }

            if (!download) {
                throw new InvalidDataException(
                    $"Cached corpus artifact {entry.Id} is invalid: {cacheError} Re-run with --download to replace it.");
            }
        } else if (!download) {
            throw new FileNotFoundException(
                $"{entry.Id} is not prepared. Re-run with --download.", target);
        }

        byte[] payload = await client.GetByteArrayAsync(
            entry.Url ?? throw new InvalidDataException($"{entry.Id} has no URL."))
            .ConfigureAwait(false);
        string? validationError = GetDownloadValidationError(entry, payload);
        if (validationError is not null) {
            throw new InvalidDataException(
                $"Downloaded corpus artifact {entry.Id} is invalid: {validationError}");
        }

        string temporaryPath = target + "." + Guid.NewGuid().ToString("N") + ".download";
        try {
            await File.WriteAllBytesAsync(temporaryPath, payload).ConfigureAwait(false);
            File.Move(temporaryPath, target, overwrite: true);
        } finally {
            if (File.Exists(temporaryPath)) {
                File.Delete(temporaryPath);
            }
        }

        return target;
    }

    private static string? GetDownloadValidationError(PdfCorpusEntry entry, byte[] payload) {
        if (!HasPdfHeader(payload)) {
            return "the payload has no PDF header in its first 1024 bytes.";
        }

        if (string.IsNullOrWhiteSpace(entry.Sha256)) {
            return "the download manifest does not declare a SHA-256 digest.";
        }

        string observedSha256 = Convert.ToHexString(SHA256.HashData(payload)).ToLowerInvariant();
        return string.Equals(entry.Sha256, observedSha256, StringComparison.OrdinalIgnoreCase)
            ? null
            : $"SHA-256 mismatch. Expected {entry.Sha256}, observed {observedSha256}.";
    }

    // ISO 32000 readers accept bytes before the header, so offset-start files remain valid inputs.
    private static bool HasPdfHeader(byte[] bytes) =>
        bytes.AsSpan(0, Math.Min(bytes.Length, 1024)).IndexOf("%PDF-"u8) >= 0;

    private static string GenerateArtifact(PdfCorpusEntry entry, string repositoryRoot, string filesDirectory) =>
        entry.Generator switch {
            "officeimo-word-rich" => RichWordPdfCorpusGenerator.Generate(repositoryRoot, filesDirectory).PdfPath,
            "officeimo-native-large" => GenerateLargeNativePdf(filesDirectory),
            _ => throw new InvalidDataException($"Unknown PDF corpus generator '{entry.Generator}'.")
        };

    private static string GenerateLargeNativePdf(string filesDirectory) {
        string path = Path.Combine(filesDirectory, "officeimo-native-large-500-page.pdf");
        var scenario = new PdfBenchmarkScenario(
            PdfBenchmarkScale.High,
            "Large PDF reader and manipulation corpus",
            PageCount: 500,
            RowsPerPage: 4,
            ParagraphsPerPage: 1);
        File.WriteAllBytes(path, OfficeImoPdfGenerator.Generate(scenario));
        return path;
    }

    private static void ValidateEntryIds(IReadOnlyList<PdfCorpusEntry> entries) {
        var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (PdfCorpusEntry entry in entries) {
            if (!IsSafeCorpusId(entry.Id)) {
                throw new InvalidDataException(
                    "PDF corpus entry IDs must be 1-128 ASCII letters, digits, dots, underscores, or hyphens, must start with a letter or digit, and must not use a reserved Windows device name.");
            }
            if (!ids.Add(entry.Id)) {
                throw new InvalidDataException($"PDF corpus entry ID '{entry.Id}' is duplicated.");
            }
        }
    }

    private static string GetEntryOutputPath(string directory, string entryId, string suffix) {
        if (!IsSafeCorpusId(entryId)) {
            throw new InvalidDataException($"PDF corpus entry ID '{entryId}' is not safe for artifact paths.");
        }

        string root = Path.GetFullPath(directory);
        string candidate = Path.GetFullPath(Path.Combine(root, entryId + suffix));
        string relative = Path.GetRelativePath(root, candidate);
        if (Path.IsPathRooted(relative)
            || relative.Equals("..", StringComparison.Ordinal)
            || relative.StartsWith(".." + Path.DirectorySeparatorChar, StringComparison.Ordinal)
            || relative.StartsWith(".." + Path.AltDirectorySeparatorChar, StringComparison.Ordinal)) {
            throw new InvalidDataException($"PDF corpus artifact path for '{entryId}' escapes its output directory.");
        }
        return candidate;
    }

    private static bool IsSafeCorpusId(string? entryId) {
        if (string.IsNullOrWhiteSpace(entryId) || !CorpusIdRegex().IsMatch(entryId)) return false;
        string baseName = entryId.Split('.')[0];
        if (baseName.Equals("CON", StringComparison.OrdinalIgnoreCase) ||
            baseName.Equals("PRN", StringComparison.OrdinalIgnoreCase) ||
            baseName.Equals("AUX", StringComparison.OrdinalIgnoreCase) ||
            baseName.Equals("NUL", StringComparison.OrdinalIgnoreCase)) return false;
        return !(baseName.Length == 4 &&
            (baseName.StartsWith("COM", StringComparison.OrdinalIgnoreCase) ||
             baseName.StartsWith("LPT", StringComparison.OrdinalIgnoreCase)) &&
            baseName[3] is >= '1' and <= '9');
    }

    private static bool HasOption(string[] args, string option) =>
        args.Any(value => string.Equals(value, option, StringComparison.OrdinalIgnoreCase));

    private static string? GetOption(string[] args, string option) {
        for (int index = 1; index < args.Length - 1; index++) {
            if (string.Equals(args[index], option, StringComparison.OrdinalIgnoreCase)) {
                return args[index + 1];
            }
        }
        return null;
    }

    private static string FindRepositoryRoot() {
        DirectoryInfo? directory = new(Environment.CurrentDirectory);
        while (directory != null) {
            if (File.Exists(Path.Combine(directory.FullName, "OfficeIMO.slnx"))) {
                return directory.FullName;
            }
            directory = directory.Parent;
        }
        throw new DirectoryNotFoundException("Could not locate the OfficeIMO repository root.");
    }

    [GeneratedRegex(@"[\p{L}\p{Nd}]{3,}", RegexOptions.CultureInvariant)]
    private static partial Regex TokenRegex();

    [GeneratedRegex(@"\A[A-Za-z0-9][A-Za-z0-9._-]{0,127}\z", RegexOptions.CultureInvariant)]
    private static partial Regex CorpusIdRegex();

    [GeneratedRegex(@"\A[0-9A-Fa-f]{64}\z", RegexOptions.CultureInvariant)]
    private static partial Regex Sha256Regex();
}
