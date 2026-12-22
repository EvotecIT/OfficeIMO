using System.Globalization;
using System.Text;
using OfficeIMO.Benchmarks;
using OfficeIMO.Pdf;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

public readonly record struct PdfReadObservation(
    int PageCount,
    int TextLength,
    int ReportMarkerCount,
    long CharacterChecksum,
    string NormalizedText);

internal sealed record PdfExpectedPage(IReadOnlyList<string> RequiredFragments);

internal static partial class PdfBenchmarkValidation {
    /// <summary>
    /// Runs <paramref name="validate"/> outside timing and records the outcome for the benchmark evidence catalog.
    /// <paramref name="library"/> is the id declared in Build/benchmark-declarations.json.
    /// </summary>
    internal static void Record(string library, string caseName, string detail, Action validate) {
        try {
            validate();
        } catch (Exception exception) {
            BenchmarkOutputValidationLog.Failed(library, detail + ": " + exception.Message, caseName);
            throw;
        }

        BenchmarkOutputValidationLog.Passed(library, detail, caseName);
    }

    /// <summary>Maps a benchmark lane name to the library id declared in Build/benchmark-declarations.json.</summary>
    internal static string LibraryId(string lane) => lane switch {
        "IText" => "iText",
        "ITextPdfHtml" => "iText pdfHTML",
        "PdfSharp" => "PDFsharp",
        "OnePdf" or "OnePdfParallel" or "OnePdfLayout" => "OnePDF",
        "MiPdf" => "miPDFlib",
        "Meziantou" => "Meziantou.Framework.Pdf",
        _ => lane
    };

    /// <summary>Maps a benchmark lane name to the case declared for it in Build/benchmark-declarations.json.</summary>
    internal static string CaseId(string lane) => lane switch {
        "OnePdfParallel" => "Parallel",
        "OnePdfLayout" => "Layout",
        _ => "Default"
    };

    internal static PdfReadObservation ValidateGenerated(byte[] bytes, PdfBenchmarkScenario scenario, string engine) {
        if (bytes.Length < 5 || !bytes.AsSpan(0, 4).SequenceEqual("%PDF"u8)) {
            throw new InvalidDataException($"{engine} did not produce a PDF header for {scenario.Scale}.");
        }

        PdfReadObservation observation = ReadWithPdfPig(bytes, out IReadOnlyList<string> normalizedPages);
        ValidateRead(observation, scenario, engine);
        ValidateScenarioPages(normalizedPages, scenario, engine);
        return observation;
    }

    internal static void ValidateTaggedStructure(byte[] bytes, string engine, PdfBenchmarkScenario scenario) {
        using var input = new MemoryStream(bytes, writable: false);
        using var document = OfficeIMO.Pdf.PdfDocument.Load(input);
        PdfDocumentInfo info = document.Inspect();
        PdfTaggedContentInfo? tagged = info.TaggedContent;
        if (!info.HasTaggedContent ||
            tagged == null ||
            !string.Equals(info.CatalogLanguage, "en-US", StringComparison.OrdinalIgnoreCase) ||
            tagged.Marked != true ||
            tagged.StructureElements.Count == 0 ||
            tagged.MarkedContentReferenceCount == 0 ||
            !tagged.HasDocumentStructureElement ||
            tagged.ParentTreeEntryCount != scenario.PageCount) {
            throw new InvalidDataException($"{engine} did not preserve a complete tagged-document structure tree.");
        }

        int columnCount = scenario.TableRows(1)[0].Length;
        var exactRoleCounts = new Dictionary<string, int>(StringComparer.Ordinal) {
            ["Document"] = 1,
            ["H1"] = scenario.PageCount,
            ["Table"] = scenario.PageCount,
            ["TR"] = scenario.PageCount * (scenario.RowsPerPage + 1),
            ["TH"] = scenario.PageCount * columnCount,
            ["TD"] = scenario.PageCount * scenario.RowsPerPage * columnCount
        };
        foreach (KeyValuePair<string, int> role in exactRoleCounts) {
            string requiredType = role.Key;
            int expectedCount = role.Value;
            tagged.StructureTypeCounts.TryGetValue(requiredType, out int actualCount);
            if (actualCount != expectedCount) {
                throw new InvalidDataException(
                    $"{engine} preserved {actualCount} {requiredType} accessibility elements; expected {expectedCount}.");
            }
        }

        tagged.StructureTypeCounts.TryGetValue("Figure", out int figureCount);
        if (figureCount < scenario.PageCount) {
            throw new InvalidDataException(
                $"{engine} preserved {figureCount} Figure accessibility elements; expected at least {scenario.PageCount}.");
        }
        if (!tagged.FiguresHaveAlternateText) {
            throw new InvalidDataException($"{engine} did not preserve alternate text for every tagged Figure element.");
        }

        tagged.StructureTypeCounts.TryGetValue("P", out int paragraphCount);
        int minimumParagraphCount = scenario.PageCount * scenario.ParagraphsPerPage;
        if (paragraphCount < minimumParagraphCount) {
            throw new InvalidDataException(
                $"{engine} preserved {paragraphCount} paragraph accessibility elements; expected at least {minimumParagraphCount}.");
        }
    }

    internal static void ValidateRead(PdfReadObservation observation, PdfBenchmarkScenario scenario, string engine) {
        if (observation.PageCount != scenario.PageCount) {
            throw new InvalidDataException(
                $"{engine} produced or observed {observation.PageCount} pages for {scenario.Scale}; " +
                $"expected {scenario.PageCount}.");
        }

        if (observation.ReportMarkerCount != scenario.PageCount) {
            throw new InvalidDataException(
                $"{engine} observed {observation.ReportMarkerCount} report markers for {scenario.Scale}; " +
                $"expected {scenario.PageCount}.");
        }

        int minimumTextLength = scenario.PageCount * 100;
        if (observation.TextLength < minimumTextLength || observation.CharacterChecksum == 0L) {
            throw new InvalidDataException(
                $"{engine} under-read the {scenario.Scale} payload: " +
                $"length={observation.TextLength}, checksum={observation.CharacterChecksum}.");
        }

        ValidateScenarioContent(observation.NormalizedText, scenario, engine);
    }

    internal static PdfReadObservation ReadWithPdfPig(byte[] bytes) => ReadWithPdfPig(bytes, out _);

    private static PdfReadObservation ReadWithPdfPig(byte[] bytes, out IReadOnlyList<string> normalizedPages) {
        using var stream = new MemoryStream(bytes, writable: false);
        using UglyToad.PdfPig.PdfDocument document = UglyToad.PdfPig.PdfDocument.Open(stream);
        var text = new StringBuilder();
        var pages = new List<string>(document.NumberOfPages);
        foreach (var page in document.GetPages()) {
            string pageText = ContentOrderTextExtractor.GetText(page);
            pages.Add(Normalize(pageText));
            text.Append(pageText);
            text.Append('\n');
        }

        normalizedPages = pages;
        return Observe(document.NumberOfPages, text.ToString());
    }

    internal static PdfReadObservation Observe(int pageCount, string text) {
        string normalized = Normalize(text);
        int markerCount = CountOccurrences(normalized, "BENCHMARKREPORT");
        long checksum = 0L;
        foreach (char value in normalized) {
            checksum = unchecked((checksum * 31L) + value);
        }

        return new PdfReadObservation(pageCount, normalized.Length, markerCount, checksum, normalized);
    }

    internal static PdfExpectedPage ExpectedPage(PdfBenchmarkScenario scenario, int pageNumber) {
        var fragments = new List<string>(scenario.ParagraphsPerPage + scenario.RowsPerPage + 2) {
            Normalize(scenario.PageTitle(pageNumber))
        };
        for (int paragraph = 0; paragraph < scenario.ParagraphsPerPage; paragraph++) {
            fragments.Add(Normalize(scenario.Narrative(pageNumber, paragraph)));
        }
        foreach (string[] row in scenario.TableRows(pageNumber)) {
            fragments.Add(Normalize(string.Concat(row)));
        }
        return new PdfExpectedPage(fragments);
    }

    internal static void ValidatePageContent(string actualText, PdfExpectedPage expected, string context) {
        string actual = Normalize(actualText);
        foreach (string fragment in expected.RequiredFragments) {
            if (actual.IndexOf(fragment, StringComparison.Ordinal) < 0) {
                throw new InvalidDataException($"{context} did not preserve required content '{fragment}'.");
            }
        }
    }

    internal static void ValidateScenarioPages(
        IReadOnlyList<string> actualPages,
        PdfBenchmarkScenario scenario,
        string engine) {
        if (actualPages.Count != scenario.PageCount) {
            throw new InvalidDataException(
                $"{engine} exposed {actualPages.Count} page payloads for {scenario.Scale}; expected {scenario.PageCount}.");
        }

        for (int page = 1; page <= scenario.PageCount; page++) {
            ValidatePageContent(
                actualPages[page - 1],
                ExpectedPage(scenario, page),
                $"{engine} page {page}");
        }
    }

    internal static void ValidateScenarioContent(string actual, PdfBenchmarkScenario scenario, string engine) {
        actual = Normalize(actual);
        var requiredCounts = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int page = 1; page <= scenario.PageCount; page++) {
            foreach (string fragment in ExpectedPage(scenario, page).RequiredFragments) {
                requiredCounts.TryGetValue(fragment, out int count);
                requiredCounts[fragment] = count + 1;
            }
        }

        foreach (KeyValuePair<string, int> required in requiredCounts) {
            string fragment = required.Key;
            int requiredCount = required.Value;
            int actualCount = CountOccurrences(actual, fragment);
            if (actualCount < requiredCount) {
                throw new InvalidDataException(
                    $"{engine} preserved {actualCount} of {requiredCount} required occurrences for '{fragment}'.");
            }
        }
    }

    internal static void ValidateTableScenarioContent(string actual, PdfBenchmarkScenario scenario, string engine) {
        actual = Normalize(actual);
        for (int page = 1; page <= scenario.PageCount; page++) {
            foreach (string[] row in scenario.TableRows(page).Skip(1)) {
                string exactFragment = Normalize(string.Concat(row));
                string semanticFragment = string.Concat(row.Select(NormalizeTableCell));
                if (actual.IndexOf(exactFragment, StringComparison.Ordinal) < 0 &&
                    actual.IndexOf(semanticFragment, StringComparison.Ordinal) < 0) {
                    throw new InvalidDataException(
                        $"{engine} did not preserve required table row '{exactFragment}'.");
                }
            }
        }
    }

    private static string NormalizeTableCell(string value) {
        if (decimal.TryParse(value, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal number)) {
            return Normalize(number.ToString("G29", CultureInfo.InvariantCulture));
        }

        return Normalize(value);
    }

    internal static string Normalize(string value) {
        var normalized = new StringBuilder(value.Length);
        foreach (char character in value) {
            if (char.IsLetterOrDigit(character)) {
                normalized.Append(char.ToUpperInvariant(character));
            }
        }

        return normalized.ToString();
    }

    private static int CountOccurrences(string value, string marker) {
        int count = 0;
        int offset = 0;
        while ((offset = value.IndexOf(marker, offset, StringComparison.Ordinal)) >= 0) {
            count++;
            offset += marker.Length;
        }

        return count;
    }
}
