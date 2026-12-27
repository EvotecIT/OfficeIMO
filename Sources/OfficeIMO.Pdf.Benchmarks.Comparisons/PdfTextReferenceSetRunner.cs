#if NET10_0_OR_GREATER
using System.Globalization;
using System.Text;
using System.Text.Json;
using OnePdf;
using OnePdf.Text;
using UglyToad.PdfPig.DocumentLayoutAnalysis.PageSegmenter;
using UglyToad.PdfPig.DocumentLayoutAnalysis.ReadingOrderDetector;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Scores page text against a directory of PDFs with reference text: <c>pdf/&lt;name&gt;.pdf</c> and
/// <c>truth/&lt;name&gt;.json</c>, the layout of OnePDF's public <c>testdata/realworld</c> and <c>testdata/generated</c> sets.
/// A word is a run of non-white-space; each ideograph, kana and hangul character counts as one word. Content error is
/// the character edit distance between the sorted words of both sides over the reference length, so order does not
/// matter. Order error is the edit distance between the word sequences over the number of reference words. Distances
/// and sizes are summed before dividing, so longer pages weigh more.
/// </summary>
internal static class PdfTextReferenceSetRunner {
    private static readonly (string Name, Func<byte[], ReferenceFile, IReadOnlyList<string>> Read)[] Engines = [
        ("OfficeIMO text", OfficeImoText),
        ("OfficeIMO reading order", OfficeImoReadingOrder),
        ("OnePDF", OnePdfText),
        ("PdfPig text", PdfPigText),
        ("PdfPig layout", PdfPigLayout)
    ];

    internal static int Run(string directory, string? output, string? dumpDirectory, string? only, bool ignorePermissions) {
        ReferenceFile[] files = Directory.GetFiles(Path.Combine(directory, "truth"), "*.json")
            .Order(StringComparer.Ordinal)
            .Select(path => ReferenceFile.Load(path) with { IgnorePermissions = ignorePermissions })
            .Where(file => file.Pages.Length > 0 && (only is null || file.Name.Contains(only, StringComparison.Ordinal)))
            .ToArray();
        var scores = new Score[files.Length, Engines.Length];
        var failures = new List<string>();
        Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = 4 }, index => {
            ReferenceFile file = files[index];
            byte[] pdf = File.ReadAllBytes(Path.Combine(directory, "pdf", file.Name + ".pdf"));
            for (int engine = 0; engine < Engines.Length; engine++) {
                IReadOnlyList<string> pages;
                try {
                    pages = Engines[engine].Read(pdf, file);
                } catch (Exception exception) {
                    // A file an engine cannot read scores as empty text.
                    lock (failures) failures.Add($"{Engines[engine].Name}: {file.Name}: {exception.GetType().Name}: {exception.Message}");
                    pages = file.Pages.Select(static _ => string.Empty).ToArray();
                }
                for (int page = 0; page < file.Pages.Length; page++) {
                    scores[index, engine] += Score.Of(file.Pages[page], pages[page]);
                }
                if (dumpDirectory is not null) {
                    Directory.CreateDirectory(dumpDirectory);
                    File.WriteAllText(Path.Combine(dumpDirectory, $"{file.Name}.{Engines[engine].Name.Replace(' ', '-')}.txt"), string.Join("\n\f\n", pages));
                }
            }
        });

        var report = new StringBuilder("Each cell is content error / reading-order error in percent; lower is better.\n\n");
        if (ignorePermissions) report.Append("OfficeIMO read files that deny text extraction too (--ignore-permissions).\n\n");
        AppendTable(report, "Category", files.GroupBy(static file => file.Category).OrderBy(static group => group.Key, StringComparer.Ordinal)
            .Select(static group => (group.Key, group.ToArray())).Append(("all", files)), files, scores);
        report.Append('\n');
        AppendTable(report, "File", files.Select(static file => (file.Name, new[] { file })), files, scores);
        foreach (string failure in failures.Order(StringComparer.Ordinal)) report.Append("\n- ").Append(failure);
        if (failures.Count > 0) report.Append('\n');
        Console.Write(report.ToString());
        if (output is not null) {
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(output))!);
            File.WriteAllText(output, report.ToString());
        }
        return 0;
    }

    private static void AppendTable(StringBuilder report, string heading, IEnumerable<(string Name, ReferenceFile[] Files)> rows,
        ReferenceFile[] files, Score[,] scores) {
        report.Append($"| {heading} | Files | ").AppendJoin(" | ", Engines.Select(static engine => engine.Name)).Append(" |\n| --- | ---: |");
        foreach (var _ in Engines) report.Append(" ---: |");
        report.Append('\n');
        foreach ((string name, ReferenceFile[] selected) in rows) {
            report.Append($"| {name} | {selected.Length} |");
            for (int engine = 0; engine < Engines.Length; engine++) {
                Score sum = default;
                foreach (ReferenceFile file in selected) sum += scores[Array.IndexOf(files, file), engine];
                report.Append($" {sum} |");
            }
            report.Append('\n');
        }
    }

    private static IReadOnlyList<string> OfficeImoText(byte[] pdf, ReferenceFile file) {
        using global::OfficeIMO.Pdf.PdfDocument document = LoadOfficeImo(pdf, file);
        return file.Select(document.Pages.Count, page => document.Pages[page].ExtractText());
    }

    private static IReadOnlyList<string> OfficeImoReadingOrder(byte[] pdf, ReferenceFile file) {
        using global::OfficeIMO.Pdf.PdfDocument document = LoadOfficeImo(pdf, file);
        return file.Select(document.Pages.Count, page => {
            PdfLoadOptions options = OfficeImoOptions(file);
            options.PageSelector = OfficePageSelector.From(page + 1);
            return document.Read(options).Text;
        });
    }

    private static global::OfficeIMO.Pdf.PdfDocument LoadOfficeImo(byte[] pdf, ReferenceFile file) =>
        global::OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(pdf, writable: false), OfficeImoOptions(file));

    private static PdfLoadOptions OfficeImoOptions(ReferenceFile file) => new() {
        Password = file.Password,
        PermissionPolicy = file.IgnorePermissions ? PdfPermissionPolicy.IgnoreRestrictions : PdfPermissionPolicy.Enforce,
        // The reference text contains running heads and page numbers, but no form values.
        IncludeArtifactText = true,
        IncludeFormWidgets = false,
        IncludeImages = false
    };

    private static IReadOnlyList<string> OnePdfText(byte[] pdf, ReferenceFile file) {
        using global::OnePdf.PdfDocument document = global::OnePdf.PdfDocument.Open(pdf, new PdfOpenOptions { Password = file.Password });
        IReadOnlyList<PdfPageText> pages = document.ExtractText(new PdfTextOptions { MaxDegreeOfParallelism = 1 });
        return file.Select(pages.Count, page => pages[page].Text);
    }

    private static UglyToad.PdfPig.PdfDocument OpenPdfPig(byte[] pdf, ReferenceFile file) =>
        UglyToad.PdfPig.PdfDocument.Open(pdf, new UglyToad.PdfPig.ParsingOptions {
            Password = file.Password ?? string.Empty,
            SkipMissingFonts = true,
            UseLenientParsing = true
        });

    private static IReadOnlyList<string> PdfPigText(byte[] pdf, ReferenceFile file) {
        using UglyToad.PdfPig.PdfDocument document = OpenPdfPig(pdf, file);
        return file.Select(document.NumberOfPages, page => document.GetPage(page + 1).Text);
    }

    private static IReadOnlyList<string> PdfPigLayout(byte[] pdf, ReferenceFile file) {
        using UglyToad.PdfPig.PdfDocument document = OpenPdfPig(pdf, file);
        return file.Select(document.NumberOfPages, page => {
            var words = document.GetPage(page + 1).GetWords(NearestNeighbourWordExtractor.Instance);
            var blocks = DocstrumBoundingBoxes.Instance.GetBlocks(words);
            return string.Join("\n\n", UnsupervisedReadingOrderDetector.Instance.Get(blocks).Select(static block => block.Text));
        });
    }

    private sealed record ReferenceFile(string Name, string Category, string[] Pages, int[] PageIndexes, string? Password) {
        internal bool IgnorePermissions { get; init; }

        internal static ReferenceFile Load(string path) {
            using JsonDocument json = JsonDocument.Parse(File.ReadAllBytes(path));
            JsonElement root = json.RootElement;
            string[] pages = root.GetProperty("pages").EnumerateArray().Select(static page => page.GetProperty("text").GetString()!).ToArray();
            int[] indexes = root.TryGetProperty("scoredPages", out JsonElement scored)
                ? scored.EnumerateArray().Select(static page => page.GetInt32()).ToArray()
                : Enumerable.Range(0, pages.Length).ToArray();
            string? password = null;
            if (root.TryGetProperty("passwords", out JsonElement passwords)) {
                foreach (string role in new[] { "user", "owner" }) {
                    if (string.IsNullOrEmpty(password) && passwords.TryGetProperty(role, out JsonElement value)) password = value.GetString();
                }
            }
            return new ReferenceFile(Path.GetFileNameWithoutExtension(path), root.GetProperty("category").GetString()!, pages, indexes, password);
        }

        internal IReadOnlyList<string> Select(int pageCount, Func<int, string> read) =>
            PageIndexes.Select(page => page < pageCount ? read(page) : string.Empty).ToArray();
    }

    internal readonly record struct Score(long ContentErrors, long Characters, long OrderErrors, long Words) {
        internal static Score Of(string reference, string actual) {
            string[] expectedWords = Tokenize(reference), actualWords = Tokenize(actual);
            string expectedSorted = JoinSorted(expectedWords);
            long content = EditDistance<char>(expectedSorted, JoinSorted(actualWords));
            return new Score(content, expectedSorted.Length, EditDistance<string>(expectedWords, actualWords), expectedWords.Length);
        }

        public static Score operator +(Score left, Score right) => new(left.ContentErrors + right.ContentErrors,
            left.Characters + right.Characters, left.OrderErrors + right.OrderErrors, left.Words + right.Words);

        public override string ToString() => Percent(ContentErrors, Characters) + " / " + Percent(OrderErrors, Words);

        private static string Percent(long errors, long size) =>
            (100D * errors / Math.Max(1L, size)).ToString("0.0", CultureInfo.InvariantCulture);

        private static string JoinSorted(string[] words) {
            string[] sorted = [.. words];
            Array.Sort(sorted, StringComparer.Ordinal);
            return string.Join(' ', sorted);
        }

        private static string[] Tokenize(string text) {
            var words = new List<string>();
            int start = 0, position = 0;
            foreach (Rune rune in text.EnumerateRunes()) {
                bool alone = StandsAlone(rune.Value);
                if (alone || Rune.IsWhiteSpace(rune)) {
                    if (position > start) words.Add(text[start..position]);
                    if (alone) words.Add(rune.ToString());
                    start = position + rune.Utf16SequenceLength;
                }
                position += rune.Utf16SequenceLength;
            }
            if (position > start) words.Add(text[start..]);
            return words.ToArray();
        }

        // CJK radicals to Yi-adjacent ideographs with kana and CJK punctuation, hangul syllables, compatibility
        // ideographs, full-width forms and the supplementary ideographic planes.
        private static bool StandsAlone(int value) => value is >= 0x2E80 and <= 0x9FFF or >= 0xAC00 and <= 0xD7AF or
            >= 0xF900 and <= 0xFAFF or >= 0xFF00 and <= 0xFFEF or >= 0x20000 and <= 0x3FFFF;

        /// <summary>Levenshtein distance by bit-parallel columns (Myers 1999, in Hyyrö's block form).</summary>
        internal static long EditDistance<T>(ReadOnlySpan<T> pattern, ReadOnlySpan<T> text) where T : IEquatable<T> {
            if (pattern.Length == 0 || text.Length == 0) return Math.Max(pattern.Length, text.Length);
            int blocks = (pattern.Length + 63) / 64;
            var matches = new Dictionary<T, ulong[]>();
            for (int index = 0; index < pattern.Length; index++) {
                if (!matches.TryGetValue(pattern[index], out ulong[]? bits)) matches.Add(pattern[index], bits = new ulong[blocks]);
                bits[index / 64] |= 1UL << (index % 64);
            }
            var none = new ulong[blocks];
            var positive = new ulong[blocks];
            var negative = new ulong[blocks];
            Array.Fill(positive, ulong.MaxValue);
            ulong last = 1UL << ((pattern.Length - 1) % 64);
            long distance = pattern.Length;
            foreach (T symbol in text) {
                ulong[] equal = matches.GetValueOrDefault(symbol, none);
                ulong carryPositive = 1UL, carryNegative = 0UL;
                for (int block = 0; block < blocks; block++) {
                    ulong up = positive[block], down = negative[block], same = equal[block];
                    ulong vertical = same | down;
                    same |= carryNegative;
                    ulong horizontal = (((same & up) + up) ^ up) | same;
                    ulong increase = down | ~(horizontal | up);
                    ulong decrease = up & horizontal;
                    if (block == blocks - 1) {
                        if ((increase & last) != 0) distance++;
                        else if ((decrease & last) != 0) distance--;
                    }
                    ulong nextPositive = increase >> 63, nextNegative = decrease >> 63;
                    increase = increase << 1 | carryPositive;
                    decrease = decrease << 1 | carryNegative;
                    positive[block] = decrease | ~(vertical | increase);
                    negative[block] = increase & vertical;
                    carryPositive = nextPositive;
                    carryNegative = nextNegative;
                }
            }
            return distance;
        }
    }
}
#endif
