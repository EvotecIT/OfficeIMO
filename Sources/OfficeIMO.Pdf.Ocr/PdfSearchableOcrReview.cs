using System.Collections.ObjectModel;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>Recognition evidence and a private source snapshot for reviewing a searchable layer before mutation.</summary>
/// <remarks>Selections may exclude eligible words. Rejected words cannot bypass confidence or native-text
/// overlap policy; change recognition options and prepare another review when those policies need to change.</remarks>
public sealed class PdfSearchableOcrReview {
    private readonly PdfDocument _source;
    private readonly PdfOcrMergeOptions _options;
    private readonly IReadOnlyDictionary<PdfRecognizedWord, int> _eligible;

    internal PdfSearchableOcrReview(PdfDocument source, PdfOcrMergeOptions options, PdfOcrMergeResult ocr) {
        _source = source;
        _options = options;
        Ocr = ocr;
        _eligible = ocr.Pages.SelectMany(page => page.Words.Select(word => new { Word = word, page.PageNumber }))
            .ToDictionary(item => item.Word, item => item.PageNumber);
    }

    /// <summary>Provider evidence and canonical merge decisions for the captured source.</summary>
    public PdfOcrMergeResult Ocr { get; }

    /// <summary>Returns the reviewed page size in the same visual points used by word geometry.</summary>
    public OfficePageSize GetPageSize(int pageNumber) {
        var page = Ocr.NativeDocument.Pages.SingleOrDefault(page => page.PageNumber == pageNumber)
            ?? throw new ArgumentOutOfRangeException(nameof(pageNumber), "Choose a page included in this review.");
        (double width, double height) = page.GetVisualPageSize();
        return new OfficePageSize(OfficeLength.Points(width), OfficeLength.Points(height));
    }

    /// <summary>Renders one reviewed page from the captured source, using the recognition pixel budget.</summary>
    public PdfPageRenderResult RenderPage(int pageNumber, CancellationToken cancellationToken = default) {
        if (!Ocr.Pages.Any(page => page.PageNumber == pageNumber))
            throw new ArgumentOutOfRangeException(nameof(pageNumber), "Choose a page included in this review.");
        return PdfPageImageRenderer.RenderPages(_source.GetBytesForOperation(cancellationToken),
            new PdfImageExportOptions {
                Format = global::OfficeIMO.OfficeImageExportFormat.Png, Scale = _options.Dpi / 96D,
                PageSelector = OfficePageSelector.From(pageNumber),
                MaxRasterPixels = _options.MaxPixelsPerPage, RasterOverflowBehavior = global::OfficeIMO.OfficeRasterOverflowBehavior.Throw,
                ImageCodec = _options.ImageCodec, MaxOutputBytesPerPage = _options.MaxRenderedBytesPerPage
            }, _source.ReadOptions, cancellationToken).Single();
    }

    /// <summary>Creates a searchable artifact using all words accepted by the canonical merge policy.</summary>
    public PdfSearchableOcrResult ApplyAll(CancellationToken cancellationToken = default) =>
        Apply(Ocr.Pages.SelectMany(page => page.Words), cancellationToken);

    /// <summary>Creates a searchable artifact using only the selected eligible word instances from this review.</summary>
    /// <remarks>Foreign, rejected, null, and duplicate words are rejected before mutation. An empty selection
    /// produces an unchanged source copy. This method creates an in-memory artifact; it does not publish a file.</remarks>
    public PdfSearchableOcrResult Apply(IEnumerable<PdfRecognizedWord> selectedWords, CancellationToken cancellationToken = default) {
        return ApplyCore(selectedWords, null, cancellationToken);
    }

    /// <summary>Returns selected eligible words in logical reading order without creating or modifying a PDF.</summary>
    /// <remarks>Selection validation matches <see cref="Apply"/>. Words are separated by spaces and pages by newlines.</remarks>
    public string ExtractText(IEnumerable<PdfRecognizedWord> selectedWords, CancellationToken cancellationToken = default) {
        return ExtractTextCore(selectedWords, null, cancellationToken);
    }

    /// <summary>Returns reviewed replacement text in logical reading order without modifying the PDF.</summary>
    /// <remarks>The same eligibility, nonempty text, and per-page character limits apply as for searchable PDF corrections.</remarks>
    public string ExtractText(IReadOnlyDictionary<PdfRecognizedWord, string> selectedWords, CancellationToken cancellationToken = default) {
        var corrections = ValidateCorrections(selectedWords, cancellationToken);
        return ExtractTextCore(corrections.Keys, corrections, cancellationToken);
    }

    private string ExtractTextCore(IEnumerable<PdfRecognizedWord> selectedWords,
        IReadOnlyDictionary<PdfRecognizedWord, string>? corrections, CancellationToken cancellationToken) {
        var selected = ValidateSelection(selectedWords, cancellationToken);
        var pages = new List<string>();
        foreach (var page in Ocr.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            var canonicalPage = Ocr.Document.Pages.First(item => item.PageNumber == page.PageNumber);
            var words = PdfOcrLogicalDocumentBuilder.OrderWordsForLogicalReading(
                page.Words.Where(selected.Contains).ToArray(), canonicalPage,
                _options.ReadOptions.LayoutOptions.ReadingDirection, cancellationToken);
            long characters = Math.Max(0, words.Count - 1) + words.Sum(word => (long)(corrections is null ? word.Text.Length : corrections[word].Length));
            if (characters > _options.MaxOcrTextCharactersPerPage)
                throw PdfReadLimit.Exceeded(nameof(_options.MaxOcrTextCharactersPerPage), _options.MaxOcrTextCharactersPerPage, characters);
            string text = string.Join(" ", words.Select(word => corrections is null ? word.Text : corrections[word]));
            if (text.Length > 0) pages.Add(text);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return string.Join(Environment.NewLine, pages);
    }

    /// <summary>Creates a searchable artifact from eligible words and their reviewed replacement text.</summary>
    /// <remarks>Only dictionary entries are included. Keys must be eligible words from this review. Geometry,
    /// ordering, and original provider evidence are retained; replacements do not bypass confidence or overlap policy.</remarks>
    public PdfSearchableOcrResult ApplyCorrections(IReadOnlyDictionary<PdfRecognizedWord, string> selectedWords,
        CancellationToken cancellationToken = default) {
        var corrections = ValidateCorrections(selectedWords, cancellationToken);
        return ApplyCore(corrections.Keys, corrections, cancellationToken);
    }

    private Dictionary<PdfRecognizedWord, string> ValidateCorrections(IReadOnlyDictionary<PdfRecognizedWord, string> selectedWords,
        CancellationToken cancellationToken) {
        Guard.NotNull(selectedWords, nameof(selectedWords));
        var corrections = new Dictionary<PdfRecognizedWord, string>();
        foreach (var pair in selectedWords) {
            cancellationToken.ThrowIfCancellationRequested();
            if (pair.Key == null || !_eligible.ContainsKey(pair.Key) || string.IsNullOrWhiteSpace(pair.Value))
                throw new ArgumentException("Choose eligible words and nonempty replacement text.", nameof(selectedWords));
            if (pair.Value.Length > _options.MaxOcrTextCharactersPerPage)
                throw PdfReadLimit.Exceeded(nameof(_options.MaxOcrTextCharactersPerPage), _options.MaxOcrTextCharactersPerPage, pair.Value.Length);
            corrections.Add(pair.Key, pair.Value.Trim());
        }
        return corrections;
    }

    private PdfSearchableOcrResult ApplyCore(IEnumerable<PdfRecognizedWord> selectedWords,
        IReadOnlyDictionary<PdfRecognizedWord, string>? corrections, CancellationToken cancellationToken) {
        var selected = ValidateSelection(selectedWords, cancellationToken);
        return ApplyValidated(selected, corrections, cancellationToken);
    }

    private HashSet<PdfRecognizedWord> ValidateSelection(IEnumerable<PdfRecognizedWord> selectedWords, CancellationToken cancellationToken) {
        Guard.NotNull(selectedWords, nameof(selectedWords));
        var selected = new HashSet<PdfRecognizedWord>();
        foreach (var word in selectedWords) {
            cancellationToken.ThrowIfCancellationRequested();
            if (word is null || !_eligible.ContainsKey(word))
                throw new ArgumentException("Select only eligible words belonging to this OCR review.", nameof(selectedWords));
            if (!selected.Add(word)) throw new ArgumentException("A word cannot be selected more than once.", nameof(selectedWords));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return selected;
    }

    private PdfSearchableOcrResult ApplyValidated(HashSet<PdfRecognizedWord> selected,
        IReadOnlyDictionary<PdfRecognizedWord, string>? corrections, CancellationToken cancellationToken) {
        var wordsByPage = Ocr.Pages.Select(page => new {
            page.PageNumber, Words = (IReadOnlyList<PdfRecognizedWord>)Array.AsReadOnly(page.Words.Where(selected.Contains).ToArray())
        }).Where(page => page.Words.Count > 0).ToDictionary(page => page.PageNumber, page => page.Words);
        int correctedCount = 0;
        var replacementWords = new Dictionary<PdfRecognizedWord, PdfRecognizedWord>();
        foreach (var page in wordsByPage) {
            long characters = 0;
            foreach (PdfRecognizedWord word in page.Value) {
                cancellationToken.ThrowIfCancellationRequested();
                string text = corrections != null ? corrections[word] : word.Text;
                characters += text.Length;
                if (characters > _options.MaxOcrTextCharactersPerPage)
                    throw PdfReadLimit.Exceeded(nameof(_options.MaxOcrTextCharactersPerPage), _options.MaxOcrTextCharactersPerPage, characters);
                bool changed = !string.Equals(text, word.Text, StringComparison.Ordinal);
                if (changed) correctedCount++;
                replacementWords.Add(word, changed ? new PdfRecognizedWord(text, word.X, word.Y, word.Width, word.Height,
                    word.Confidence, word.ProviderSequence, word.BlockId, word.ParagraphId, word.LineId, word.Geometry, word.RecognitionBounds) : word);
            }
        }
        var writtenWords = new ReadOnlyDictionary<int, IReadOnlyList<PdfRecognizedWord>>(wordsByPage.ToDictionary(
            page => page.Key, page => (IReadOnlyList<PdfRecognizedWord>)Array.AsReadOnly(page.Value.Select(word => replacementWords[word]).ToArray())));
        int[] modifiedPages = wordsByPage.Keys.ToArray();
        if (modifiedPages.Length == 0) {
            return new PdfSearchableOcrResult(PdfDocument.Load(_source.GetBytesForOperation(cancellationToken), _source.ReadOptions),
                Ocr, Array.Empty<int>(), writtenWords);
        }
        OfficePageSelector pageSelector = OfficePageSelector.From(modifiedPages.ToArray());
        PdfDocument searchable = PdfDocument.LoadSnapshot(_source.GetBytesForOperation(cancellationToken), _source.ReadOptions);
        searchable.Stamp.Content((canvas, context) => {
            cancellationToken.ThrowIfCancellationRequested();
            var canonicalPage = Ocr.Document.Pages.First(page => page.PageNumber == context.PageNumber);
            var logicalWords = PdfOcrLogicalDocumentBuilder.OrderWordsForLogicalReading(wordsByPage[context.PageNumber],
                canonicalPage, _options.ReadOptions.LayoutOptions.ReadingDirection, cancellationToken);
            foreach (var word in logicalWords) {
                cancellationToken.ThrowIfCancellationRequested();
                canvas.SearchableText(replacementWords[word].Text, word.Geometry);
            }
        }, new PdfCanvasStampOptions { TargetPages = pageSelector }, cancellationToken);
        return new PdfSearchableOcrResult(searchable, Ocr, Array.AsReadOnly(modifiedPages), writtenWords, correctedCount);
    }
}
