using System.Security.Cryptography;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>Immutable recognition proposals bound to exact source bytes, requiring explicitly reviewed values.</summary>
/// <remarks>Applying produces an in-memory document. Publication and host revision checks remain the caller's responsibility.</remarks>
public sealed class PdfFormOcrReview {
    private readonly byte[] _sourceBytes;
    private readonly PdfDocument _source;
    private readonly HashSet<PdfFormOcrProposal> _owned;
    private readonly PdfOcrMergeOptions _options;

    internal PdfFormOcrReview(PdfDocument source, PdfOcrMergeOptions options, PdfOcrMergeResult ocr,
        IReadOnlyList<PdfFormOcrProposal> proposals) {
        _sourceBytes = source.ToBytes(); _source = PdfDocument.Load(_sourceBytes, source.ReadOptions);
        _options = options.Clone(); Ocr = ocr; Proposals = proposals;
        _owned = new HashSet<PdfFormOcrProposal>(proposals);
        using var sha = SHA256.Create();
        SourceFingerprint = BitConverter.ToString(sha.ComputeHash(_sourceBytes)).Replace("-", "").ToLowerInvariant();
    }
    /// <summary>SHA-256 identity of the immutable source snapshot.</summary>
    public string SourceFingerprint { get; }
    /// <summary>Canonical OCR evidence, diagnostics and geometry.</summary>
    public PdfOcrMergeResult Ocr { get; }
    /// <summary>Proposals for existing fields, with no initial acceptance.</summary>
    public IReadOnlyList<PdfFormOcrProposal> Proposals { get; }

    /// <summary>Returns the captured visual page dimensions used by widget and word evidence.</summary>
    public OfficePageSize GetPageSize(int pageNumber) {
        var page = Ocr.NativeDocument.Pages.SingleOrDefault(page => page.PageNumber == pageNumber)
            ?? throw new ArgumentOutOfRangeException(nameof(pageNumber));
        (double width, double height) = page.GetVisualPageSize();
        return new OfficePageSize(OfficeLength.Points(width), OfficeLength.Points(height));
    }

    /// <summary>Renders a captured source page for reviewing the value and its original geometry.</summary>
    public PdfPageRenderResult RenderPage(int pageNumber, CancellationToken cancellationToken = default) {
        if (!Ocr.Pages.Any(page => page.PageNumber == pageNumber)) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        return PdfPageImageRenderer.RenderPages(_sourceBytes, new PdfImageExportOptions {
            Scale = _options.Dpi / 96D, Format = global::OfficeIMO.OfficeImageExportFormat.Png,
            PageSelector = OfficePageSelector.From(pageNumber),
            MaxRasterPixels = _options.MaxPixelsPerPage, RasterOverflowBehavior = global::OfficeIMO.OfficeRasterOverflowBehavior.Throw,
            MaxOutputBytesPerPage = _options.MaxRenderedBytesPerPage, ImageCodec = _options.ImageCodec
        }, _source.ReadOptions, cancellationToken).Single();
    }

    /// <summary>Validates a reviewed correction using the canonical field metadata assessment.</summary>
    /// <remarks>Unknown script constraints, buttons and signatures cannot be overridden by acceptance.</remarks>
    public PdfFormFieldValueAssessment Assess(PdfFormOcrProposal proposal, PdfFormFieldValue value) {
        ValidateProposal(proposal);
        Guard.NotNull(value, nameof(value));
        return PdfFormFieldValueAssessment.Assess(proposal.Field, value);
    }

    /// <summary>Creates one atomic form-fill result from explicitly accepted and optionally corrected proposals.</summary>
    /// <remarks>Foreign proposals, stale bytes, unsupported constraints, invalid values and cancellation fail before output.
    /// Low-confidence or ambiguous evidence must be resolved by the human supplying the accepted value. An empty acceptance
    /// returns a source copy. Existing mutation planning enforces encryption, certification and field locks.
    /// Reviewed values share the character budget on each physical widget page; repeated widgets for one field
    /// on the same page count once, and a shared field counts on every page containing its widgets.
    /// Append-only filling retains the original byte prefix and generates updated normal appearance streams.</remarks>
    public PdfDocument Apply(PdfDocument currentDocument,
        IReadOnlyDictionary<PdfFormOcrProposal, PdfFormFieldValue> acceptedValues, CancellationToken cancellationToken = default) {
        Guard.NotNull(currentDocument, nameof(currentDocument));
        Guard.NotNull(acceptedValues, nameof(acceptedValues));
        cancellationToken.ThrowIfCancellationRequested();
        if (!_sourceBytes.SequenceEqual(currentDocument.SerializeBytes(cancellationToken)))
            throw new InvalidOperationException("The document changed after recognition. Recognize the current document again.");
        var values = new Dictionary<string, PdfFormFieldValue>(StringComparer.Ordinal);
        var charactersByPage = new Dictionary<int, long>();
        foreach (var pair in acceptedValues) {
            cancellationToken.ThrowIfCancellationRequested();
            Guard.NotNull(pair.Value, nameof(acceptedValues));
            var assessment = Assess(pair.Key, pair.Value);
            if (assessment.HasErrors) throw new ArgumentException(string.Join(" ", assessment.Issues.Where(issue => issue.IsError).Select(issue => issue.Message)), nameof(acceptedValues));
            long fieldCharacters = pair.Value.Values.Sum(value => (long)value.Length);
            foreach (int pageNumber in pair.Key.Field.Widgets.Where(widget => widget.PageNumber.HasValue)
                .Select(widget => widget.PageNumber!.Value).Distinct()) {
                cancellationToken.ThrowIfCancellationRequested();
                charactersByPage.TryGetValue(pageNumber, out long characters);
                characters += fieldCharacters;
                if (characters > _options.MaxOcrTextCharactersPerPage)
                    throw PdfReadLimit.Exceeded(nameof(_options.MaxOcrTextCharactersPerPage), _options.MaxOcrTextCharactersPerPage, characters);
                charactersByPage[pageNumber] = characters;
            }
            values.Add(pair.Key.Field.Name!, PdfFormFieldValue.FromValues(pair.Value.Values));
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (values.Count == 0) return PdfDocument.LoadOwned(_sourceBytes, _source.ReadOptions, cancellationToken);
        var plan = _source.PlanMutation(PdfMutationOperation.FillFormFields, values.Keys,
            options: null, PdfMutationExecutionPreference.Auto, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        var result = plan.ExecutionMode == PdfMutationExecutionMode.AppendOnly
            ? _source.Forms.AppendRevisionWithReadOptions(values, new PdfIncrementalFormFieldUpdateOptions {
                GenerateAppearanceStreams = true, KeepNeedAppearances = false
            }, _source.ReadOptions, cancellationToken)
            : _source.Forms.FillWithReadOptions(values, formOptions: null, _source.ReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    private void ValidateProposal(PdfFormOcrProposal proposal) {
        if (proposal is null || !_owned.Contains(proposal)) throw new ArgumentException("Choose a proposal from this recognition review.", nameof(proposal));
        if (!proposal.CanAccept) throw new InvalidOperationException(proposal.RejectionReason);
    }
}
