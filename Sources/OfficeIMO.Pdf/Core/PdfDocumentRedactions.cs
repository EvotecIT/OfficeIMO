#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

/// <summary>Permanent redaction operations for one PDF document.</summary>
[PowerForge.Fluent.Fluent]
public sealed partial class PdfDocumentRedactions {
    private readonly PdfDocument _document;

    internal PdfDocumentRedactions(PdfDocument document) => _document = document;

    /// <summary>Adds standard PDF /Redact review annotations for every canonical area in a region.</summary>
    public void AddAnnotation(PdfRedactionAnnotationOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, cancellationToken)!;
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(options.Region, nameof(options.Region));
        options.CancellationToken.ThrowIfCancellationRequested();
        if (options.MaxAnnotations <= 0 || options.MaxAnnotations > 64) throw new ArgumentOutOfRangeException(nameof(options), "MaxAnnotations must be from 1 through 64.");
        if (options.Region.Areas.Count > options.MaxAnnotations) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxAnnotations", options.MaxAnnotations, message: "The redaction region exceeds the configured annotation limit.");
        // An annotation records only a rectangle, which would remove whatever else the search mark touches.
        if (options.Region.Areas.Any(static area => area.RequiresGlyphRewrite))
            throw new InvalidOperationException("A search mark can't be saved as a redaction annotation because it removes exact characters, not a rectangle. Apply it directly, or draw the area by hand.");
        // Each area is one annotation edit; they go into a working copy so a failure leaves this document unchanged.
        using PdfThemeColors.Scope themeColors = _document.UseThemeColors();
        using PdfDocument current = PdfDocument.LoadOwned(_document.GetBytesForOperation(cancellationToken), _document.ReadOptions, cancellationToken);
        for (int index = 0; index < options.Region.Areas.Count; index++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PdfRedactionArea area = options.Region.Areas[index];
            var create = new PdfAnnotationCreateOptions {
                PageNumber = area.PageNumber,
                Subtype = "Redact",
                Rectangle = new[] { area.X, area.Y, area.Right, area.Top },
                QuadPoints = area.ExactGeometry?.Kind == PdfRedactionRegionKind.Quadrilateral
                    ? area.ExactGeometry.Points.SelectMany(static point => new[] { point.X, point.Y }).ToArray()
                    : null,
                Contents = options.Contents,
                Title = options.Author,
                Name = options.Name is null || options.Region.Areas.Count == 1 ? options.Name : options.Name + ":" + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture),
                Color = options.Color,
                GenerateAppearance = false,
                ExecutionPreference = PdfMutationExecutionPreference.RequireFullRewrite
            };
            current.Annotations.Add(create, cancellationToken: cancellationToken);
        }
        options.CancellationToken.ThrowIfCancellationRequested();
        _document.Adopt(current);
    }

    /// <summary>Builds a source-bound plan from standard PDF /Redact annotations already present in the document.</summary>
    public PdfRedactionPlan PlanAnnotations(PdfTextLayoutOptions? layoutOptions = null) {
        PdfRedactionArea[] areas = _document.Reader.AnnotationsBySubtype("Redact", null)
            .Where(static annotation => annotation.PageNumber.HasValue && (annotation.QuadPoints.Count >= 8 || annotation.Width > 0D && annotation.Height > 0D))
            .SelectMany(static annotation => PdfRedactionRegion.FromRedactAnnotation(annotation).Areas)
            .ToArray();
        if (areas.Length == 0) throw new InvalidOperationException("The PDF does not contain any readable /Redact annotations.");
        return Plan(areas, layoutOptions);
    }

    /// <summary>Plans rich review regions with cooperative cancellation.</summary>
    public PdfRedactionPlan Plan(IEnumerable<PdfRedactionRegion> regions, PdfTextLayoutOptions? layoutOptions = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(regions, nameof(regions));
        cancellationToken.ThrowIfCancellationRequested();
        return Plan(regions.SelectMany(static region => region.Areas), layoutOptions, cancellationToken);
    }

    /// <summary>Plans rectangle-based redaction impact with cooperative cancellation.</summary>
    public PdfRedactionPlan Plan(IEnumerable<PdfRedactionArea> areas, PdfTextLayoutOptions? layoutOptions = null, CancellationToken cancellationToken = default) =>
        _document.PlanRedactions(areas, layoutOptions, null, cancellationToken);

    /// <summary>Searches literal text, regex, logical kinds, and form-field names into a reviewable plan.</summary>
    public PdfRedactionPlan Search(PdfRedactionSearchOptions search, PdfTextLayoutOptions? layoutOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        search = PdfOperationCancellation.Bind(search, createWhenNull: false, cancellationToken)!;
        return _document.SearchRedactions(search, layoutOptions, null);
    }

    /// <summary>Permanently removes intersecting content and annotations from the supplied areas.</summary>
    /// <remarks>Text-show operations are rewritten at glyph granularity when the encoded mapping is safe; otherwise the complete PDF text object is removed.
    /// The rewritten PDF is checked before it replaces this document; the call throws when content remains in an area, unless the options asked to keep it.
    /// Copies of the text elsewhere, such as the title or a bookmark, stay: plan the areas to be warned about them, or search for the text.</remarks>
    public void Apply(IEnumerable<PdfRedactionArea> areas, PdfRedactionApplyOptions? applyOptions = null, PdfTextLayoutOptions? layoutOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        applyOptions = PdfOperationCancellation.Bind(applyOptions, createWhenNull: true, cancellationToken);
        _document.Adopt(_document.ApplyRedactions(areas, applyOptions, layoutOptions, null));
    }

    /// <summary>
    /// Applies a source-bound reviewed plan, including exact field removal, to this document and returns the selected
    /// mutation path and actual-versus-planned evidence from the rewritten artifact.
    /// </summary>
    /// <remarks>When verification options are omitted, complete stream inspection and managed rendering checks are required.</remarks>
    public PdfRedactionApplyResult Apply(
        PdfRedactionPlan plan,
        PdfRedactionApplyOptions? applyOptions = null,
        PdfRedactionVerificationOptions? verificationOptions = null,
        PdfTextLayoutOptions? layoutOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        applyOptions = PdfOperationCancellation.Bind(applyOptions, createWhenNull: true, cancellationToken);
        verificationOptions ??= new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true, CheckManagedRendering = true };
        verificationOptions = PdfOperationCancellation.Bind(verificationOptions, createWhenNull: true, cancellationToken);
        PdfRedactionApplyResult result = _document.ApplyEdit(ApplyWithEvidence(plan, applyOptions, verificationOptions, layoutOptions, null, cancellationToken), nameof(Apply), cancellationToken);
        _document.KeepRedactionReadPages(result.ReadPages);
        return result;
    }

    /// <summary>Applies a reviewed plan to a copy of this document's bytes, leaving the document unchanged.</summary>
    private PdfRedactionApplyResult ApplyWithEvidence(
        PdfRedactionPlan plan,
        PdfRedactionApplyOptions? applyOptions,
        PdfRedactionVerificationOptions? verificationOptions,
        PdfTextLayoutOptions? layoutOptions,
        PdfLoadOptions? options, System.Threading.CancellationToken cancellationToken) {
        applyOptions = PdfOperationCancellation.Bind(applyOptions, createWhenNull: true, cancellationToken);
        verificationOptions ??= new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true, CheckManagedRendering = true };
        verificationOptions = PdfOperationCancellation.Bind(verificationOptions, createWhenNull: true, cancellationToken);
        return _document.ApplyRedactionsWithEvidence(plan, applyOptions, verificationOptions, layoutOptions, options);
    }

    /// <summary>Attempts to apply redactions and returns preflight diagnostics when blocked.</summary>
    internal PdfOperationResult<PdfDocument> ApplyResult(IEnumerable<PdfRedactionArea> areas, PdfRedactionApplyOptions? applyOptions = null, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null) =>
        _document.TryApplyRedactions(areas, applyOptions, layoutOptions, options);

    /// <summary>Attempts to apply a reviewed plan and returns diagnostics instead of throwing when the mutation is blocked or fails.</summary>
    internal PdfOperationResult<PdfRedactionApplyResult> ApplyResult(
        PdfRedactionPlan plan,
        PdfRedactionApplyOptions? applyOptions = null,
        PdfRedactionVerificationOptions? verificationOptions = null,
        PdfTextLayoutOptions? layoutOptions = null,
        PdfLoadOptions? options = null) =>
        _document.TryApplyRedactionsWithEvidence(plan, applyOptions, verificationOptions, layoutOptions, options);

    /// <summary>Verifies configured removed and retained markers in the rewritten PDF.</summary>
    public PdfRedactionVerificationReport Verify(PdfRedactionVerificationOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        return _document.VerifyRedactions(options);
    }

    /// <summary>Verifies configured markers and throws when redaction proof fails.</summary>
    public PdfRedactionVerificationReport AssertVerified(PdfRedactionVerificationOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        return _document.AssertRedactionsVerified(options);
    }

    /// <summary>Verifies configured markers and reports any content still intersecting the reviewed plan areas.</summary>
    /// <remarks>The plan is source-bound when applied; this residual check does not independently prove rewrite lineage.</remarks>
    public PdfRedactionVerificationReport VerifyAppliedPlan(PdfRedactionPlan reviewedPlan, PdfRedactionVerificationOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        return PdfRedactionVerification.VerifyAppliedPlan(_document.ToBytes(cancellationToken: cancellationToken), reviewedPlan, options, _document.ReadOptions, cancellationToken: cancellationToken);
    }

    /// <summary>Verifies a reviewed plan and throws when planned content remains in its areas.</summary>
    /// <remarks>The plan is source-bound when applied; this residual check does not independently prove rewrite lineage.</remarks>
    public PdfRedactionVerificationReport AssertAppliedPlan(PdfRedactionPlan reviewedPlan, PdfRedactionVerificationOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        return PdfRedactionVerification.AssertAppliedPlan(_document.ToBytes(cancellationToken: cancellationToken), reviewedPlan, options, _document.ReadOptions, cancellationToken: cancellationToken);
    }
}
