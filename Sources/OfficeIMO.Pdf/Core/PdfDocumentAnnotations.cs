namespace OfficeIMO.Pdf;

/// <summary>Existing-document annotation creation, update, removal, and flattening operations.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfDocumentAnnotations {
    private readonly PdfDocument _document;
    internal PdfDocumentAnnotations(PdfDocument document) { _document = document; }
    /// <summary>Reads annotation metadata needed to select and edit annotations under the document's annotation mutation policy.</summary>
    /// <remarks>Requires a permitted annotation mutation, including certification restrictions. Returns no page text, images, forms, or other logical document content; general content extraction remains subject to its own permissions.</remarks>
    public IReadOnlyList<PdfAnnotation> GetForEditing(CancellationToken cancellationToken = default) => PdfAnnotationEditor.GetEditingMetadata(_document.GetBytesForOperation(cancellationToken), _document.ReadOptions, cancellationToken);
    /// <summary>Builds annotation-only visual hit regions for an authorized annotation editing workflow.</summary>
    /// <remarks>Uses the same annotation mutation policy as <see cref="GetForEditing(CancellationToken)"/>. Regions contain annotation identity, subtype, and bounds, without extracted text, link targets, images, or form fields.</remarks>
    public PdfPageInteractionMap GetEditingInteractions(int pageNumber, CancellationToken cancellationToken = default) {
        var annotations = GetForEditing(cancellationToken);
        var layouts = _document.GetPageLayouts(_document.ReadOptions, cancellationToken);
        if (pageNumber < 1 || pageNumber > layouts.Count) throw new ArgumentOutOfRangeException(nameof(pageNumber));
        var interactions = PdfPageInteractionMap.CreateAnnotationEditing(layouts[pageNumber - 1], annotations);
        cancellationToken.ThrowIfCancellationRequested();
        return interactions;
    }
    /// <summary>Adds an annotation to an existing page.</summary>
    public PdfAnnotationEditResult Add(PdfAnnotationCreateOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(options, nameof(options));
        using PdfThemeColors.Scope themeColors = _document.UseThemeColors();
        return _document.ApplyEdit(PdfAnnotationEditor.AddAnnotation(_document.GetBytesForOperation(options.CancellationToken), options, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Add), cancellationToken);
    }
    /// <summary>Adds a text or image-backed Stamp annotation without changing page content.</summary>
    public PdfAnnotationEditResult AddStamp(PdfStampAnnotationOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        using PdfThemeColors.Scope themeColors = _document.UseThemeColors();
        return _document.ApplyEdit(PdfAnnotationEditor.AddStampAnnotation(_document.GetBytesForOperation(options?.CancellationToken ?? default), options, _document.ReadOptions, cancellationToken: cancellationToken), nameof(AddStamp), cancellationToken);
    }
    /// <summary>Updates one indirect annotation.</summary>
    public PdfAnnotationEditResult Update(int objectNumber, PdfAnnotationUpdateOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(options, nameof(options));
        using PdfThemeColors.Scope themeColors = _document.UseThemeColors();
        return _document.ApplyEdit(PdfAnnotationEditor.UpdateAnnotation(_document.GetBytesForOperation(options.CancellationToken), objectNumber, options, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Update), cancellationToken);
    }
    /// <summary>Moves one annotation and all supported subtype geometry by a user-space offset.</summary>
    public PdfAnnotationEditResult Move(int objectNumber, double deltaX, double deltaY, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.MoveAnnotation(_document.GetBytesForOperation(cancellationToken), objectNumber, deltaX, deltaY, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Move), cancellationToken);
    /// <summary>Moves selected annotations, including their standard group members, in one mutation.</summary>
    public PdfAnnotationEditResult MoveMany(IReadOnlyList<int> objectNumbers, double deltaX, double deltaY, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Move, _document.ReadOptions, deltaX, deltaY, cancellationToken: cancellationToken), nameof(MoveMany), cancellationToken);
    /// <summary>Moves selected annotations by a top-left visual offset, mapping each page's crop, rotation, and user-unit scale in one mutation.</summary>
    public PdfAnnotationEditResult MoveManyVisual(IReadOnlyList<int> objectNumbers, double deltaX, double deltaY, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Move, _document.ReadOptions, deltaX, deltaY, visualOffset: true, cancellationToken: cancellationToken), nameof(MoveManyVisual), cancellationToken);
    /// <summary>Copies selected annotations and their standard groups on the same pages with a user-space offset.</summary>
    /// <remarks>Copies retain styling and appearances, receive unique names, and do not copy conversational replies.</remarks>
    public PdfAnnotationEditResult CopyMany(IReadOnlyList<int> objectNumbers, double deltaX = 10D, double deltaY = 10D, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Copy, _document.ReadOptions, deltaX, deltaY, cancellationToken: cancellationToken), nameof(CopyMany), cancellationToken);
    /// <summary>Copies selected annotations on their existing pages by a top-left visual offset, mapping each page's crop, rotation, and user-unit scale in one mutation.</summary>
    /// <remarks>Copies retain styling and appearances, receive unique names, and do not copy conversational replies.</remarks>
    public PdfAnnotationEditResult CopyManyVisual(IReadOnlyList<int> objectNumbers, double deltaX = 10D, double deltaY = 10D, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Copy, _document.ReadOptions, deltaX, deltaY, visualOffset: true, cancellationToken: cancellationToken), nameof(CopyManyVisual), cancellationToken);
    /// <summary>Groups same-page editable markup annotations using standard /IRT and /RT Group relationships.</summary>
    /// <remarks>Existing groups are expanded. Conversational replies cannot be converted into group members.</remarks>
    public PdfAnnotationEditResult Group(IReadOnlyList<int> objectNumbers, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Group, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Group), cancellationToken);
    /// <summary>Removes standard grouping relationships from selected groups without removing annotations or replies.</summary>
    public PdfAnnotationEditResult Ungroup(IReadOnlyList<int> objectNumbers, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Ungroup, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Ungroup), cancellationToken);
    /// <summary>Changes selected annotations' page painting order while preserving their relative order.</summary>
    public PdfAnnotationEditResult Arrange(IReadOnlyList<int> objectNumbers, PdfAnnotationOrderChange change, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Arrange, _document.ReadOptions, orderChange: change, cancellationToken: cancellationToken), nameof(Arrange), cancellationToken);
    /// <summary>Removes selected annotations and groups, retaining replies to removed annotations as standalone comments.</summary>
    /// <remarks>Append-only removal retains removed data in older revisions and requires explicit residual-data permission.</remarks>
    public PdfAnnotationEditResult RemoveMany(IReadOnlyList<int> objectNumbers, bool allowResidualDataInAppendOnly = false, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.EditBatch(_document.GetBytesForOperation(cancellationToken), objectNumbers, PdfAnnotationEditor.BatchOperation.Remove, _document.ReadOptions, allowResidualDataInAppendOnly: allowResidualDataInAppendOnly, cancellationToken: cancellationToken), nameof(RemoveMany), cancellationToken);
    /// <summary>Resizes one annotation and proportionally transforms all supported subtype geometry.</summary>
    public PdfAnnotationEditResult Resize(int objectNumber, PdfPageRectangle rectangle, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationEditor.ResizeAnnotation(_document.GetBytesForOperation(cancellationToken), objectNumber, rectangle, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Resize), cancellationToken);
    /// <summary>Adds a reply to one indirect annotation.</summary>
    public PdfAnnotationEditResult AddReply(int parentObjectNumber, string contents, PdfAnnotationReplyOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        using PdfThemeColors.Scope themeColors = _document.UseThemeColors();
        return _document.ApplyEdit(PdfAnnotationReviewEditor.AddReply(_document.GetBytesForOperation(options?.CancellationToken ?? default), parentObjectNumber, contents, options, _document.ReadOptions, cancellationToken: cancellationToken), nameof(AddReply), cancellationToken);
    }
    /// <summary>Sets the standard review state on one indirect annotation.</summary>
    public PdfAnnotationEditResult SetReviewState(int objectNumber, PdfAnnotationReviewState state, PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto, bool allowResidualDataInAppendOnly = false, CancellationToken cancellationToken = default) => _document.ApplyEdit(PdfAnnotationReviewEditor.SetState(_document.GetBytesForOperation(cancellationToken), objectNumber, state, executionPreference, allowResidualDataInAppendOnly, _document.ReadOptions, cancellationToken), nameof(SetReviewState), cancellationToken);
    /// <summary>Reads annotation reply threads and review states.</summary>
    public PdfAnnotationReviewCatalog GetReviewCatalog(CancellationToken cancellationToken = default) => PdfAnnotationReviewCatalog.Read(_document.GetBytesForOperation(cancellationToken), _document.ReadOptions, new PdfAnnotationReviewCatalogOptions { CancellationToken = cancellationToken }, cancellationToken: cancellationToken);
    /// <summary>Removes matching annotations.</summary>
    public PdfAnnotationEditResult Remove(PdfAnnotationRemovalOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.ApplyEdit(PdfAnnotationEditor.RemoveAnnotations(_document.GetBytesForOperation(options?.CancellationToken ?? default), options, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Remove), cancellationToken);
    }
    /// <summary>Flattens selected supported visual annotations.</summary>
    public PdfAnnotationEditResult Flatten(PdfAnnotationFlattenOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.ApplyEdit(PdfAnnotationEditor.FlattenAnnotations(_document.GetBytesForOperation(options?.CancellationToken ?? default), options, _document.ReadOptions, cancellationToken: cancellationToken), nameof(Flatten), cancellationToken);
    }
}
