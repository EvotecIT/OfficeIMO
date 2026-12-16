using OfficeIMO.Studio.Features.Reader;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workspace;
using OfficeIMO.Studio.Features.Editor;
using OfficeIMO.Pdf;

namespace OfficeIMO.Studio.Tests;

public sealed class MainWindowViewModelTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReplacementImageReadFailureKeepsDocumentAndSelection(bool cancelled) {
        using var viewModel = new MainWindowViewModel(
            _ => Task.FromResult<string?>(null),
            pickImage: _ => cancelled
                ? Task.FromCanceled<byte[]?>(new CancellationToken(true))
                : Task.FromException<byte[]?>(new InvalidDataException("Image exceeds the size limit.")));
        await viewModel.OpenDocumentAsync(GetFixturePath());
        var selection = new PdfEditorSelection(PdfEditorSelectionKind.Image, 1,
            new PdfEditorVisualBounds(10D, 10D, 20D, 20D));
        viewModel.Pages[0].SelectObject(selection);
        PdfPageViewModel originalPage = viewModel.Pages[0];

        await viewModel.ReplaceSelectedImageCommand.ExecuteAsync(null);

        Assert.Same(originalPage, viewModel.Pages[0]);
        Assert.Same(selection, viewModel.SelectedObject);
        Assert.False(viewModel.IsWorkspaceBusy);
        Assert.Equal(!cancelled, viewModel.HasError);
        Assert.Equal(cancelled ? "Operation cancelled" : "Operation failed", viewModel.OperationStatus);
    }

    [Fact]
    public void ReadOnlyDocumentModesClearPreviouslySelectedMutationTool() {
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
        viewModel.ShowAnnotateModeCommand.Execute(null);
        viewModel.SelectedEditorToolChoice = viewModel.EditorTools.Single(choice => choice.Tool == PdfEditorTool.Highlight);

        viewModel.ShowViewModeCommand.Execute(null);

        Assert.True(viewModel.IsViewDocumentMode);
        Assert.Equal(PdfEditorTool.Select, viewModel.ActiveEditorTool);

        viewModel.ShowEditModeCommand.Execute(null);
        viewModel.SelectedEditorToolChoice = viewModel.EditorTools.Single(choice => choice.Tool == PdfEditorTool.AddText);
        viewModel.ShowProtectModeCommand.Execute(null);

        Assert.True(viewModel.IsProtectDocumentMode);
        Assert.Equal(PdfEditorTool.Select, viewModel.ActiveEditorTool);

        viewModel.BeginSignatureAppearanceCommand.Execute(null);

        Assert.True(viewModel.IsEditDocumentMode);
        Assert.Equal(PdfEditorTool.SignatureAppearance, viewModel.ActiveEditorTool);
    }

    [Fact]
    public async Task RedactionPreviewPersistsOnPageUntilCancelled() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-redaction-preview-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "editable.pdf");
        PdfDocument.Create(compose => compose.Page(page => page
            .Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D))
            .Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Sensitive review text"))))))
            .Save(path);

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            viewModel.ShowProtectModeCommand.Execute(null);
            viewModel.BeginRedactionCommand.Execute(null);
            Assert.True(viewModel.IsProtectDocumentMode);
            Assert.Equal(PdfEditorTool.Redact, viewModel.ActiveEditorTool);
            var gesture = new PdfEditorGesture(
                1,
                36D,
                48D,
                240D,
                92D,
                Array.Empty<PdfEditorVisualPoint>());

            viewModel.Pages[0].CompleteEditorGesture(gesture);
            await WaitUntilAsync(() => viewModel.HasPendingRedaction);

            Assert.Equal(new Avalonia.Rect(36D, 48D, 204D, 44D), Assert.Single(viewModel.Pages[0].PendingRedactionAreas));

            viewModel.CancelPendingRedactionCommand.Execute(null);

            Assert.False(viewModel.HasPendingRedaction);
            Assert.Empty(viewModel.Pages[0].PendingRedactionAreas);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task SuccessfulMutationInvalidatesReviewedRedactionAndAnnotationSelection() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-review-state-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "editable.pdf");
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page
            .Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D))
            .Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Sensitive review text")))))).ToBytes();
        byte[] annotated = PdfDocument.Load(new System.IO.MemoryStream(source)).Annotations.Add(new PdfAnnotationCreateOptions {
            Subtype = "Text",
            Rectangle = [40D, 50D, 60D, 70D],
            Contents = "Original",
            Title = "Reviewer"
        }).Bytes;
        await File.WriteAllBytesAsync(path, annotated);

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            viewModel.ShowEditModeCommand.Execute(null);
            int objectNumber = Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(annotated)).Inspect().GetAnnotationsBySubtype("Text")).ObjectNumber!.Value;
            viewModel.Pages[0].SelectObject(CreateAnnotationSelection(objectNumber));
            Assert.True(viewModel.HasSelectedAnnotation);
            viewModel.SelectedEditorToolChoice = viewModel.EditorTools.Single(choice => choice.Tool == PdfEditorTool.Redact);
            viewModel.Pages[0].CompleteEditorGesture(new PdfEditorGesture(1, 36D, 48D, 240D, 92D, Array.Empty<PdfEditorVisualPoint>()));
            await WaitUntilAsync(() => viewModel.HasPendingRedaction);

            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0]]);
            await viewModel.DuplicateSelectedCommand.ExecuteAsync(null);

            Assert.False(viewModel.HasPendingRedaction);
            Assert.False(viewModel.HasSelectedAnnotation);
            Assert.All(viewModel.Pages, page => Assert.Empty(page.PendingRedactionAreas));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task AnnotationUpdatePreservesEditedContentsAndAuthor() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-annotation-update-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "editable.pdf");
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D)))).ToBytes();
        byte[] annotated = PdfDocument.Load(new System.IO.MemoryStream(source)).Annotations.Add(new PdfAnnotationCreateOptions {
            Subtype = "Text",
            Rectangle = [40D, 50D, 60D, 70D],
            Contents = "Original",
            Title = "Reviewer"
        }).Bytes;
        await File.WriteAllBytesAsync(path, annotated);

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            int objectNumber = Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(annotated)).Inspect().GetAnnotationsBySubtype("Text")).ObjectNumber!.Value;
            viewModel.Pages[0].SelectObject(CreateAnnotationSelection(objectNumber));
            viewModel.SelectedAnnotationContents = "Edited contents";
            viewModel.SelectedAnnotationAuthor = "Edited author";
            viewModel.EditorColorHex = "oops";

            await viewModel.UpdateSelectedAnnotationCommand.ExecuteAsync(null);
            Assert.NotNull(viewModel.ErrorMessage);
            Assert.True(viewModel.HasSelectedAnnotation);
            viewModel.AnnotationReplyText = "Reply";
            await viewModel.ReplyToSelectedAnnotationCommand.ExecuteAsync(null);
            Assert.NotNull(viewModel.ErrorMessage);
            Assert.True(viewModel.HasSelectedAnnotation);
            viewModel.EditorColorHex = "#000000";

            await viewModel.UpdateSelectedAnnotationCommand.ExecuteAsync(null);
            await viewModel.SaveCommand.ExecuteAsync(null);

            PdfAnnotation updated = Assert.Single(PdfDocument.Load(path).Inspect().GetAnnotationsBySubtype("Text"));
            Assert.Equal("Edited contents", updated.Contents);
            Assert.Equal("Edited author", updated.Title);
            Assert.False(viewModel.HasSelectedAnnotation);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static PdfEditorSelection CreateAnnotationSelection(int objectNumber) => new(
        PdfEditorSelectionKind.Annotation,
        1,
        new PdfEditorVisualBounds(40D, 730D, 60D, 750D),
        ObjectNumber: objectNumber,
        Subtype: "Text");

    [Fact]
    public async Task AddImagePromptsForEachPlacementAndDoesNotReuseRetainedBytes() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-image-picker-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "editable.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D)))).Save(path);
        int picks = 0;

        try {
            using var app = TestAppBuilder.StartSession();
            await app.Dispatch(async () => {
                using var viewModel = new MainWindowViewModel(
                    _ => Task.FromResult<string?>(null),
                    pickImage: _ => {
                        picks++;
                        return OfficeIMO.Studio.Infrastructure.StudioStorageInput.ReadImageAsync(
                            [StudioStorageInputTests.CreateImageFile(TinyPng)], default);
                    });
                await viewModel.OpenDocumentAsync(path);
                viewModel.ShowEditModeCommand.Execute(null);
                viewModel.SelectedEditorToolChoice = viewModel.EditorTools.Single(choice => choice.Tool == PdfEditorTool.AddImage);
                var gesture = new PdfEditorGesture(1, 40D, 50D, 80D, 90D, Array.Empty<PdfEditorVisualPoint>());
                PdfPageViewModel firstPage = viewModel.Pages[0];
                firstPage.CompleteEditorGesture(gesture);
                await WaitUntilAsync(() => !ReferenceEquals(firstPage, viewModel.Pages[0]));
                PdfPageViewModel secondPage = viewModel.Pages[0];
                secondPage.CompleteEditorGesture(gesture with { Left = 100D, Right = 140D });
                await WaitUntilAsync(() => !ReferenceEquals(secondPage, viewModel.Pages[0]));

                Assert.Equal(2, picks);
                return true;
            }, CancellationToken.None);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task FailedEditorGestureKeepsFailureStatus() {
        var services = TestAppBuilder.CreateTestServices();
        string fixture = GetFixturePath();
        byte[] original = await File.ReadAllBytesAsync(fixture);
        await services.Recovery.WriteAsync(fixture, PdfWorkspaceRecoveryStore.Fingerprint(original),
            PdfDocument.Load(new System.IO.MemoryStream(original)).Edited(copy => copy.Pages.Rotate(90)).ToBytes(), 1, CancellationToken.None);
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: services);
        await viewModel.OpenDocumentAsync(fixture);
        viewModel.ShowEditModeCommand.Execute(null);
        viewModel.SelectedEditorToolChoice = viewModel.EditorTools.Single(choice => choice.Tool == PdfEditorTool.AddText);

        viewModel.Pages[0].CompleteEditorGesture(new PdfEditorGesture(1, 40D, 50D, 180D, 100D, Array.Empty<PdfEditorVisualPoint>()));
        await WaitUntilAsync(() => !viewModel.IsWorkspaceBusy && viewModel.HasError);

        Assert.Equal("Operation failed", viewModel.OperationStatus);
        Assert.DoesNotContain("Edit added", viewModel.OperationStatus, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task AppendOnlyFormFillDoesNotEnableFillAndFlatten() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-form-capability-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "certified-form.pdf");
        byte[] unsigned = PdfDocument.Create(compose => compose.Page(page => page.Content(content => content.Item(item =>
            item.TextField("Customer.Name", value: "Before"))))).ToBytes();
        PdfDocument signedDocument = PdfDocument.Load(new System.IO.MemoryStream(unsigned));
        signedDocument.Security.PrepareExternalSignature(new PdfExternalSignatureOptions {
            Profile = PdfSignatureProfile.Certification,
            CertificationPermission = PdfCertificationPermissionLevel.FormFillingAndSignatures,
            FieldName = "Certification",
            ReservedSignatureContentsBytes = 512
        });
        await File.WriteAllBytesAsync(path, CompleteSignature(signedDocument, [0x30, 0x01, 0x00]));

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);

            Assert.True(viewModel.CanFillForms);
            Assert.False(viewModel.CanFlattenForms);
            Assert.False(viewModel.CanFillAndFlattenForms);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task EncryptedDocumentPromptsAgainAfterAnInvalidPasswordAndThenOpens() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-password-prompt-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "protected.pdf");
        byte[] plain = PdfDocument.Create(compose => compose.Page(page => page.Content(content => content.Item(item =>
            item.Paragraph(paragraph => paragraph.AddText("Prompted content")))))).ToBytes();
        await File.WriteAllBytesAsync(path, PdfDocument.Load(new System.IO.MemoryStream(plain)).Security.Encrypt(
            new PdfStandardEncryptionOptions("open") { OwnerPassword = "owner" }).Pdf);
        var attempts = new List<bool>();

        try {
            using var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                promptPdfPassword: (_, invalidPassword, _) => {
                    attempts.Add(invalidPassword);
                    return Task.FromResult<string?>(attempts.Count == 1 ? "wrong" : "open");
                });

            await viewModel.OpenDocumentAsync(path);

            Assert.True(viewModel.HasDocument);
            Assert.Null(viewModel.ErrorMessage);
            Assert.Equal([false, true], attempts);
            Assert.True(viewModel.IsDocumentEncrypted);
            Assert.False(viewModel.CanChangeProtection);
            Assert.False(viewModel.CanRemoveProtection);
            viewModel.CurrentOwnerPassword = "owner";
            Assert.True(viewModel.CanChangeProtection);
            Assert.True(viewModel.CanRemoveProtection);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task DocumentTransitionClearsPasswordsAndSignatureEvidenceAndMutationInvalidatesEvidence() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-security-state-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string first = Path.Combine(root, "first.pdf");
        string second = Path.Combine(root, "second.pdf");
        CreateTextSource(first, "First");
        CreateTextSource(second, "Second");

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(first);
            viewModel.ProtectUserPassword = "user-a";
            viewModel.ProtectConfirmPassword = "user-a";
            viewModel.ProtectOwnerPassword = "owner-a";
            viewModel.CurrentOwnerPassword = "current-owner-a";
            viewModel.SignatureValidationSummary = "Document A validation";
            viewModel.SignatureValidationFindings.Add("Document A finding");

            await viewModel.OpenDocumentAsync(second);

            Assert.Empty(viewModel.ProtectUserPassword);
            Assert.Empty(viewModel.ProtectConfirmPassword);
            Assert.Empty(viewModel.ProtectOwnerPassword);
            Assert.Empty(viewModel.CurrentOwnerPassword);
            Assert.Null(viewModel.SignatureValidationSummary);
            Assert.Empty(viewModel.SignatureValidationFindings);

            viewModel.SignatureValidationSummary = "Current validation";
            viewModel.SignatureValidationFindings.Add("Current finding");
            await viewModel.ApplyBatesNumberingCommand.ExecuteAsync(null);
            Assert.Null(viewModel.SignatureValidationSummary);
            Assert.Empty(viewModel.SignatureValidationFindings);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task DefaultRadioGroupAuthoringUsesValidGeometry() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-radio-authoring-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string source = Path.Combine(root, "source.pdf");
        string saved = Path.Combine(root, "saved.pdf");
        CreateTextSource(source, "Radio group");

        try {
            using var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                pickSavePdf: _ => Task.FromResult<string?>(saved));
            await viewModel.OpenDocumentAsync(source);
            viewModel.SelectedFormFieldCreationChoice = viewModel.FormFieldCreationChoices.Single(choice =>
                choice.Kind == PdfFormFieldCreationKind.RadioButtonGroup);
            viewModel.NewFormFieldHeight = 28D;

            await viewModel.CreateFormFieldCommand.ExecuteAsync(null);
            await viewModel.SaveAsCommand.ExecuteAsync(null);

            Assert.Null(viewModel.ErrorMessage);
            PdfFormField field = Assert.Single(PdfDocument.Load(saved).Inspect().FormFields);
            Assert.True(field.IsRadioButton);
            Assert.Equal(2, field.Widgets.Count);
            Assert.True(viewModel.NewFormFieldHeight >= 34D);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task OpenCommandLoadsPathReturnedByPicker() {
        string fixture = GetFixturePath();
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(fixture));

        await viewModel.OpenCommand.ExecuteAsync(null);

        Assert.True(viewModel.HasDocument);
        Assert.False(viewModel.IsEmpty);
        Assert.True(viewModel.IsPdfWorkspaceMode);
        Assert.False(viewModel.IsHomeMode);
        Assert.Equal(System.IO.Path.GetFileName(fixture), viewModel.DocumentName);
        Assert.NotEmpty(viewModel.Pages);
        Assert.Same(viewModel.Pages[0], viewModel.SelectedPage);
    }

    [Fact]
    public async Task FailedOpenProducesDismissibleErrorState() {
        string missing = System.IO.Path.Combine(
            System.IO.Path.GetTempPath(),
            $"officeimo-studio-missing-{Guid.NewGuid():N}.pdf");
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(missing));

        await viewModel.OpenCommand.ExecuteAsync(null);

        Assert.False(viewModel.HasDocument);
        Assert.True(viewModel.IsEmpty);
        Assert.True(viewModel.IsHomeMode);
        Assert.True(viewModel.HasError);


        viewModel.DismissErrorCommand.Execute(null);
        Assert.False(viewModel.HasError);
    }

    [Fact]
    public void FitPageRecomputesWhenSelectedPageDimensionsChange() {
        using var coordinator = new PageRenderCoordinator((page, scale, _) =>
            Task.FromResult(new PdfRenderedPage(
                page,
                scale,
                [1],
                1,
                1,
                TimeSpan.Zero,
                Array.Empty<string>())));
        using var sceneCoordinator = new PageSceneCoordinator((page, _) =>
            Task.FromResult(TestPdfPageScenes.Create(page)));
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
        var squarePage = new PdfPageViewModel(1, 400, 400, 0, 1D, sceneCoordinator, coordinator);
        var tallPage = new PdfPageViewModel(2, 400, 1000, 0, 1D, sceneCoordinator, coordinator);
        viewModel.Pages.Add(squarePage);
        viewModel.Pages.Add(tallPage);
        viewModel.SetViewportSize(1000, 700);
        viewModel.SelectedPage = squarePage;

        viewModel.FitPageCommand.Execute(null);
        double squareZoom = viewModel.Zoom;
        viewModel.SelectedPage = tallPage;

        Assert.True(viewModel.Zoom < squareZoom);
        Assert.Equal(0.63D, viewModel.Zoom);
    }

    [Fact]
    public async Task OrganizerMutationRefreshesReaderAndSupportsUndo() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-shell-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "editable.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(700)))).Save(path);

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0]]);

            await viewModel.DuplicateSelectedCommand.ExecuteAsync(null);

            Assert.Equal(2, viewModel.Pages.Count);
            Assert.True(viewModel.IsDirty);
            Assert.True(viewModel.CanUndo);

            await viewModel.UndoCommand.ExecuteAsync(null);
            Assert.Single(viewModel.Pages);
            Assert.False(viewModel.IsDirty);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task MultiplePickerImportsAsOneCommandAndSelectsImportedPages() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-shell-multi-import-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string target = Path.Combine(root, "target.pdf");
        string first = Path.Combine(root, "first.pdf");
        string second = Path.Combine(root, "second.pdf");
        CreateTextSource(target, "Target");
        CreateTextSource(first, "First");
        CreateTextSource(second, "Second A", "Second B");

        try {
            using var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                pickImportPdfs: _ => Task.FromResult<IReadOnlyList<string>>([first, second]), reviewPageImport: _ => Task.FromResult(true));
            await viewModel.OpenDocumentAsync(target);

            await viewModel.ImportPagesCommand.ExecuteAsync(null);

            Assert.Equal(4, viewModel.Pages.Count);
            Assert.Equal([2, 3, 4], viewModel.OrganizerPages.Where(page => page.IsSelected).Select(page => page.PageNumber).ToArray());
            Assert.Equal("Imported 3 pages from 2 PDFs", viewModel.OperationStatus);

            await viewModel.UndoCommand.ExecuteAsync(null);
            Assert.Single(viewModel.Pages);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task PageDeletionRequiresConfirmationAndRemainsUndoable() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-delete-confirm-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "two-pages.pdf");
        CreateTextSource(path, "One", "Two");
        bool allowDeletion = false;
        int confirmationCount = 0;

        try {
            using var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                confirmPageDeletion: count => {
                    confirmationCount += count;
                    return Task.FromResult(allowDeletion);
                });
            await viewModel.OpenDocumentAsync(path);
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0]]);

            await viewModel.DeleteSelectedCommand.ExecuteAsync(null);

            Assert.Equal(2, viewModel.Pages.Count);
            Assert.False(viewModel.IsDirty);
            Assert.Equal("Delete cancelled", viewModel.OperationStatus);
            Assert.Equal(1, confirmationCount);

            allowDeletion = true;
            await viewModel.DeleteSelectedCommand.ExecuteAsync(null);

            Assert.Single(viewModel.Pages);
            Assert.True(viewModel.IsDirty);
            await viewModel.UndoCommand.ExecuteAsync(null);
            Assert.Equal(2, viewModel.Pages.Count);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task OrganizerSelectionTracksMovedPagesAndSurvivesRotation() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-organizer-selection-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "three-pages.pdf");
        CreateTextSource(path, "One", "Two", "Three");

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[1], viewModel.OrganizerPages[2]]);

            await viewModel.MoveSelectedUpCommand.ExecuteAsync(null);

            Assert.Equal([1, 2], viewModel.OrganizerPages.Where(page => page.IsSelected).Select(page => page.PageNumber).ToArray());
            await viewModel.RotateRightCommand.ExecuteAsync(null);
            Assert.Equal([1, 2], viewModel.OrganizerPages.Where(page => page.IsSelected).Select(page => page.PageNumber).ToArray());
            Assert.All(viewModel.OrganizerPages.Take(2), page => Assert.Equal(90, page.RotationDegrees));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task SelectAllAndClearRemainStableAcrossVirtualizedSelectionEvents() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-organizer-virtualization-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "five-pages.pdf");
        CreateTextSource(path, "One", "Two", "Three", "Four", "Five");

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);

            viewModel.SelectAllPagesCommand.Execute(null);
            viewModel.UpdateOrganizerSelection(viewModel.OrganizerPages.Take(2), []);

            Assert.Equal("5 of 5 selected", viewModel.OrganizerSelectionLabel);
            Assert.All(viewModel.OrganizerPages, page => Assert.True(page.IsSelected));

            viewModel.ClearPageSelectionCommand.Execute(null);
            viewModel.UpdateOrganizerSelection([], viewModel.OrganizerPages.Take(2));

            Assert.Equal("Select pages", viewModel.OrganizerSelectionLabel);
            Assert.All(viewModel.OrganizerPages, page => Assert.False(page.IsSelected));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task OrganizerActivationNavigatesWithoutChangingBulkSelection() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-organizer-navigation-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "three-pages.pdf");
        CreateTextSource(path, "One", "Two", "Three");

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0], viewModel.OrganizerPages[2]]);
            viewModel.NavigateToOrganizerPage(2);

            Assert.Equal(2, viewModel.SelectedPage?.PageNumber);
            Assert.Equal([1, 3], viewModel.OrganizerPages.Where(page => page.IsSelected).Select(page => page.PageNumber).ToArray());

            viewModel.NavigateToOrganizerPage(1);

            Assert.Equal(1, viewModel.SelectedPage?.PageNumber);
            Assert.Equal([1, 3], viewModel.OrganizerPages.Where(page => page.IsSelected).Select(page => page.PageNumber).ToArray());
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task SplitCommandUsesConfiguredPagesPerDocument() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-shell-split-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "three-pages.pdf");
        string output = Path.Combine(root, "output");
        CreateTextSource(path, "One", "Two", "Three");

        try {
            using var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                pickOutputFolder: _ => Task.FromResult<string?>(output), reviewPageSplit: _ => Task.FromResult(true));
            await viewModel.OpenDocumentAsync(path);
            viewModel.SplitPagesPerDocument = 2;

            await viewModel.SplitCommand.ExecuteAsync(null);

            Assert.Equal(2, Directory.GetFiles(Path.Combine(output, "Split PDFs"), "*.pdf").Length);
            Assert.Equal("Created 2 PDF parts.", viewModel.OperationStatus);
            Assert.False(viewModel.IsDirty);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task BlockedOrganizerMutationDoesNotReportSuccessOrRefreshTheDocument() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-certified-organizer-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string fixture = Path.Combine(root, "certified.pdf");
            PdfDocument signedDocument = PdfDocument.Create(compose => compose.Page(page => page.Content(content => content.Paragraph("Certified page"))));
            signedDocument.Security.PrepareExternalSignature(new PdfExternalSignatureOptions {
                Profile = PdfSignatureProfile.Certification,
                CertificationPermission = PdfCertificationPermissionLevel.FormFillingAndSignatures,
                FieldName = "Certification", ReservedSignatureContentsBytes = 512
            });
            await File.WriteAllBytesAsync(fixture, CompleteSignature(signedDocument, [0x30, 0x01, 0x00]));
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: TestAppBuilder.CreateTestServices());
            await viewModel.OpenDocumentAsync(fixture);
            PdfPageViewModel originalPage = viewModel.Pages[0];
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0]]);

            await viewModel.DuplicateSelectedCommand.ExecuteAsync(null);

            Assert.False(viewModel.CanMutatePages);
            Assert.Same(originalPage, viewModel.Pages[0]);
            Assert.Single(viewModel.Pages);
            Assert.Equal("Operation failed", viewModel.OperationStatus);
            Assert.True(viewModel.HasError);
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public async Task DiscardedDirtyDocumentDeletesRecoveryBeforeOpeningReplacement() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-transition-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string first = Path.Combine(root, "first.pdf");
        string second = Path.Combine(root, "second.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(700)))).Save(first);
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(400)))).Save(second);

        try {
            using (var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                confirmUnsavedChanges: () => Task.FromResult(UnsavedChangesDecision.Discard))) {
                await viewModel.OpenDocumentAsync(first);
                viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0]]);
                await viewModel.DuplicateSelectedCommand.ExecuteAsync(null);
                Assert.True(viewModel.IsDirty);

                await viewModel.OpenDocumentAsync(second);

                Assert.Equal("second.pdf", viewModel.DocumentName);
                Assert.Single(viewModel.Pages);
                Assert.False(viewModel.IsDirty);
            }

            using PdfWorkspace reopened = await PdfWorkspace.OpenAsync(first, CancellationToken.None);
            Assert.False(reopened.HasRecovery);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task DroppingOntoAnotherSelectedPageIsANoOp() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-drop-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "four-pages.pdf");
        PdfDocument.Create(compose => {
            for (int page = 0; page < 4; page++) compose.Page(item => item.Size(global::OfficeIMO.OfficeLength.Points(500 + page), global::OfficeIMO.OfficeLength.Points(700)));
        }).Save(path);

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);
            PdfPageViewModel[] original = viewModel.Pages.ToArray();
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[1], viewModel.OrganizerPages[2]]);

            await viewModel.ReorderByDropAsync(2, 3);

            Assert.False(viewModel.IsDirty);
            Assert.Equal(original, viewModel.Pages);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task StandardNamedPageActionsNavigateInsideTheDocument() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-links-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "links.pdf");
        PdfDocument.Create(compose => {
            compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(700)));
            compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(700)));
        }).Save(path);

        try {
            using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
            await viewModel.OpenDocumentAsync(path);

            await viewModel.ActivatePageLinkAsync("LastPage");
            Assert.Equal(2, viewModel.SelectedPage?.PageNumber);
            await viewModel.ActivatePageLinkAsync("PrevPage");
            Assert.Equal(1, viewModel.SelectedPage?.PageNumber);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task CancellingDirtyDocumentTransitionKeepsTheCurrentWorkspace() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-studio-transition-cancel-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string first = Path.Combine(root, "first.pdf");
        string second = Path.Combine(root, "second.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(700)))).Save(first);
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(400)))).Save(second);
        UnsavedChangesDecision decision = UnsavedChangesDecision.Cancel;

        try {
            using var viewModel = new MainWindowViewModel(
                _ => Task.FromResult<string?>(null),
                confirmUnsavedChanges: () => Task.FromResult(decision));
            await viewModel.OpenDocumentAsync(first);
            viewModel.SetOrganizerSelection([viewModel.OrganizerPages[0]]);
            await viewModel.DuplicateSelectedCommand.ExecuteAsync(null);

            await viewModel.OpenDocumentAsync(second);

            Assert.Equal("first.pdf *", viewModel.DocumentName);
            Assert.Equal(2, viewModel.Pages.Count);
            Assert.True(viewModel.IsDirty);

            decision = UnsavedChangesDecision.Discard;
            Assert.True(await viewModel.RequestCloseDocumentAsync());
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task ClosingDocumentClearsDocumentScopedSearchAndStatus() {
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));
        await viewModel.OpenDocumentAsync(GetFixturePath());
        viewModel.SearchQuery = "test";
        await viewModel.SearchCommand.ExecuteAsync(null);
        Assert.NotEmpty(viewModel.SearchResults);
        Assert.True(viewModel.HasOperationStatus);

        Assert.True(await viewModel.RequestCloseDocumentAsync());

        Assert.False(viewModel.HasDocument);
        Assert.Empty(viewModel.SearchQuery);
        Assert.Empty(viewModel.SearchResults);
        Assert.Null(viewModel.SelectedSearchResult);
        Assert.False(viewModel.HasOperationStatus);
        Assert.Equal(0D, viewModel.OperationProgressFraction);
    }

    private static string GetFixturePath() =>
        System.IO.Path.Combine(AppContext.BaseDirectory, "Fixtures", "openpreserve-pdfa1b-text.pdf");

    private static void CreateTextSource(string path, params string[] pageTexts) =>
        PdfDocument.Create(compose => {
            foreach (string text in pageTexts) {
                compose.Page(page => page.Content(content => content.Item(item =>
                    item.Paragraph(paragraph => paragraph.AddText(text)))));
            }
        }).Save(path);

    private static async Task WaitUntilAsync(Func<bool> condition) {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        while (!condition()) await Task.Delay(10, timeout.Token);
    }

    private static readonly byte[] TinyPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

    private static byte[] CompleteSignature(PdfDocument document, byte[] signatureContents) {
        document.Security.CompleteExternalSignature(signatureContents);
        return document.ToBytes();
    }
}
