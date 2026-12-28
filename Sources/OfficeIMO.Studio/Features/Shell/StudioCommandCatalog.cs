using Avalonia.Input;
using System.ComponentModel;
using System.Windows.Input;
using CommunityToolkit.Mvvm.ComponentModel;
using OfficeIMO.Studio.Infrastructure.Localization;

namespace OfficeIMO.Studio.Features.Shell;

/// <summary>Shared discovery, labels, and availability for Studio commands; document behavior stays in the view model and engines.</summary>
public sealed class StudioCommandCatalog : ObservableObject, IDisposable {
    private readonly MainWindowViewModel _document;
    private readonly Dictionary<string, StudioCommandItem> _byId = new(StringComparer.Ordinal);
    private readonly List<string> _recent = new();
    private string _toolQuery = string.Empty;

    internal StudioCommandCatalog(MainWindowViewModel document, IStudioLocalizer localizer) {
        _document = document;
        string Text(string key, string fallback) => localizer.GetOrDefault("Commands." + key, fallback);
        string? Idle() => document.CanStartDocumentTransition ? null : Text("Busy", "Wait for the current document operation or cancel it.");
        string? Loaded() => Idle() ?? (!document.HasDocument ? Text("OpenFirst", "Open a PDF to use this command.") : null);
        string? Allowed(bool value) => Loaded() ?? (!value ? Text("Unsupported", "This document does not allow this operation. Inspect its protection and supported content.") : null);
        static KeyGesture Primary(Key key, KeyModifiers extra = KeyModifiers.None) => StudioShortcuts.Primary(key, extra);
        // keys: gestures that run the command anywhere in the window. textEntry: they also run while a text field has focus.
        // Every explicit guard starts from Loaded(), so a guarded command works on an open document.
        void Add(string id, string title, string description, string category, ICommand operation,
            Func<string?>? guard = null, bool tool = false, string shortcut = "", bool workspace = false,
            KeyGesture[]? keys = null, bool textEntry = false) {
            _byId.Add(id, new StudioCommandItem(document, id, Text(id + ".Title", title), Text(id + ".Description", description),
                Text("Category." + category, category), shortcut, tool, operation, guard ?? Idle,
                workspace ? () => { document.IsFocusReading = false; document.WorkspaceMode = StudioWorkspaceMode.PdfWorkspace; } : null, category,
                keys, textEntry, requiresDocument: guard is not null));
        }

        Add("Open", "Open PDF", "Open a PDF in a document tab.", "File", document.OpenCommand, keys: [Primary(Key.O)], textEntry: true);
        Add("Save", "Save", "Save changes to the current document.", "File", document.SaveCommand,
            () => Loaded() ?? (!document.IsDirty ? Text("NoChanges", "There are no unsaved changes.") : null), keys: [Primary(Key.S)], textEntry: true);
        Add("SaveAs", "Save a copy", "Choose a destination for this document.", "File", document.SaveAsCommand, Loaded, keys: [Primary(Key.S, KeyModifiers.Shift)], textEntry: true);
        Add("Undo", "Undo", "Undo the last document edit.", "Edit", document.UndoCommand,
            () => Loaded() ?? (!document.CanUndo ? Text("NoUndo", "There is no edit to undo.") : null), keys: [Primary(Key.Z)]);
        Add("Redo", "Redo", "Restore the last undone edit.", "Edit", document.RedoCommand,
            () => Loaded() ?? (!document.CanRedo ? Text("NoRedo", "There is no edit to redo.") : null),
            keys: StudioShortcuts.UsesCommandKey ? [Primary(Key.Z, KeyModifiers.Shift)] : [Primary(Key.Y), Primary(Key.Z, KeyModifiers.Shift)]);
        Add("Read", "Read document", "Return to the document reading workspace.", "Read", document.ShowViewModeCommand, Loaded, workspace: true);
        Add("FocusReading", "Focus reading", "Hide document tools and panes, or restore the workspace.", "Read", document.ToggleFocusReadingCommand, Loaded, keys: [StudioShortcuts.Plain(Key.F9)]);
        Add("Comment", "Comment and review", "Add annotations and review existing comments.", "Review", document.ShowAnnotateModeCommand, Loaded, true, workspace: true);
        Add("Edit", "Edit PDF content", "Select supported existing text and images to edit.", "Edit", document.ShowEditModeCommand, () => Allowed(document.CanEditPageContent), true, workspace: true);
        Add("Pages", "Organize pages", "Rotate, crop, duplicate, reorder, import, extract, and split pages.", "Organize", document.ShowPagesModeCommand, Loaded, true, workspace: true);
        Add("MovePages", "Move selected pages", "Preview moving selected pages before another page or to the end.", "Organize", document.MoveSelectedToCommand,
            () => Allowed(document.CanMutateSelection));
        Add("MovePagesUp", "Move selected pages up", "Move selected runs one position toward the beginning.", "Organize", document.MoveSelectedUpCommand,
            () => Allowed(document.CanMutateSelection), shortcut: StudioShortcutLabels.Format("Alt+↑"));
        Add("MovePagesDown", "Move selected pages down", "Move selected runs one position toward the end.", "Organize", document.MoveSelectedDownCommand,
            () => Allowed(document.CanMutateSelection), shortcut: StudioShortcutLabels.Format("Alt+↓"));
        Add("RotatePagesLeft", "Rotate selected pages left", "Turn the selected pages 90 degrees counterclockwise.", "Organize", document.RotateLeftCommand,
            () => Allowed(document.CanRotateSelection));
        Add("RotatePagesRight", "Rotate selected pages right", "Turn the selected pages 90 degrees clockwise.", "Organize", document.RotateRightCommand,
            () => Allowed(document.CanRotateSelection));
        Add("NormalizePageRotation", "Normalize saved rotation", "Keep the selected pages' appearance while baking saved rotation into content and page geometry.", "Organize", document.NormalizePageRotationCommand,
            () => Allowed(document.CanNormalizePageRotation));
        Add("DetectPageOrientation", "Review page orientation", "Detect suggested corrections, preview them, and accept individual pages before rotating the document.", "Organize", document.DetectPageOrientationCommand,
            () => Loaded() ?? Allowed(document.CanDetectPageOrientation));
        Add("DuplicatePages", "Duplicate selected pages", "Insert copies of the selected pages after them.", "Organize", document.DuplicateSelectedCommand,
            () => Allowed(document.CanMutateSelection));
        Add("ExtractPages", "Extract selected pages", "Save the selected pages as a new PDF.", "Organize", document.ExtractSelectedCommand,
            () => Allowed(document.CanExtractSelection));
        Add("DeletePages", "Delete selected pages", "Remove the selected pages; undo restores them until you save.", "Organize", document.DeleteSelectedCommand,
            () => Allowed(document.CanDeleteSelection));
        Add("ImportPages", "Add pages from PDFs", "Insert pages from other PDFs after the current page.", "Organize", document.ImportPagesCommand,
            () => Allowed(document.CanImportPages));
        Add("InsertBlankPage", "Insert a blank page", "Add an empty page after the current page.", "Organize", document.InsertBlankCommand,
            () => Allowed(document.CanInsertBlankPages));
        Add("Forms", "Fill and edit forms", "Fill fields or author supported AcroForm controls.", "Edit", document.ShowFormsModeCommand, Loaded, true, workspace: true);
        Add("PreviousFormField", "Previous form field", "Select the previous field and show its page, keeping unapplied values.", "Edit", document.SelectPreviousFormFieldCommand,
            () => Loaded() ?? (!document.HasFormFields ? Text("NoFormFields", "This document has no named form fields.") :
                !document.CanSelectPreviousFormField ? Text("FirstFormField", "The first form field is selected.") : null), workspace: true);
        Add("NextFormField", "Next form field", "Select the next field and show its page, keeping unapplied values.", "Edit", document.SelectNextFormFieldCommand,
            () => Loaded() ?? (!document.HasFormFields ? Text("NoFormFields", "This document has no named form fields.") :
                !document.CanSelectNextFormField ? Text("LastFormField", "The last form field is selected.") : null), workspace: true);
        Add("Protect", "Protect and sign", "Inspect protection, sign, or protect a document copy.", "Security", document.ShowProtectModeCommand, Loaded, true, workspace: true);
        Add("Redact", "Redact content", "Mark content for reviewed permanent removal.", "Security", document.BeginRedactionCommand, () => Allowed(document.CanRedact), true, workspace: true);
        Add("Convert", "Convert files", "Convert supported Office, web, markup, PDF, and image files.", "Convert", document.ShowConversionWorkbenchCommand, tool: true);
        Add("Provenance", "File origin and text integrity", "Assess supported origin records and Unicode findings, review selected carrier removal, and export a report.", "Review", document.ShowProvenanceCommand, tool: true);
        Add("Project", "Project schedules", "Inspect stored dates and rename a task in a separate copy.", "Convert", document.ShowProjectWorkbenchCommand, tool: true);
        Add("CleanForSharing", "Clean before sharing", "Remove names, comments and other hidden data from a copy of a file.", "Security", document.ShowShareCleanerCommand, tool: true);
        Add("InspectReport", "Inspect report", "Check a local RPT, RDL or RDLC definition without running the report.", "File", document.InspectReportCommand, tool: true);
        Add("Invoices", "Invoices", "Inspect and validate invoice XML, convert formats, render PDFs, or edit source headers.", "Convert", document.ShowInvoiceWorkbenchCommand, tool: true);
        Add("PublishBook", "Publish a book", "Import manuscripts, organize chapters, review and export an EPUB book.", "Convert", document.ShowBookWorkbenchCommand, tool: true);
        Add("Jobs", "Jobs", "Follow active work, saved folder jobs and their results.", "Navigate", document.ShowJobsCommand);
        Add("Ocr", "Make PDF searchable", "Recognize scanned pages and add a searchable text layer.", "Convert", document.ShowOcrCommand, tool: true);
        Add("Assemble", "Assemble PDF", "Combine PDFs, images, Office files, folders, and ZIP archives.", "Organize", document.ShowAssemblyCommand, tool: true);
        Add("Export", "Export page images", "Export selected PDF pages to image files.", "Output", document.ShowPageExportCommand, tool: true);
        Add("Print", "Preview print sheets", "Inspect planned print sheets and page placement.", "Output", document.ShowPrintPreviewCommand, tool: true, keys: [Primary(Key.P)], textEntry: true);
        Add("Inspect", "Inspect document", "Review structure, security, and document findings.", "Review", document.ShowInspectCommand, tool: true);
        Add("Compare", "Compare PDFs", "Compare two PDFs and inspect the resulting report.", "Review", document.ShowCompareCommand, tool: true);
        Add("Optimize", "Optimize PDF", "Plan and run supported lossless optimization.", "Output", document.ShowOptimizeCommand, tool: true);
        Add("Repair", "Plan PDF repair", "Inspect repair findings before choosing an output.", "Review", document.ShowRepairPlanCommand, tool: true);
        Add("Sanitize", "Sanitize PDF", "Remove forbidden actions and payloads, then verify the output.", "Security", document.ShowSanitizeCommand, tool: true);
        Add("FitPage", "Fit page", "Show the complete current page.", "Read", document.FitPageCommand, Loaded, keys: [Primary(Key.D0), Primary(Key.NumPad0)]);
        Add("ActualSize", "Actual size", "Display the document at its natural scale.", "Read", document.ActualSizeCommand, Loaded, keys: [Primary(Key.D1), Primary(Key.NumPad1)]);
        Add("FitWidth", "Fit width", "Fit the current page to the reading area.", "Read", document.FitWidthCommand, Loaded, keys: [Primary(Key.D2), Primary(Key.NumPad2)]);
        Add("ZoomIn", "Zoom in", "Increase document magnification.", "Read", document.ZoomInCommand, Loaded, keys: [Primary(Key.OemPlus), Primary(Key.OemPlus, KeyModifiers.Shift), Primary(Key.Add)]);
        Add("ZoomOut", "Zoom out", "Decrease document magnification.", "Read", document.ZoomOutCommand, Loaded, keys: [Primary(Key.OemMinus), Primary(Key.Subtract)]);
        Add("Watermark", "Add a watermark", "Preview and place text or image watermarks on selected pages.", "Edit", document.ApplyWatermarkCommand, () => Allowed(document.CanEditPageContent));
        Add("PageNumbers", "Add page numbers", "Number every page; undo removes them until you save.", "Edit", document.ApplyPageNumbersCommand, () => Allowed(document.CanEditPageContent));
        Add("FlattenAnnotations", "Flatten all annotations", "Merge comments and markup into the page content so they can no longer be edited.", "Edit", document.FlattenAllAnnotationsCommand, () => Allowed(document.CanEditAnnotations));
        Add("Split", "Split into documents", "Preview splitting this PDF into several documents, then save them.", "Organize", document.SplitCommand, () => Allowed(document.CanExtractPages));
        Add("CompareSideBySide", "Compare side by side", "Open another PDF next to this one with synchronized scrolling.", "Review", document.OpenComparisonCommand, Loaded);
        Add("ValidateSignatures", "Validate signatures", "Check the digital signatures in this document and report their status.", "Security", document.ValidateSignaturesCommand, Loaded);
        Add("PageNightMode", "Page night mode", "Show pages with dark backgrounds for low-light reading; the document is unchanged.", "Read", document.TogglePageNightModeCommand, Loaded);
        Add("RotateViewLeft", "Rotate view left", "Turn the reader view left without changing the PDF.", "Read", document.RotateViewLeftCommand, Loaded);
        Add("RotateViewRight", "Rotate view right", "Turn the reader view right without changing the PDF.", "Read", document.RotateViewRightCommand, Loaded);
        Add("ResetViewRotation", "Reset view rotation", "Return the reader to the PDF's saved page orientation.", "Read", document.ResetViewRotationCommand, Loaded);
        Add("Assistant", "Document assistant", "Show or hide the assistant that answers questions about this document.", "Navigate", document.ToggleAssistantCommand);        // Fill and sign: these open the Forms task so the placement hint and the page are where the user expects.
        CommunityToolkit.Mvvm.Input.RelayCommand InForms(System.Windows.Input.ICommand operation, string? parameter = null) => new(() => {
            document.ShowFormsModeCommand.Execute(null);
            if (operation.CanExecute(parameter)) operation.Execute(parameter);
        });
        Add("PlaceDate", "Add today's date", "Place today's date on the page where you click next.", "Edit",
            InForms(document.PlaceDateCommand), () => Allowed(document.CanFillAndSign), workspace: true);
        Add("CreateSignature", "Create a signature", "Draw, type, or choose an image for a signature, then place it on the page.", "Edit",
            InForms(document.CreateSignatureCommand, "Signature"), () => Allowed(document.CanFillAndSign), workspace: true);
        Add("CreateInitials", "Create initials", "Draw, type, or choose an image for initials, then place them on the page.", "Edit",
            InForms(document.CreateSignatureCommand, "Initials"), () => Allowed(document.CanFillAndSign), workspace: true);
        Add("FlattenFormField", "Flatten the selected field", "Turn the selected form field into fixed page content.", "Edit",
            document.FlattenSelectedFormFieldCommand,
            () => Allowed(document.CanFlattenForms) ?? (!document.CanFlattenSelectedFormField ? Text("SelectFormField", "Select a form field first.") : null));
        Add("FlattenForms", "Flatten all form fields", "Turn every form field into fixed page content so values can no longer be changed.", "Edit",
            document.FlattenAllFormFieldsCommand, () => Allowed(document.CanFlattenForms));
        Add("BatesNumbers", "Add Bates numbers", "Stamp sequential Bates numbers using the prefix, start number, and position set in Protect.", "Security",
            document.ApplyBatesNumberingCommand, () => Allowed(document.CanEditPageContent));
        // Annotation and editing tools are searchable; choosing one switches to its mode first.
        foreach (StudioEditorTool editorTool in StudioEditorTools.Searchable) {
            bool annotate = editorTool.Mode == StudioDocumentMode.Annotate;
            var choose = new CommunityToolkit.Mvvm.Input.RelayCommand(() => {
                if (annotate) document.ShowAnnotateModeCommand.Execute(null);
                else document.ShowEditModeCommand.Execute(null);
                if (document.SelectEditorToolCommand.CanExecute(editorTool.Tool)) document.SelectEditorToolCommand.Execute(editorTool.Tool);
            });
            Add(editorTool.CommandId, localizer.Get(editorTool.NameKey),
                annotate ? Text("AnnotationTool.Description", "Comment and markup tool. Choosing it switches to Annotate.")
                         : Text("EditTool.Description", "Content editing tool. Choosing it switches to Edit."),
                annotate ? "Review" : "Edit", choose,
                () => Allowed(annotate ? document.CanEditAnnotations : document.CanEditPageContent),
                shortcut: editorTool.Key?.ToString() ?? string.Empty, workspace: true);
        }        Add("Home", "Home", "Open recent documents and starting tasks.", "Navigate", document.ShowHomeCommand);
        Add("Tools", "Tools", "Search the document tool catalog.", "Navigate", document.ShowToolsCommand);
        Add("Settings", "Settings", "Change appearance and interface preferences.", "Navigate", document.ShowSettingsCommand, keys: [Primary(Key.OemComma)], textEntry: true);
        Items = _byId.Values.ToArray();
        Start = new StudioStartGallery(document, this, localizer);
        document.PropertyChanged += OnDocumentChanged;
    }

    /// <summary>The start screen's tool gallery over these commands.</summary>
    public StudioStartGallery Start { get; }

    public IReadOnlyList<StudioCommandItem> Items { get; }
    public StudioCommandItem this[string id] => _byId[id];
    public string ToolQuery {
        get => _toolQuery;
        set { if (SetProperty(ref _toolQuery, value ?? string.Empty)) { OnPropertyChanged(nameof(FilteredTools)); OnPropertyChanged(nameof(FilteredToolGroups)); OnPropertyChanged(nameof(HasTools)); } }
    }
    public IReadOnlyList<StudioCommandItem> FilteredTools => Search(ToolQuery, toolsOnly: true);
    public bool HasTools => FilteredTools.Count > 0;

    // Tools follow the order of document work: change it, review it, arrange it, convert it, produce output, secure it.
    private static readonly string[] ToolCategoryOrder = ["Edit", "Review", "Organize", "Convert", "Output", "Security"];

    /// <summary>Matching tools grouped by category in a stable task order, for the Tools page and the application menu.</summary>
    public IReadOnlyList<StudioCommandGroup> FilteredToolGroups => GroupTools(ToolQuery);

    internal IReadOnlyList<StudioCommandGroup> GroupTools(string? query) => Search(query, toolsOnly: true)
        .GroupBy(item => item.CategoryId)
        .OrderBy(group => Array.IndexOf(ToolCategoryOrder, group.Key) is var index and >= 0 ? index : int.MaxValue)
        .Select(group => new StudioCommandGroup(group.First().Category, group.ToArray()))
        .ToArray();

    public IReadOnlyList<StudioCommandItem> Search(string? query, bool toolsOnly = false) {
        string[] terms = (query ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        return Items.Where(item => (!toolsOnly || item.IsTool) && terms.All(term =>
            (item.Id + " " + item.Title + " " + item.Description + " " + item.Category + " " + item.Shortcut)
                .Contains(term, StringComparison.CurrentCultureIgnoreCase))).ToArray();
    }

    /// <summary>The command a key press runs, honouring text fields that own their own editing keys.</summary>
    internal StudioCommandItem? FindByGesture(Key key, KeyModifiers modifiers, bool textEntryFocused) =>
        Items.FirstOrDefault(item => (!textEntryFocused || item.RunsInTextEntry) &&
            item.Gestures.Any(gesture => StudioShortcuts.Matches(gesture, key, modifiers)));

    /// <summary>Records a command chosen from the palette so it ranks first next time in this session.</summary>
    internal void MarkUsed(string id) {
        _recent.Remove(id);
        _recent.Insert(0, id);
        if (_recent.Count > 8) _recent.RemoveAt(_recent.Count - 1);
    }

    internal int RecentRank(string id) {
        int index = _recent.IndexOf(id);
        return index < 0 ? int.MaxValue : index;
    }

    private void OnDocumentChanged(object? sender, PropertyChangedEventArgs e) {
        foreach (StudioCommandItem item in Items) item.Refresh();
    }

    public void Dispose() => _document.PropertyChanged -= OnDocumentChanged;
}

/// <summary>A titled set of commands shown together.</summary>
public sealed record StudioCommandGroup(string Title, IReadOnlyList<StudioCommandItem> Items);
