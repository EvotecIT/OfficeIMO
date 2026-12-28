import SwiftUI

/// How reading looks: the text alone, its size, and dark pages.
struct ReadingCommands: View {
    @Bindable var session: DocumentSession
    @AppStorage("ReadingTextScale") private var scale = 1.0

    var body: some View {
        Toggle("Text Mode", systemImage: "text.alignleft", isOn: $session.isTextMode)
            .disabled(!session.canReadText || session.facts?.canExtractContent == false || session.task != .read)
        if session.isTextMode {
            Button("Larger Text", systemImage: "textformat.size.larger") { scale = TextModeView.larger(scale) }
                .disabled(scale >= TextModeView.scales.upperBound)
            Button("Smaller Text", systemImage: "textformat.size.smaller") { scale = TextModeView.smaller(scale) }
                .disabled(scale <= TextModeView.scales.lowerBound)
        }
        Toggle("Dark Pages", systemImage: "moon", isOn: $session.darkPages)
    }
}

/// The window toolbar on the Mac, the navigation and bottom bars on iPad and iPhone. The system draws them as glass.
struct DocumentToolbar: ToolbarContent {
    @Bindable var session: DocumentSession
    let fileURL: URL?
    let isCompact: Bool
    @Binding var isAddingNote: Bool

    var body: some ToolbarContent {
        #if os(macOS)
        ToolbarItem(placement: .principal) {
            Picker("Task", selection: $session.task) {
                ForEach(StudioTask.allCases) { Text($0.title).tag($0) }
            }
            .pickerStyle(.segmented)
            .accessibilityIdentifier(StudioAccessibilityID.taskPicker)
            .disabled(!session.isReady)
        }
        ToolbarItemGroup(placement: .primaryAction) {
            pageActions
            if session.task == .markup {
                // Each segment shows its symbol and names its tool, rather than the symbol, to VoiceOver and in its tooltip.
                Picker("Tool", selection: markupChoice) {
                    Image(systemName: ShapeTool.select.systemImage).accessibilityLabel(Text(ShapeTool.select.title))
                        .help(Text(ShapeTool.select.title))
                        .tag(MarkupChoice.shape(.select))
                    ForEach(MarkupStyle.allCases) { style in
                        Image(systemName: style.systemImage).accessibilityLabel(Text(style.title)).help(Text(style.title))
                            .tag(MarkupChoice.style(style))
                    }
                }
                .pickerStyle(.segmented)
                // The shapes share one pull-down, as in Preview, which shows the shape a drag draws.
                Menu {
                    Picker("Shapes", selection: shapeChoice) {
                        ForEach(ShapeTool.shapes) { Label($0.title, systemImage: $0.systemImage).tag(Optional($0)) }
                    }
                    .pickerStyle(.inline)
                } label: {
                    Label("Shapes", systemImage: shapeChoice.wrappedValue?.systemImage ?? "square.on.circle")
                }
                .help("Shapes")
                ColorPicker("Colour", selection: markupColor, supportsOpacity: false)
                Button("Add Note", systemImage: "note.text.badge.plus") { isAddingNote = true }
                    .disabled(!session.canEditAnnotations)
            }
            if session.task == .read {
                ControlGroup {
                    Button("Zoom Out", systemImage: "minus.magnifyingglass") { session.zoom(.zoomOut) }
                    Button("Zoom In", systemImage: "plus.magnifyingglass") { session.zoom(.zoomIn) }
                } label: {
                    Label("Zoom", systemImage: "magnifyingglass")
                }
                .disabled(!session.isReady)
            }
            toolsMenu
            share
        }
        ToolbarItemGroup(placement: .primaryAction) {
            commentsButton
            inspectorToggle
        }
        #else
        if !isCompact {
            ToolbarItem(placement: .topBarLeading) {
                Button("Sidebar", systemImage: "sidebar.left") {
                    session.isPageListShown = !(session.isPageListShown ?? true)
                }
                .accessibilityIdentifier(StudioAccessibilityID.sidebarToggle)
                .disabled(session.task == .pages)
            }
        }
        if session.task == .markup {
            // The system tool picker takes the bottom of the screen, so Markup's commands sit at the top.
            ToolbarItemGroup(placement: .topBarTrailing) {
                undoRedo
                shapesMenu
                Button("Add Note", systemImage: "note.text.badge.plus") { isAddingNote = true }
                    .disabled(!session.canEditAnnotations)
            }
            ToolbarItem(placement: .confirmationAction) {
                Button("Done", systemImage: "checkmark") { session.task = .read }
                    .buttonStyle(.glassProminent)
                    .accessibilityIdentifier(StudioAccessibilityID.markupDone)
            }
        } else if session.task == .pages {
            ToolbarItemGroup(placement: .topBarTrailing) { undoRedo }
        }
        // In Markup the bottom bar stays empty: the tool picker is there.
        if session.task != .markup && isCompact {
            ToolbarItemGroup(placement: .topBarTrailing) {
                commentsButton
                inspectorToggle
            }
            // Separate items with flexible spacers, so each is its own glass control in the bottom bar.
            if session.task == .pages {
                ToolbarItem(placement: .bottomBar) { toolsMenu }
                ToolbarSpacer(.flexible, placement: .bottomBar)
                ToolbarItemGroup(placement: .bottomBar) { pageActions }
            } else {
                ToolbarItem(placement: .bottomBar) {
                    Button("Pages", systemImage: "rectangle.grid.1x2") { session.isPageListShown = true }
                        .disabled(!session.isReady)
                }
                ToolbarSpacer(.flexible, placement: .bottomBar)
                ToolbarItem(placement: .bottomBar) { layoutMenu }
                ToolbarSpacer(.flexible, placement: .bottomBar)
                ToolbarItemGroup(placement: .bottomBar) {
                    searchButton
                    toolsMenu
                    share
                }
            }
        } else if session.task != .markup {
            ToolbarItemGroup(placement: .topBarTrailing) {
                layoutMenu
                searchButton
                toolsMenu
                share
                commentsButton
                inspectorToggle
            }
            if session.task == .pages {
                ToolbarItemGroup(placement: .bottomBar) {
                    Spacer()
                    pageActions
                }
            }
        }
        #endif
    }

    #if os(iOS)
    /// Undo and Redo while editing, as Apple's editing apps show them; they act through the window's undo manager,
    /// which also serves the keyboard shortcuts and the three-finger gestures.
    @ViewBuilder private var undoRedo: some View {
        Button("Undo", systemImage: "arrow.uturn.backward") { session.undoEdit() }
            .disabled(!session.canUndoEdit || session.isWorking)
        Button("Redo", systemImage: "arrow.uturn.forward") { session.redoEdit() }
            .disabled(!session.canRedoEdit || session.isWorking)
    }
    #endif

    /// Actions on the selected pages, shown while the Pages task is open.
    @ViewBuilder private var pageActions: some View {
        if session.task == .pages {
            PageActionButtons(session: session, pages: session.selection.sorted())
        }
    }

    #if os(iOS)
    /// Selecting markup to move or resize it, and shapes and text boxes, which a drag on the page draws in place of the
    /// drawing tools until Done.
    private var shapesMenu: some View {
        Menu("Shapes", systemImage: "square.on.circle") {
            Picker("Shapes", selection: $session.shapeTool) {
                ForEach(ShapeTool.allCases) { Label($0.title, systemImage: $0.systemImage).tag(Optional($0)) }
            }
            .pickerStyle(.inline)
        }
        .disabled(!session.canEditAnnotations)
    }
    #endif

    #if os(macOS)
    /// The pen, the highlighter or a shape, as one choice.
    private var markupChoice: Binding<MarkupChoice> {
        Binding {
            session.shapeTool.map(MarkupChoice.shape) ?? .style(session.markupStyle)
        } set: { choice in
            switch choice {
            case .style(let style):
                session.markupStyle = style
                session.shapeTool = nil
            case .shape(let shape):
                session.shapeTool = shape
            }
        }
    }

    /// The shape a drag draws, if one is chosen.
    private var shapeChoice: Binding<ShapeTool?> {
        Binding {
            session.shapeTool == .select ? nil : session.shapeTool
        } set: { shape in
            session.shapeTool = shape
        }
    }

    private var markupColor: Binding<Color> {
        Binding {
            Color(red: session.markupColor.red, green: session.markupColor.green, blue: session.markupColor.blue)
        } set: { color in
            let resolved = NSColor(color).usingColorSpace(.sRGB) ?? .systemRed
            session.markupColor = EngineColor(red: Double(resolved.redComponent), green: Double(resolved.greenComponent),
                                              blue: Double(resolved.blueComponent))
        }
    }
    #endif

    /// How the pages are laid out, as the View menu does on the Mac.
    private var layoutMenu: some View {
        Menu {
            Section {
                ReadingCommands(session: session)
                Button("Full Screen", systemImage: "arrow.up.left.and.arrow.down.right") { session.toggleFullScreen() }
                    .disabled(!session.isJustReading || session.needsBars)
            }
            Picker("Reading Layout", selection: $session.readingLayout) {
                ForEach(ReadingLayout.allCases) { Label($0.title, systemImage: $0.systemImage).tag($0) }
            }
            .pickerStyle(.inline)
            Section {
                Button("Rotate View Left", systemImage: "rotate.left") { session.rotateView(clockwise: false) }
                Button("Rotate View Right", systemImage: "rotate.right") { session.rotateView(clockwise: true) }
            }
        } label: {
            Label("Reading Layout", systemImage: session.isTextMode ? "text.alignleft" : session.readingLayout.systemImage)
        }
        .accessibilityIdentifier(StudioAccessibilityID.readingLayout)
        .disabled(!session.isReady)
    }

    /// Opens the search field, which on iPad and iPhone appears only when it is asked for.
    private var searchButton: some View {
        Button("Search", systemImage: "magnifyingglass") {
            session.task = .read
            session.isSearchFocused = true
        }
        .disabled(!session.isReady || session.facts?.canExtractText == false)
        .accessibilityIdentifier(StudioAccessibilityID.searchButton)
    }

    /// What can be done to the document, as the Tools menu does on the Mac.
    private var toolsMenu: some View {
        Menu("Tools", systemImage: "wrench.and.screwdriver") {
            StructureCommands(session: session)
        }
        .disabled(!session.isReady)
    }

    @ViewBuilder private var share: some View {
        if let fileURL {
            #if os(iOS)
            DocumentShareButton(session: session, fileURL: fileURL)
            #else
            ShareLink(item: SharedDocument(session: session, fileURL: fileURL),
                      preview: SharePreview(fileURL.deletingPathExtension().lastPathComponent))
                .disabled(session.isWorking || session.hasPendingMarkup)
            #endif
        }
    }

    /// Opens the inspector on the comments, or closes it when it already shows them.
    private var commentsButton: some View {
        Button("Comments", systemImage: "text.bubble") {
            if session.isInspectorShown && session.inspectorPane == .comments {
                session.isInspectorShown = false
            } else {
                session.showComments()
            }
        }
        .disabled(!session.isReady)
        .help("Comments")
    }

    private var inspectorToggle: some View {
        Button("Inspector", systemImage: isCompact ? "info.circle" : "sidebar.trailing") {
            session.isInspectorShown.toggle()
        }
        .help(session.isInspectorShown ? "Hide Inspector" : "Show Inspector")
        .accessibilityIdentifier(StudioAccessibilityID.inspectorToggle)
    }
}
