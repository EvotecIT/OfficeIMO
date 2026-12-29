import SwiftUI

/// A document's window or scene. Regular width places the page list beside the
/// page; compact width presents it and the inspector as sheets.
struct DocumentWindow: View {
    @State private var session: DocumentSession
    @State private var password = ""
    @State private var isAddingNote = false
    /// The tool this window was opened for, until the PDF is ready. Closing the window drops it.
    @State private var requestedTool: StudioTool?
    @State private var toolLaunch: Task<Void, Never>?
    #if os(macOS)
    @Environment(\.newDocument) private var newDocument
    @Environment(\.dismissWindow) private var dismissWindow
    #endif
    @State private var noteText = ""
    @State private var importPassword = ""
    @Environment(\.undoManager) private var undoManager
    #if os(iOS)
    @State private var isClosing = false
    @Environment(\.accessibilityVoiceOverEnabled) private var voiceOver
    @Environment(\.accessibilitySwitchControlEnabled) private var switchControl
    #endif
    @Environment(\.dismiss) private var dismiss
    @Environment(\.scenePhase) private var scenePhase
    #if os(iOS)
    @Environment(\.horizontalSizeClass) private var sizeClass
    #endif
    let fileURL: URL?
    /// A title for windows the system's document group does not title.
    var title: String?

    init(document: StudioDocument, fileURL: URL?, title: String? = nil) {
        _session = State(initialValue: DocumentSession(document: document))
        self.fileURL = fileURL
        self.title = title
    }

    private var isCompact: Bool {
        #if os(iOS)
        sizeClass == .compact
        #else
        false
        #endif
    }

    /// Starts the tool this window was opened for once the PDF is ready, and drops it when the PDF can't be opened.
    private func startRequestedTool() {
        guard session.toolReadiness != .waiting, let tool = requestedTool else { return }
        requestedTool = nil
        guard session.toolReadiness == .ready else { return }
        // The tool asked for last wins.
        toolLaunch?.cancel()
        toolLaunch = Task { await session.startRequested(tool) }
    }

    #if os(macOS)
    /// The Mac brings a file's one window forward, even when that window couldn't open the file. The other platforms open
    /// the file in a new window, so there an open window leaves the tool to it.
    private func takeToolForOpenWindow() {
        guard let tool = ToolRequest.shared.take(for: fileURL) else { return }
        if case .failed(let message) = session.state {
            session.noticeTitle = String(localized: tool.title)
            session.notice = message
            return
        }
        requestedTool = tool
        startRequestedTool()
    }
    #endif

    /// Remembers the part of the document in view for the next time it opens.
    private func keepPlace() {
        guard session.isReady else { return }
        let place = session.readingPlace.flatMap { $0.page == session.currentPage ? $0 : nil }
        ReadingPlaces.keep(place ?? ReadingPlace(page: session.currentPage, zoom: session.zoomToFit), for: fileURL)
    }

    private func cancelOpening() {
        requestedTool = nil
        session.cancelOpening()
        #if os(macOS)
        // A window ignores dismiss while its prompt is still closing, which would leave it in the way of opening the file again.
        guard let fileURL, let document = NSDocumentController.shared.document(for: fileURL) else { return dismiss() }
        Task { document.close() }
        #else
        LaunchDocuments.endActivity(of: fileURL)
        dismiss()
        #endif
    }

    var body: some View {
        layout
            #if os(macOS)
            // Continuity Camera delivers here; a scan becomes a new document rather than changing this one.
            .importsItemProviders([.image]) { ScanSources.newDocument(from: $0, newDocument) }
            .onAppear { dismissWindow(id: StartWindow.id) }
            .onChange(of: ToolRequest.shared.id) { takeToolForOpenWindow() }
            #endif
            .onDisappear {
                toolLaunch?.cancel()
                keepPlace()
                session.forgetReadingText()
                #if os(iOS)
                LaunchDocuments.documentClosed(fileURL)
                #endif
            }
            .onChange(of: scenePhase) { _, phase in if phase != .active { keepPlace() } }
            .focusedSceneValue(\.documentSession, session)
            .task {
                if session.isPageListShown == nil { session.isPageListShown = !isCompact }
                session.undoManager = undoManager
                if let tool = ToolRequest.shared.take(for: fileURL) { requestedTool = tool }
                await session.load(originalURL: fileURL)
                // Loading goes on after the window is closed.
                if !Task.isCancelled { startRequestedTool() }
                #if os(iOS)
                session.transientNotice = LaunchDocuments.pendingNotice
                LaunchDocuments.pendingNotice = nil
                #endif
            }
            .onChange(of: session.toolReadiness) { startRequestedTool() }
            .onChange(of: undoManager) { session.undoManager = undoManager }
            .onChange(of: fileURL) { _, url in Task { await session.updateOriginalURL(url) } }
            .confirmationDialog("Recover Unsaved Changes", isPresented: recoveryPrompt, titleVisibility: .visible) {
                Button("Restore Changes") { session.resolveRecovery(restore: true) }
                Button("Discard Recovery Copy", role: .destructive) { session.resolveRecovery(restore: false) }
                Button("Cancel", role: .cancel) { cancelOpening() }
            } message: {
                Text("A recovery copy contains changes from the last session. Restore them or discard the copy to keep the saved document.")
            }
            .alert("Password Required", isPresented: passwordPrompt) {
                SecureField("Password", text: $password)
                Button("Open") {
                    let entered = password
                    password = ""
                    Task { await session.load(password: entered, originalURL: fileURL) }
                }
                Button("Cancel", role: .cancel) {
                    password = ""
                    cancelOpening()
                }
            } message: {
                if case .needsPassword(retry: true) = session.state {
                    Text("The password is incorrect. Try again.")
                } else {
                    Text("This document is protected. Enter its password to open it.")
                }
            }
            .fileExporter(isPresented: exportShown, document: session.extractedPages?.document,
                          contentType: .pdf, defaultFilename: session.extractedPages?.url.deletingPathExtension().lastPathComponent) { result in
                if let url = session.extractedPages?.url { try? FileManager.default.removeItem(at: url.deletingLastPathComponent()) }
                session.extractedPages = nil
                if case .failure(let error) = result { session.errorMessage = error.localizedDescription }
            }
            .sheet(item: $session.securitySheet, onDismiss: { session.presentPendingExport() }) { sheet in
                SecuritySheetView(session: session, sheet: sheet)
            }
            .modifier(TextBoxPrompt(session: session))
            .comparing(session)
            // The Tools menu and the task menu enable their commands from the structure of the revision shown.
            .task(id: "\(session.isReady)-\(session.revision)") { await session.loadStructure() }
            .sheet(item: $session.structureSheet, onDismiss: { session.presentPendingExportedFile() }) { sheet in
                StructureSheetView(session: session, sheet: sheet)
            }
            .sheet(item: $session.formFieldSheet) { sheet in
                FormFieldSheetView(session: session, sheet: sheet)
            }
            .sheet(isPresented: $session.isCreatingSignature) {
                SignaturePad(session: session)
            }
            .fileImporter(isPresented: $session.isChoosingPagesToImport, allowedContentTypes: PageSources.contentTypes,
                          allowsMultipleSelection: true) { result in
                switch result {
                case .success(let urls): session.importPages(from: urls)
                case .failure(let error): session.errorMessage = error.localizedDescription
                }
            }
            .alert(importPasswordTitle, isPresented: importPasswordShown) {
                SecureField("Password", text: $importPassword)
                Button("Insert") {
                    let entered = importPassword
                    importPassword = ""
                    session.continueImport(password: entered)
                }
                Button("Cancel", role: .cancel) {
                    importPassword = ""
                    session.pendingImport = nil
                }
            } message: {
                if session.pendingImport?.needed.isRetry == true {
                    Text("The password is incorrect. Try again.")
                } else {
                    Text("Enter its password to insert its pages.")
                }
            }
            .overlay(alignment: .bottom) {
                if let progress = session.recognitionProgress {
                    RecognitionProgressBar(progress: progress) { session.cancelEdit() }
                }
            }
            .alert(session.noticeTitle ?? String(localized: "No Text Added"), isPresented: noticeShown) {
                Button("OK") {
                    session.notice = nil
                    session.noticeTitle = nil
                }
            } message: {
                Text(session.notice ?? "")
            }
            .alert("The Change Couldn’t Be Made", isPresented: errorShown) {
                Button("OK") { session.errorMessage = nil }
            } message: {
                Text(session.errorMessage ?? "")
            }
    }

    private var recoveryPrompt: Binding<Bool> {
        // Dismissing the popover must not silently skip the recovery decision.
        Binding { session.needsRecoveryDecision } set: { _ in }
    }

    private var noticeShown: Binding<Bool> {
        Binding { session.notice != nil } set: { if !$0 { session.notice = nil } }
    }

    private var importPasswordShown: Binding<Bool> {
        Binding { session.pendingImport != nil } set: { if !$0 { session.pendingImport = nil } }
    }

    private var importPasswordTitle: String {
        guard let name = session.pendingImport?.needed.name else { return String(localized: "Password Required") }
        return String(localized: "“\(name)” Is Protected")
    }

    @ViewBuilder private var layout: some View {
        if isCompact {
            column
                .sheet(isPresented: pageListShown) {
                    PageListSheet(session: session)
                }
        } else {
            #if os(iOS)
            // DocumentGroup owns iOS navigation. A nested navigation split view
            // repeats its document title and back button in regular width.
            HStack(spacing: 0) {
                if session.task != .pages && session.isPageListShown != false {
                    PageSidebar(session: session)
                        .frame(width: 180)
                    Divider()
                }
                column
                    .frame(maxWidth: .infinity, maxHeight: .infinity)
            }
            #else
            NavigationSplitView(columnVisibility: columnVisibility) {
                PageSidebar(session: session)
                    .navigationSplitViewColumnWidth(min: 150, ideal: 180, max: 260)
            } detail: {
                column
            }
            #endif
        }
    }

    /// The page column with its bars and inspector, which belong to the column rather than the whole split view.
    private var column: some View {
        detail
            .inspector(isPresented: $session.isInspectorShown) {
                DocumentInspector(session: session)
                    .inspectorColumnWidth(min: 240, ideal: 280, max: 360)
                    // In compact width the inspector is a sheet over the page.
                    .presentationDetents([.medium, .large])
                    .presentationDragIndicator(.visible)
                    .presentationBackgroundInteraction(.enabled(upThrough: .medium))
            }
            .toolbar { DocumentToolbar(session: session, fileURL: fileURL, isCompact: isCompact, isAddingNote: $isAddingNote) }
            .fileExporter(isPresented: exportedFileShown, document: session.exportedFile?.document,
                          contentType: session.exportedFile?.contentType ?? .data, defaultFilename: session.exportedFile?.name) { result in
                session.exportedFile = nil
                if case .failure(let error) = result { session.errorMessage = error.localizedDescription }
            }
            .fileImporter(isPresented: $session.isChoosingAttachment, allowedContentTypes: [.item]) { result in
                switch result {
                case .success(let url): session.attach(url)
                case .failure(let error): session.errorMessage = error.localizedDescription
                }
            }
            .alert("Add Note", isPresented: $isAddingNote) {
                TextField("Note", text: $noteText, axis: .vertical)
                Button("Add") {
                    let text = noteText.trimmingCharacters(in: .whitespacesAndNewlines)
                    noteText = ""
                    if !text.isEmpty { session.addNote(text, page: session.currentPage, at: session.viewCenterOnPage) }
                }
                Button("Cancel", role: .cancel) { noteText = "" }
            } message: {
                Text("The note goes in the middle of the page in view.")
            }
            .modifier(OptionalTitle(title: title))
            #if os(iOS)
            // Back leaves Markup or Pages for reading first, and closes the document only from there.
            .background {
                BackToReading(isActive: session.isReady && session.task != .read) { session.task = .read } willClose: {
                    LaunchDocuments.documentWillClose(fileURL)
                    isClosing = true
                }
            }
            .task(id: isClosing) {
                // The document can stay open, when it couldn't be saved.
                guard isClosing, (try? await Task.sleep(for: .seconds(3))) != nil else { return }
                isClosing = false
            }
            .onChange(of: isLoaded, initial: true) { _, loaded in if loaded { DocumentHandover.end() } }
            .toolbarTitleDisplayMode(.inline)
            // Without its bars the document fills the screen, until a tap or anything but reading brings them back.
            .toolbarVisibility(session.isFullScreen ? .hidden : .automatic, for: .navigationBar)
            // iOS leaves a closing document's bottom bar over the start screen for a moment.
            .toolbarVisibility(session.isFullScreen || isClosing ? .hidden : .automatic, for: .bottomBar)
            .statusBarHidden(session.isFullScreen)
            .persistentSystemOverlays(session.isFullScreen ? .hidden : .automatic)
            .animation(.default, value: session.isFullScreen)
            .onChange(of: voiceOver || switchControl, initial: true) { _, needed in session.needsBars = needed }
            .onChange(of: session.isJustReading) { _, reading in if !reading { session.leaveFullScreen() } }
            #endif
    }

    #if os(iOS)
    /// Whether there is something to show: the pages, a question for the password or what went wrong.
    private var isLoaded: Bool { if case .loading = session.state { false } else { true } }
    #endif

    @ViewBuilder private var detail: some View {
        switch session.state {
        case .loading, .needsPassword:
            ProgressView()
                .frame(maxWidth: .infinity, maxHeight: .infinity)
        case .failed(let message):
            ContentUnavailableView {
                Label("Can’t Open This Document", systemImage: "exclamationmark.triangle")
            } description: {
                Text(message)
            }
        case .ready:
            VStack(spacing: 0) {
                taskHeader
                Group {
                    switch session.task {
                    case .read, .markup: ReadView(session: session)
                    case .pages: PagesTaskView(session: session, isCompact: isCompact)
                    }
                }
                // Over the pages, which would otherwise move when the notice comes and goes.
                .overlay(alignment: .top) { notice }
            }
            .onChange(of: session.task) { _, task in
                if task != .read { session.endEditingForm() }
                let formHint = String(localized: "To fill in the form, go back to Read.")
                if task == .markup, session.formFields(session.currentPage)?.fields.contains(where: \.isFillable) == true {
                    session.transientNotice = formHint
                } else if session.transientNotice == formHint {
                    session.transientNotice = nil
                }
            }
            .task(id: session.transientNotice) {
                guard session.transientNotice != nil else { return }
                try? await Task.sleep(for: .seconds(5))
                if !Task.isCancelled { session.transientNotice = nil }
            }
        }
    }

    /// What sits above the pages: the tasks on iPad and iPhone, and search when it is open.
    @ViewBuilder private var taskHeader: some View {
        #if os(iOS)
        if !session.isFullScreen {
            Picker("Task", selection: $session.task) {
                ForEach(StudioTask.allCases) { Text($0.title).tag($0) }
            }
            .pickerStyle(.segmented)
            .accessibilityIdentifier(StudioAccessibilityID.taskPicker)
            .padding(.horizontal, 16)
            .padding(.vertical, 6)
        }
        if session.isSearchFocused, session.task != .pages { SearchField(session: session) }
        #endif
    }

    /// A short notice that goes away by itself.
    private var notice: some View {
        ZStack {
            if let notice = session.transientNotice {
                Label(notice, systemImage: "info.circle")
                    .font(.callout)
                    .padding(.horizontal, 14)
                    .padding(.vertical, 8)
                    .glassEffect(.regular, in: .capsule)
                    .padding(.vertical, 6)
                    .transition(.opacity)
            }
        }
        .animation(.default, value: session.transientNotice)
        .allowsHitTesting(false)
    }

    #if os(macOS)
    /// The Pages task shows every page itself, so the page list steps aside while it is open.
    private var columnVisibility: Binding<NavigationSplitViewVisibility> {
        Binding {
            session.task == .pages || session.isPageListShown == false ? .detailOnly : .all
        } set: {
            if session.task == .read { session.isPageListShown = $0 != .detailOnly }
        }
    }
    #endif

    private var pageListShown: Binding<Bool> {
        Binding { session.isPageListShown == true } set: { session.isPageListShown = $0 }
    }

    private var passwordPrompt: Binding<Bool> {
        Binding {
            if case .needsPassword = session.state { true } else { false }
        } set: { _ in }
    }

    private var exportShown: Binding<Bool> {
        Binding { session.extractedPages != nil } set: { _ in }
    }

    private var exportedFileShown: Binding<Bool> {
        Binding { session.exportedFile != nil } set: { _ in }
    }

    private var errorShown: Binding<Bool> {
        Binding { session.errorMessage != nil } set: { if !$0 { session.errorMessage = nil } }
    }
}

/// The Read task: the pages, with the page number floating over them while they scroll.
struct ReadView: View {
    @Bindable var session: DocumentSession
    @State private var isIndicatorShown = false
    @Environment(\.accessibilityVoiceOverEnabled) private var isVoiceOverEnabled

    var body: some View {
        pages
            #if os(macOS)
            // The scroll view runs under the toolbar and insets itself for it; the sidebar keeps its own column.
            .ignoresSafeArea(edges: showsText ? [] : .vertical)
            #else
            // The scroll view runs under the bars and the floating sidebar and insets the pages by the safe area.
            .ignoresSafeArea(edges: showsText ? [] : .all)
            #endif
            .overlay(alignment: .bottom) {
                // The page number and the find controls float over the pages as glass that samples them together.
                GlassEffectContainer(spacing: 12) {
                    VStack(spacing: 10) {
                        if isIndicatorShown {
                            Text("\(session.currentPage) of \(session.pageCount)")
                                .font(.callout.weight(.medium))
                                .monospacedDigit()
                                .padding(.horizontal, 14)
                                .padding(.vertical, 8)
                                .glassEffect(.regular, in: .capsule)
                                .transition(.opacity)
                                .accessibilityHidden(true)
                        }
                        if session.pageDragTool == .redaction {
                            RedactionBanner(session: session)
                        } else if session.isEditingForm {
                            FormEditingBanner(session: session)
                        } else if session.pendingSignature != nil {
                            SigningBanner(session: session)
                        } else if let tool = shapeBannerTool {
                            ShapeBanner(session: session, tool: tool)
                        } else if session.isSearching || session.searchResult != nil {
                            FindBar(session: session)
                        }
                    }
                }
                .padding(.bottom, 12)
            }
            #if os(macOS)
            .searchable(text: $session.searchText, isPresented: $session.isSearchFocused, prompt: Text("Search"))
            .onSubmit(of: .search) { session.runSearch() }
            #endif
            .onChange(of: session.searchText) { _, text in
                if text.isEmpty { session.clearSearch() }
            }
            .task(id: "\(session.currentPage)-\(session.revision)-\(session.isReady)") {
                // The page in view and its neighbours have their text ready for selection. Nothing is read while a
                // recovery copy waits for a decision, and discarding it keeps the revision, so being ready counts too.
                for page in [session.currentPage, session.currentPage + 1, session.currentPage - 1] where page >= 1 {
                    await session.loadPageText(page)
                    await session.loadFormFields(page)
                }
            }
            // VoiceOver reads comments where they sit on the pages, also once it is turned on while a page is shown.
            .task(id: "\(isVoiceOverEnabled)-\(session.revision)-\(session.isReady)") {
                if isVoiceOverEnabled { await session.loadComments() }
            }
            .task(id: "\(session.pageDragTool == .select)-\(session.currentPage)-\(session.revision)") {
                // Selecting markup on the page needs the page's annotations.
                if session.pageDragTool == .select { await session.loadAnnotations() }
            }
            .task(id: session.currentPage) {
                guard session.pageCount > 1 else { return }
                withAnimation(.easeOut(duration: 0.15)) { isIndicatorShown = true }
                try? await Task.sleep(for: .seconds(1.5))
                withAnimation(.easeIn(duration: 0.3)) { isIndicatorShown = false }
            }
            .accessibilityElement(children: .contain)
            .accessibilityLabel("Page \(session.currentPage) of \(session.pageCount)")
            .accessibilityIdentifier(showsText ? StudioAccessibilityID.textMode : StudioAccessibilityID.pages)
    }

    /// Search, forms, signatures and marking up happen on the pages, so those show again meanwhile.
    private var showsText: Bool { session.isTextMode && session.isJustReading }

    @ViewBuilder private var pages: some View {
        if showsText { TextModeView(session: session) } else { PageCanvas(session: session) }
    }

    /// The shape a drag draws on iPad and iPhone, where the banner over the pages names it; the Mac's toolbar does.
    private var shapeBannerTool: ShapeTool? {
        #if os(iOS)
        if case .shape(let tool)? = session.pageDragTool { return tool }
        if session.pageDragTool == .select { return .select }
        #endif
        return nil
    }
}

/// The search hit count with previous and next, as Safari and Preview show it while finding.
#if os(iOS)
/// The search field on iPad and iPhone, under the navigation bar while search is open.
private struct SearchField: View {
    @Bindable var session: DocumentSession
    @FocusState private var isFocused: Bool

    var body: some View {
        HStack(spacing: 10) {
            Label("Search", systemImage: "magnifyingglass").labelStyle(.iconOnly).foregroundStyle(.secondary)
            TextField("Search", text: $session.searchText)
                .accessibilityIdentifier(StudioAccessibilityID.searchField)
                .focused($isFocused)
                .submitLabel(.search)
                .autocorrectionDisabled()
                .textInputAutocapitalization(.never)
                .onSubmit { session.runSearch() }
            Button("Done", systemImage: "xmark.circle.fill") {
                session.searchText = ""
                session.clearSearch()
                session.isSearchFocused = false
            }
            .labelStyle(.iconOnly)
            .accessibilityIdentifier(StudioAccessibilityID.searchClose)
            .foregroundStyle(.secondary)
        }
        .padding(.horizontal, 14)
        .padding(.vertical, 10)
        .glassEffect(.regular, in: .capsule)
        .padding(.horizontal, 16)
        .padding(.vertical, 6)
        .onAppear { isFocused = true }
    }
}
#endif

struct FindBar: View {
    let session: DocumentSession

    var body: some View {
        HStack(spacing: 4) {
            Group {
                if session.isSearching {
                    ProgressView(value: session.searchProgress ?? 0)
                        .progressViewStyle(.circular)
                        .controlSize(.small)
                }
                if let index = session.currentHitIndex, !session.searchHits.isEmpty {
                    Text("\(index + 1) of \(session.searchHits.count)").monospacedDigit()
                        .accessibilityIdentifier(StudioAccessibilityID.searchPosition)
                } else if session.isSearching {
                    Text("Searching…")
                } else {
                    Text("No Results")
                }
            }
            .font(.callout.weight(.medium))
            .padding(.leading, 10)
            .accessibilityAddTraits(.updatesFrequently)

            Group {
                Button("Previous", systemImage: "chevron.up") { session.showHit(step: -1) }
                Button("Next", systemImage: "chevron.down") { session.showHit(step: 1) }
            }
            .frame(width: 36, height: 36)
            .contentShape(.rect)
        }
        .labelStyle(.iconOnly)
        .buttonStyle(.borderless)
        .disabled(session.searchHits.isEmpty)
        .padding(.horizontal, 6)
        .padding(.vertical, 2)
        .glassEffect(.regular, in: .capsule)
    }
}

private struct OptionalTitle: ViewModifier {
    let title: String?

    func body(content: Content) -> some View {
        if let title { content.navigationTitle(title) } else { content }
    }
}
