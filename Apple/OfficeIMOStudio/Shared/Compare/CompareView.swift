import SwiftUI
import UniformTypeIdentifiers

/// Compare Documents: choosing the other PDF, then the list of differences beside both pages, or, in compact width, the
/// list and one page at a time.
struct CompareView: View {
    @State private var model: CompareModel
    @State private var isChoosing = false
    @State private var password = ""
    @State private var zoom = 1.0
    @State private var side = ComparedSide.this
    /// Whether compact width shows the pages rather than the list.
    @State private var isShowingPages = false
    @State private var isDropTarget = false
    private let initial: URL?
    private let done: () -> Void
    #if os(iOS)
    @Environment(\.horizontalSizeClass) private var widthClass
    private var isCompact: Bool { widthClass == .compact }
    #else
    private let isCompact = false
    #endif

    /// With a file to compare with, the comparison starts straight away; otherwise the file panel opens.
    init(document: CompareModel.Document, with other: URL? = nil, done: @escaping () -> Void) {
        _model = State(initialValue: CompareModel(document: document))
        initial = other
        self.done = done
    }

    var body: some View {
        NavigationStack {
            content
                .frame(maxWidth: .infinity, maxHeight: .infinity)
                .navigationTitle("Compare Documents")
                #if os(iOS)
                .navigationBarTitleDisplayMode(.inline)
                .navigationBarBackButtonHidden()
                #endif
                .toolbar { buttons }
                .navigationDestination(isPresented: $isShowingPages) { compactPages }
        }
        #if os(macOS)
        .frame(minWidth: 860, idealWidth: 1180, maxWidth: .infinity, minHeight: 560, idealHeight: 700, maxHeight: .infinity)
        #endif
        .fileImporter(isPresented: $isChoosing, allowedContentTypes: [.pdf]) { result in
            switch result {
            case .success(let url): model.compare(with: url)
            case .failure(let error): model.report(error)
            }
        }
        .task {
            if let initial { model.compare(with: initial) } else { isChoosing = true }
        }
        // However the presentation closes, the work stops and the copy goes.
        .onDisappear { model.reset() }
        .onChange(of: isCompact) { isShowingPages = false }
        .onChange(of: model.comparison) { isShowingPages = false; zoom = 1 }
        .alert("Password Required", isPresented: passwordShown) {
            SecureField("Password", text: $password)
            Button("Compare") {
                model.unlock(password: password)
                password = ""
            }
            Button("Cancel", role: .cancel) {
                password = ""
                model.reset()
            }
        } message: {
            if case .needsPassword(retry: true) = model.phase {
                Text("The password is incorrect. Try again.")
            } else {
                Text("“\(model.otherName ?? "")” is protected. Enter its password to compare it.")
            }
        }
    }

    private var passwordShown: Binding<Bool> {
        Binding { if case .needsPassword = model.phase { true } else { false } } set: { _ in }
    }

    private func close() {
        model.reset()
        done()
    }

    @ToolbarContentBuilder private var buttons: some ToolbarContent {
        if model.comparison != nil {
            ToolbarItem(placement: .cancellationAction) {
                if isCompact {
                    Button("Compare Another…", systemImage: "folder") { isChoosing = true }.labelStyle(.iconOnly)
                } else {
                    Button("Compare Another…") { isChoosing = true }
                }
            }
            ToolbarItem(placement: .confirmationAction) { Button("Done", action: close) }
        } else {
            ToolbarItem(placement: .cancellationAction) { Button("Cancel", action: close) }
        }
    }

    @ViewBuilder private var content: some View {
        switch model.phase {
        case .choosing, .needsPassword: chooser
        case .comparing:
            VStack(spacing: 14) {
                ProgressView()
                Text("Comparing with “\(model.otherName ?? "")”…").foregroundStyle(.secondary)
                Button("Stop") { model.reset() }
            }
            .padding()
        case .finished(let comparison):
            if comparison.differences.isEmpty {
                ContentUnavailableView {
                    Label("No Differences", systemImage: "checkmark.circle")
                } description: {
                    Text("“\(model.document.name)” and “\(model.otherName ?? "")” have the same text and look the same.")
                } actions: {
                    Button("Compare Another…") { isChoosing = true }
                }
            } else if isCompact {
                list(comparison)
            } else {
                HStack(spacing: 0) {
                    list(comparison).frame(width: 300)
                    Divider()
                    pages
                }
            }
        }
    }

    private var chooser: some View {
        ContentUnavailableView {
            Label("Compare with Another PDF", systemImage: "doc.on.doc")
        } description: {
            Text("See what differs between “\(model.document.name)” and another version of it. Neither document changes.")
            if let problem = model.problem {
                Label(problem, systemImage: "exclamationmark.triangle.fill").foregroundStyle(.red)
            }
        } actions: {
            Button("Choose PDF…") { isChoosing = true }
                .buttonStyle(.borderedProminent)
                .accessibilityIdentifier(StudioAccessibilityID.compareChoose)
        }
        .background(isDropTarget ? Color.accentColor.opacity(0.1) : .clear)
        .dropDestination(for: URL.self) { urls, _ in
            guard let url = urls.first(where: { UTType(filenameExtension: $0.pathExtension)?.conforms(to: .pdf) == true }) else { return false }
            model.compare(with: url)
            return true
        } isTargeted: { isDropTarget = $0 }
    }

    // MARK: List

    private func list(_ comparison: DocumentComparison) -> some View {
        ScrollViewReader { proxy in
            Group {
                // A list with a selection takes the taps of buttons in its rows, so compact width has a plain one.
                if isCompact {
                    List {
                        section(comparison) { index in
                            Button {
                                model.select(index)
                                side = comparison.differences[index].page == nil ? .other : .this
                                isShowingPages = true
                            } label: {
                                DifferenceRow(difference: comparison.differences[index])
                                    .frame(maxWidth: .infinity, alignment: .leading)
                                    .contentShape(.rect)
                            }
                            .buttonStyle(.plain)
                        }
                    }
                } else {
                    List(selection: listSelection) {
                        section(comparison) { DifferenceRow(difference: comparison.differences[$0]).tag($0) }
                    }
                }
            }
            #if os(iOS)
            .listStyle(.plain)
            #endif
            .accessibilityIdentifier(StudioAccessibilityID.compareList)
            .onChange(of: model.selection.current) { _, index in
                if let index { withAnimation { proxy.scrollTo(index) } }
            }
        }
    }

    private func section(_ comparison: DocumentComparison, @ViewBuilder row: @escaping (Int) -> some View) -> some View {
        Section {
            ForEach(model.selection.shown, id: \.self, content: row)
        } header: {
            HStack {
                Text("\(model.selection.shown.count) difference(s)")
                Spacer()
                if comparison.categories.count > 1 {
                    Picker("Show", selection: $model.filter) {
                        Text("All").tag(DifferenceCategory?.none)
                        ForEach(comparison.categories) { Text($0.title).tag(DifferenceCategory?.some($0)) }
                    }
                    .labelsHidden()
                    .fixedSize()
                }
            }
            .textCase(nil)
        } footer: {
            if !comparison.isTextComplete {
                Text("These documents differ a lot, so some text that is in both may be listed as different.")
            }
        }
    }

    private var listSelection: Binding<Int?> {
        Binding { model.selection.current } set: { if let index = $0 { model.select(index) } }
    }

    // MARK: Pages

    private var pages: some View {
        VStack(spacing: 0) {
            HStack(spacing: 0) {
                ForEach(ComparedSide.allCases) { side in
                    VStack(spacing: 0) {
                        ComparedPageTitle(model: model, side: side)
                        Divider()
                        ComparedPage(model: model, side: side, zoom: $zoom)
                    }
                    if side == .this { Divider() }
                }
            }
            .background(.quaternary.opacity(0.4))
            Divider()
            HStack(spacing: 16) {
                steps
                Spacer()
                zoomButtons
            }
            .padding(.horizontal, 16)
            .padding(.vertical, 10)
        }
    }

    private var compactPages: some View {
        VStack(spacing: 0) {
            Picker("Document", selection: $side) {
                Text("This Document").tag(ComparedSide.this)
                Text("Other Document").tag(ComparedSide.other)
            }
            .pickerStyle(.segmented)
            .labelsHidden()
            .padding(.horizontal, 16)
            .padding(.vertical, 8)
            if let current = model.current {
                DifferenceRow(difference: current)
                    .frame(maxWidth: .infinity, alignment: .leading)
                    .padding(.horizontal, 16)
                    .padding(.bottom, 10)
            }
            Divider()
            ComparedPage(model: model, side: side, zoom: $zoom)
                .id(side)
                .background(.quaternary.opacity(0.4))
        }
        #if os(iOS)
        .navigationBarTitleDisplayMode(.inline)
        .navigationTitle(model.side(side)?.name ?? "")
        .toolbar {
            ToolbarItemGroup(placement: .bottomBar) {
                steps
                Spacer()
                zoomButtons
            }
        }
        #endif
    }

    @ViewBuilder private var steps: some View {
        Button("Previous Difference", systemImage: "chevron.up") { model.move(by: -1) }
            .labelStyle(.iconOnly)
            .disabled(!model.selection.canGoBack)
            .keyboardShortcut("g", modifiers: [.command, .shift])
            .help("Previous Difference")
        if let position = model.selection.position {
            Text("\(position) of \(model.selection.shown.count)")
                .monospacedDigit()
                .fixedSize()
                .padding(.horizontal, 4)
        }
        Button("Next Difference", systemImage: "chevron.down") { model.move(by: 1) }
            .labelStyle(.iconOnly)
            .disabled(!model.selection.canGoForward)
            .keyboardShortcut("g", modifiers: .command)
            .accessibilityIdentifier(StudioAccessibilityID.compareNext)
            .help("Next Difference")
    }

    @ViewBuilder private var zoomButtons: some View {
        Button("Zoom Out", systemImage: "minus.magnifyingglass") { zoom = max(zoom / 1.5, ComparedPage.zoomRange.lowerBound) }
            .labelStyle(.iconOnly)
            .disabled(zoom <= ComparedPage.zoomRange.lowerBound)
            .keyboardShortcut("-", modifiers: .command)
            .help("Zoom Out")
        Button("Zoom In", systemImage: "plus.magnifyingglass") { zoom = min(zoom * 1.5, ComparedPage.zoomRange.upperBound) }
            .labelStyle(.iconOnly)
            .disabled(zoom >= ComparedPage.zoomRange.upperBound)
            .keyboardShortcut("+", modifiers: .command)
            .help("Zoom In")
    }
}

/// Which document and page a pane shows.
private struct ComparedPageTitle: View {
    let model: CompareModel
    let side: ComparedSide

    var body: some View {
        let page = side == .this ? model.current?.page : model.current?.otherPage
        VStack(spacing: 1) {
            Text(model.side(side)?.name ?? "").font(.callout.weight(.medium)).lineLimit(1).truncationMode(.middle)
            HStack(spacing: 4) {
                if side == .this { Text("This Document") } else { Text("Other Document") }
                if let page {
                    Text(verbatim: "·")
                    Text("Page \(page)").monospacedDigit()
                }
            }
            .font(.caption)
            .foregroundStyle(.secondary)
        }
        .frame(maxWidth: .infinity)
        .padding(.horizontal, 14)
        .padding(.vertical, 8)
    }
}

/// A difference in the list: what it is, where, and the words it is about.
private struct DifferenceRow: View {
    let difference: DocumentDifference

    var body: some View {
        HStack(alignment: .firstTextBaseline, spacing: 10) {
            Image(systemName: difference.kind.systemImage)
                .foregroundStyle(difference.kind.color)
                .frame(width: 20)
                .accessibilityHidden(true)
            VStack(alignment: .leading, spacing: 3) {
                Text(difference.kind.title).font(.callout.weight(.medium))
                if let text = difference.text, let other = difference.otherText, difference.kind == .textChanged {
                    Text(text).strikethrough().foregroundStyle(.secondary).lineLimit(3)
                        .accessibilityLabel(Text("This document: \(text)"))
                    Text(other).lineLimit(3)
                        .accessibilityLabel(Text("Other document: \(other)"))
                } else if let text = difference.text ?? difference.otherText {
                    Text(text).lineLimit(4)
                } else if let detail = difference.kind.detail {
                    Text(detail).foregroundStyle(.secondary)
                }
                place.font(.caption).foregroundStyle(.secondary)
            }
            .font(.callout)
        }
        .padding(.vertical, 4)
        .accessibilityElement(children: .combine)
    }

    @ViewBuilder private var place: some View {
        switch (difference.page, difference.otherPage) {
        case (let page?, let other?) where page != other: Text("Page \(page), page \(other) in the other document")
        case (let page?, _): Text("Page \(page)")
        case (nil, let other?): Text("Page \(other) in the other document")
        case (nil, nil): EmptyView()
        }
    }
}

extension DifferenceKind {
    var title: LocalizedStringKey {
        switch self {
        case .pageAdded: "Page only in the other document"
        case .pageRemoved: "Page only in this document"
        case .pageMoved: "Page moved"
        case .pageSizeChanged: "Page size changed"
        case .textAdded: "Text only in the other document"
        case .textRemoved: "Text only in this document"
        case .textChanged: "Text changed"
        case .textMoved: "Text moved"
        case .imageAdded: "Image only in the other document"
        case .imageRemoved: "Image only in this document"
        case .imageChanged: "Image changed"
        case .imageMoved: "Image moved"
        case .layoutChanged: "Layout changed"
        case .appearanceChanged: "Looks different"
        case .unconfirmed: "Check this page yourself"
        }
    }

    /// Said where there are no words to show.
    var detail: LocalizedStringKey? {
        switch self {
        case .layoutChanged: "The same text sits differently on the page."
        case .appearanceChanged: "Something other than the wording differs."
        case .unconfirmed: "Some of its content can’t be compared exactly."
        default: nil
        }
    }

    var systemImage: String {
        switch self {
        case .pageAdded: "doc.badge.plus"
        case .pageRemoved: "minus.rectangle.portrait"
        case .pageMoved, .textMoved, .imageMoved: "arrow.up.arrow.down"
        case .pageSizeChanged: "arrow.up.left.and.arrow.down.right"
        case .textAdded: "text.badge.plus"
        case .textRemoved: "text.badge.minus"
        case .textChanged: "pencil.line"
        case .imageAdded, .imageRemoved, .imageChanged: "photo"
        case .layoutChanged: "text.alignleft"
        case .appearanceChanged: "eye"
        case .unconfirmed: "questionmark.circle"
        }
    }

    /// Only here, only there, changed or moved. The list names each one, so colour never stands alone.
    var color: Color {
        switch self {
        case .pageAdded, .textAdded, .imageAdded: .green
        case .pageRemoved, .textRemoved, .imageRemoved: .red
        case .pageMoved, .textMoved, .imageMoved: .blue
        default: .orange
        }
    }
}

extension DifferenceCategory {
    var title: LocalizedStringKey {
        switch self {
        case .text: "Text"
        case .images: "Images"
        case .pages: "Pages"
        case .appearance: "Appearance"
        }
    }
}

extension View {
    /// Shows Compare Documents over a document window: a large sheet on the Mac, the whole screen on iPad and iPhone.
    func comparing(_ session: DocumentSession) -> some View { modifier(ComparePresentation(session: session)) }
}

private struct ComparePresentation: ViewModifier {
    @Bindable var session: DocumentSession

    func body(content: Content) -> some View {
        #if os(macOS)
        content.sheet(isPresented: $session.isComparing) { view.presentationSizing(.fitted) }
            .onChange(of: session.canCompare, initial: true, startFromHarness)
        #else
        content.fullScreenCover(isPresented: $session.isComparing) { view }
            .onChange(of: session.canCompare, initial: true, startFromHarness)
        #endif
    }

    @ViewBuilder private var view: some View {
        if let engine = session.engine, let facts = session.facts {
            CompareView(document: .init(engine: engine, facts: facts, name: session.documentBaseName + ".pdf"), with: harnessFile) {
                session.isComparing = false
            }
        }
    }

    /// In debug builds, `-OfficeIMOCompare <file>` compares the open document with `Documents/<file>` in the app's
    /// container straight away, without the menu and the file picker.
    private var harnessFile: URL? {
        #if DEBUG
        let arguments = ProcessInfo.processInfo.arguments
        guard let index = arguments.firstIndex(of: "-OfficeIMOCompare"), index + 1 < arguments.count else { return nil }
        return URL.documentsDirectory.appending(path: arguments[index + 1])
        #else
        return nil
        #endif
    }

    private func startFromHarness() {
        if harnessFile != nil, session.canCompare { session.isComparing = true }
    }
}
