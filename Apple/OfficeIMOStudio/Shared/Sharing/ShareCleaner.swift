import SwiftUI
import UniformTypeIdentifiers
#if os(iOS)
import UIKit
#endif

/// Clean Before Sharing: what would leave with a file, a choice of what to remove, and a clean copy to save or share.
struct ShareCleaner: View {
    static let id = "clean-before-sharing"

    @State private var model = ShareCleanerModel()
    @State private var isChoosing = false
    @State private var isSaving = false
    private let input: URL?
    @Environment(\.dismiss) private var dismiss

    init(input: URL? = nil) { self.input = input }

    #if os(iOS)
    @MainActor static func present() {
        Task {
            guard let input = await DocumentPickerSession(types: ShareReport.contentTypes, allowsMultiple: false).run().first else { return }
            // The sheet reads the picker's own copy at once and keeps the bytes, so the copy goes when it closes.
            let controller = ShareCleanerController(rootView: ShareCleaner(input: input))
            controller.temporaryInput = input
            if !(await ScanSources.present(controller)) { try? FileManager.default.removeItem(at: input) }
        }
    }
    #endif

    var body: some View {
        NavigationStack {
            Group {
                switch model.phase {
                case .empty: start
                case .reading: ProgressView("Looking for hidden data…").frame(maxWidth: .infinity, maxHeight: .infinity)
                case .reviewing(let report), .cleaning(let report): review(report)
                case .finished(let copy): finished(copy)
                }
            }
            .navigationTitle("Clean Before Sharing")
            #if os(iOS)
            .navigationBarTitleDisplayMode(.inline)
            // iOS 27 adds a Back button to a sheet over a document, next to the sheet's own buttons.
            .navigationBarBackButtonHidden()
            #endif
            .toolbar { buttons }
        }
        #if os(macOS)
        .frame(minWidth: 440, minHeight: 480)
        #endif
        .task { if let input { model.open(input) } }
        .fileImporter(isPresented: $isChoosing, allowedContentTypes: ShareReport.contentTypes) { result in
            switch result {
            case .success(let url): model.open(url)
            case .failure(let error): model.problem = error.localizedDescription
            }
        }
        .fileExporter(isPresented: $isSaving, document: model.copy?.document, contentType: model.copy?.contentType ?? .data,
                      defaultFilename: model.copy?.name) { result in
            switch result {
            case .success: model.isSaved = true
            case .failure(let error): if (error as? CocoaError)?.code != .userCancelled { model.problem = error.localizedDescription }
            }
        }
        .alert("Clean Before Sharing", isPresented: Binding { model.problem != nil } set: { if !$0 { model.problem = nil } }) {
            Button("OK") {
                #if os(iOS)
                // The sheet opened for this file, so there is nothing left in it when the file can't be read.
                if case .empty = model.phase { dismiss() }
                #endif
            }
        } message: {
            Text(verbatim: model.problem ?? "")
        }
    }

    @ToolbarContentBuilder private var buttons: some ToolbarContent {
        #if os(iOS)
        ToolbarItem(placement: .cancellationAction) {
            if case .finished = model.phase { EmptyView() } else { Button("Cancel") { model.cancel(); dismiss() } }
        }
        #else
        ToolbarItem(placement: .navigation) {
            Button("Choose File…", systemImage: "folder") { isChoosing = true }.disabled(model.isWorking)
        }
        #endif
        ToolbarItem(placement: .confirmationAction) {
            switch model.phase {
            case .reviewing(let report) where !report.items.isEmpty:
                Button("Clean") { model.clean(report) }
                    .disabled(model.chosen.isEmpty)
                    .accessibilityIdentifier(StudioAccessibilityID.cleanStart)
            case .cleaning, .reading: ProgressView().controlSize(.small)
            #if os(iOS)
            case .finished, .reviewing: Button("Done") { dismiss() }
            #endif
            default: EmptyView()
            }
        }
    }

    private var start: some View {
        ContentUnavailableView {
            Label("Clean Before Sharing", systemImage: StudioTool.cleanForSharing.systemImage)
        } description: {
            Text("Finds names, comments, photo locations and other hidden data in Word, Excel, PowerPoint, PDF and image files, and saves a copy without it.")
        } actions: {
            Button("Choose File…") { isChoosing = true }.buttonStyle(.borderedProminent)
        }
    }

    private func review(_ report: ShareReport) -> some View {
        Form {
            Section {
                FileSummary(name: report.fileName, detail: Int64(report.bytes.count).formatted(.byteCount(style: .file)), symbol: "doc")
            }
            if report.items.isEmpty {
                Section {
                    Label("Nothing hidden found", systemImage: "checkmark.circle.fill").foregroundStyle(.green)
                } footer: {
                    Text("This file has none of the names, comments, hidden content or photo details this tool looks for. It doesn’t check what the text itself says.")
                }
            }
            let usual = report.items.filter(\.selected)
            if !usual.isEmpty {
                Section { ForEach(usual, content: choice) } header: { Text("Hidden Data") } footer: {
                    Text("Removing these doesn’t change what readers see on the page.")
                }
            }
            let others = report.items.filter { !$0.selected }
            if !others.isEmpty {
                Section { ForEach(others, content: choice) } header: { Text("Check These") } footer: {
                    Text("Removing these can change what readers see or get, so they stay unless you choose them.")
                }
            }
            if report.hasWholeFileCredentials {
                Section {
                    Label("The Content Credentials cover the whole file, so any clean copy loses them.", systemImage: "info.circle")
                        .foregroundStyle(.secondary)
                }
            }
        }
        .formStyle(.grouped)
        .disabled(model.isWorking)
    }

    private func choice(_ item: ShareReport.Item) -> some View {
        let kind = ShareKind(item.id)
        return Toggle(isOn: Binding { model.chosen.contains(item.id) } set: { model.choose(item.id, $0) }) {
            VStack(alignment: .leading, spacing: 2) {
                HStack(spacing: 6) {
                    Text(kind.title)
                    Text(item.count, format: .number).foregroundStyle(.secondary).monospacedDigit()
                }
                Text(kind.detail).font(.footnote).foregroundStyle(.secondary)
                if !item.examples.isEmpty {
                    Text(verbatim: item.examples.joined(separator: " · ")).font(.footnote).lineLimit(2)
                }
            }
        }
        .disabled(!item.canRemove)
        .accessibilityIdentifier("studio.clean.\(item.id)")
    }

    private func finished(_ copy: ShareCleanerModel.Copy) -> some View {
        Form {
            Section {
                FileSummary(name: copy.name, detail: copy.url.fileSize, symbol: copy.isComplete ? "checkmark.circle.fill" : "exclamationmark.triangle.fill",
                            tint: copy.isComplete ? .green : .orange)
                Button("Save…", systemImage: "square.and.arrow.down") { isSaving = true }
                    .accessibilityIdentifier(StudioAccessibilityID.cleanSave)
                ShareLink(item: copy.url) { Label("Share…", systemImage: "square.and.arrow.up") }
            } footer: {
                VStack(alignment: .leading, spacing: 4) {
                    if model.isSaved { Text("Saved") }
                    Text(copy.isComplete ? "The copy was checked again, and what you chose to remove is gone. The original stays as it is."
                        : "The copy was checked again, and some of what you chose is still in it. See below before you share it.")
                }
            }
            let removed = copy.items.filter { $0.removed > 0 }
            if !removed.isEmpty {
                Section("Removed") { ForEach(removed) { outcome($0, count: $0.removed, symbol: "checkmark", tint: .green) } }
            }
            let kept = copy.items.filter { $0.kept > 0 }
            if !kept.isEmpty {
                Section("Still in the Copy") {
                    ForEach(kept) { item in
                        outcome(item, count: item.kept, symbol: item.chosen ? "exclamationmark.triangle" : "minus", tint: item.chosen ? .orange : .secondary)
                    }
                }
            }
        }
        .formStyle(.grouped)
    }

    private func outcome(_ item: ShareReport.Outcome, count: Int, symbol: String, tint: Color) -> some View {
        LabeledContent {
            Text(count, format: .number).monospacedDigit()
        } label: {
            Label { Text(ShareKind(item.id).title) } icon: { Image(systemName: symbol).foregroundStyle(tint) }
        }
    }
}

/// The words for one kind of hidden data.
private struct ShareKind {
    let title: LocalizedStringKey
    let detail: LocalizedStringKey

    init(_ id: String) {
        (title, detail) = switch id {
        case "properties": ("Document Properties", "Author, last saved by, company, manager and editing time.")
        case "custom-properties": ("Custom Properties", "Extra details added by people or other apps.")
        case "comments": ("Comments", "Comments, replies and notes. The text they point to stays.")
        case "people": ("Names of People", "Names on comments and changes that stay become “Author”.")
        case "speaker-notes": ("Speaker Notes", "The notes under each slide.")
        case "image-metadata": ("Photo Details", "Camera, location and editing details in pictures. The pictures look the same.")
        case "thumbnail": ("Preview Picture", "A small picture of the first page.")
        case "active-content": ("Scripts and Actions", "What runs or opens something when the file is used.")
        case "external-references": ("Links to Other Files", "Paths to templates and linked files. Links that formulas need stay.")
        case "custom-xml": ("Data from Other Apps", "Stored by add-ins and document systems.")
        case "document-variables": ("Document Variables", "Values stored by macros and templates.")
        case "printer-settings": ("Printer Settings", "Printer names and setup.")
        case "revision-ids": ("Editing Session Codes", "Codes that can link copies of the same file.")
        case "tracked-changes": ("Tracked Changes", "Removing them accepts every change.")
        case "hidden-content": ("Hidden Content", "Hidden text, sheets, rows, slides and layers. Formulas may use them.")
        case "attachments": ("Attached Files", "Files carried inside the document.")
        case "bookmarks": ("Bookmarks", "The list readers use to move around the document.")
        case "content-credentials": ("Content Credentials", "A record of how the content was made or edited.")
        case "ai-labels": ("AI Label", "Says the content was made or changed with AI.")
        case "source-labels": ("Origin Label", "Says how the content was made, without AI. It can’t be removed on its own.")
        default: ("Other Hidden Data", "Found by the document engine.")
        }
    }
}

@MainActor @Observable
final class ShareCleanerModel {
    struct Copy {
        let url: URL
        let document: ExportedDocument
        let contentType: UTType
        let isComplete: Bool
        let items: [ShareReport.Outcome]
        var name: String { url.lastPathComponent }
    }

    enum Phase {
        case empty, reading, reviewing(ShareReport), cleaning(ShareReport), finished(Copy)
    }

    private(set) var phase = Phase.empty
    private(set) var chosen: Set<String> = []
    var problem: String?
    var isSaved = false
    private var work: Task<Void, Never>?

    var copy: Copy? { if case .finished(let copy) = phase { copy } else { nil } }
    var isWorking: Bool {
        switch phase {
        case .reading, .cleaning: true
        default: false
        }
    }

    func choose(_ id: String, _ isChosen: Bool) {
        if isChosen { chosen.insert(id) } else { chosen.remove(id) }
    }

    func open(_ url: URL) {
        guard !isWorking else { return }
        let previous = phase
        phase = .reading
        work = Task {
            do {
                let report = try await ShareReport.inspect(url)
                chosen = Set(report.items.filter(\.selected).map(\.id))
                isSaved = false
                phase = .reviewing(report)
            } catch {
                phase = previous
                if !Task.isCancelled { problem = error.localizedDescription }
            }
        }
    }

    func clean(_ report: ShareReport) {
        guard case .reviewing = phase, !chosen.isEmpty else { return }
        phase = .cleaning(report)
        work = Task {
            do {
                let cleaned = try await report.cleaned(removing: chosen)
                try Task.checkCancellation()
                let name = report.fileName as NSString
                let folder = StudioTemporaryFiles.root.appending(path: "Shared/\(UUID().uuidString)", directoryHint: .isDirectory)
                try FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true)
                let base = String(localized: "\(name.deletingPathExtension) (clean)", comment: "The file name of a copy without hidden data")
                let url = folder.appending(path: try StudioTemporaryFiles.outputName(base + "." + name.pathExtension))
                try cleaned.data.write(to: url, options: .atomic)
                phase = .finished(Copy(url: url, document: try ExportedDocument(url: url, stagingFolder: folder, canBeShared: true),
                                       contentType: UTType(filenameExtension: name.pathExtension) ?? .data,
                                       isComplete: cleaned.isComplete, items: cleaned.items))
            } catch {
                phase = .reviewing(report)
                if !Task.isCancelled { problem = error.localizedDescription }
            }
        }
    }

    func cancel() { work?.cancel() }
}

#if os(iOS)
/// Holds the sheet, and removes the picker's copy of the file when it is dismissed.
private final class ShareCleanerController: UIHostingController<ShareCleaner> {
    var temporaryInput: URL?

    override func viewDidDisappear(_ animated: Bool) {
        super.viewDidDisappear(animated)
        guard isBeingDismissed, let temporaryInput else { return }
        try? FileManager.default.removeItem(at: temporaryInput)
    }
}
#endif
