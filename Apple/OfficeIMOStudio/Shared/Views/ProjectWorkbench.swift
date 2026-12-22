import SwiftUI
import UniformTypeIdentifiers
#if os(iOS)
import UIKit
#endif

private struct ScheduleCopy: FileDocument {
    static let readableContentTypes: [UTType] = [.data]
    let data: Data
    init(_ data: Data) { self.data = data }
    init(configuration: ReadConfiguration) throws {
        guard let bytes = configuration.file.regularFileContents else { throw CocoaError(.fileReadCorruptFile) }
        data = bytes
    }
    func fileWrapper(configuration: WriteConfiguration) throws -> FileWrapper {
        FileWrapper(regularFileWithContents: data)
    }
}

struct ProjectWorkbench: View {
    @State private var schedule: ProjectSchedule?
    @State private var selection: ProjectSchedule.Row?
    @State private var drafts: [Int32: String] = [:]
    @State private var query = ""
    @State private var problem: String?
    @State private var importing = false
    @State private var exporting = false
    @State private var copy: ScheduleCopy?
    @State private var operation: Task<Void, Never>?
    @Environment(\.dismiss) private var dismiss

    #if os(iOS)
    @MainActor static func present() {
        let host = UIHostingController(rootView: ProjectWorkbench())
        Task { _ = await ScanSources.present(host) }
    }
    #endif

    var body: some View {
        NavigationStack {
            Group {
                if let schedule {
                    content(schedule)
                } else {
                    ContentUnavailableView {
                        Label("Project Schedules", systemImage: "calendar.badge.clock")
                    } description: {
                        Text(verbatim: "MPP · MPT · MPX · Project XML")
                    } actions: {
                        Button("Open Schedule") { importing = true }
                            .buttonStyle(.borderedProminent)
                    }
                }
            }
            .disabled(operation != nil)
            .navigationTitle(schedule?.fileName ?? String(localized: "Project Schedules"))
            .toolbar {
                #if os(iOS)
                ToolbarItem(placement: .cancellationAction) { Button("Done") { dismiss() } }
                #endif
                ToolbarItem(placement: .primaryAction) {
                    if operation != nil {
                        ProgressView().controlSize(.small)
                    } else if schedule != nil {
                        Button("Open Schedule", systemImage: "folder") { importing = true }
                    }
                }
            }
        }
        .fileImporter(isPresented: $importing, allowedContentTypes: [.data]) { result in
            run {
                let plan = try await ProjectSchedule.open(result.get())
                try Task.checkCancellation()
                schedule = plan
                query = ""
                selection = nil
                drafts.removeAll()
            }
        }
        .fileExporter(isPresented: $exporting, document: copy,
                      contentType: exportType, defaultFilename: exportName) { result in
            copy = nil
            if case .failure(let error) = result { problem = error.localizedDescription }
        }
        .alert("Project Schedules", isPresented: Binding(get: { problem != nil }, set: { if !$0 { problem = nil } })) {
            Button("OK") { problem = nil }
        } message: { Text(verbatim: problem ?? "") }
        .onDisappear { operation?.cancel() }
        #if os(macOS)
        .frame(minWidth: 480, minHeight: 420)
        #endif
    }

    private var exportType: UTType {
        guard let suffix = schedule?.info.extension else { return .data }
        return UTType(filenameExtension: String(suffix.dropFirst())) ?? .data
    }

    private var exportName: String {
        guard let schedule else { return "" }
        return (schedule.fileName as NSString).deletingPathExtension + " (2)" + schedule.info.extension
    }

    private func content(_ plan: ProjectSchedule) -> some View {
        let rows = query.isEmpty ? plan.info.tasks : plan.info.tasks.filter {
            $0.name.localizedCaseInsensitiveContains(query) || String($0.uid) == query
        }
        return List {
            Section {
                Text(verbatim: plan.info.format.uppercased()).font(.caption.bold()).foregroundStyle(.secondary)
                Text("Tasks \(plan.info.tasks.count) · Resources \(plan.info.resources) · Assignments \(plan.info.assignments)")
                if !plan.info.notices.isEmpty {
                    DisclosureGroup("Diagnostics") {
                        Text(verbatim: plan.info.notices).font(.caption).textSelection(.enabled)
                    }
                }
            }
            ForEach(rows) { row in
                Button { selection = row } label: {
                    HStack {
                        Text(verbatim: String(row.uid)).monospacedDigit().foregroundStyle(.secondary)
                        VStack(alignment: .leading) {
                            Text(verbatim: row.name).fontWeight(row.summary ? .semibold : .regular)
                            Text(verbatim: [row.storedStart, row.storedFinish].compactMap { $0?.prefix(10) }
                                .joined(separator: " – ")).font(.caption).foregroundStyle(.secondary)
                        }
                        Spacer()
                        if selection?.id == row.id { Image(systemName: "checkmark.circle.fill").foregroundStyle(Color.accentColor) }
                    }.contentShape(.rect)
                }.buttonStyle(.plain)
            }
        }
        .searchable(text: $query, prompt: "Task name or UID")
        .safeAreaInset(edge: .bottom) {
            if let row = selection, rows.contains(where: { $0.uid == row.uid }) {
                let newName = drafts[row.uid] ?? row.name
                VStack(alignment: .leading, spacing: 8) {
                    Text(verbatim: "\(row.uid) · \(row.name)").font(.caption).lineLimit(1)
                    TextField("New task name", text: Binding(
                        get: { drafts[row.uid] ?? row.name },
                        set: { drafts[row.uid] = $0 == row.name ? nil : $0 }
                    )).textFieldStyle(.roundedBorder)
                    Button("Save a copy") {
                        let name = newName
                        run {
                            let data = try await plan.renaming(row.uid, to: name)
                            try Task.checkCancellation()
                            copy = ScheduleCopy(data)
                            exporting = true
                        }
                    }
                    .buttonStyle(.borderedProminent)
                    .disabled(newName.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty ||
                              newName.trimmingCharacters(in: .whitespacesAndNewlines) == row.name ||
                              newName.utf16.count > 255 || newName.unicodeScalars.contains(where: CharacterSet.controlCharacters.contains))
                }.padding().background(.regularMaterial)
            }
        }
    }

    private func run(_ action: @MainActor @escaping () async throws -> Void) {
        guard operation == nil else { return }
        operation = Task {
            defer { operation = nil }
            do { try await action() }
            catch where Task.isCancelled { }
            catch { problem = error.localizedDescription }
        }
    }
}
