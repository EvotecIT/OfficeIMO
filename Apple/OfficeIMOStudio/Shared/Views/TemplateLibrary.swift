import SwiftUI
import UniformTypeIdentifiers
#if os(iOS)
import UIKit
#endif

private struct TemplateCopy: FileDocument {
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

/// The documents to start from. Choosing one saves it where the user wants it, to fill in with Word, Excel, PowerPoint
/// or another app for its format.
struct TemplateLibrary: View {
    static let id = "document-templates"

    @State private var chosen: DocumentTemplate?
    @State private var copy: TemplateCopy?
    @State private var saving = false
    @State private var savedName: String?
    @State private var problem: String?
    @State private var operation: Task<Void, Never>?
    @Environment(\.dismiss) private var dismiss

    #if os(iOS)
    @MainActor static func present() {
        let host = UIHostingController(rootView: TemplateLibrary())
        Task { _ = await ScanSources.present(host) }
    }
    #endif

    var body: some View {
        NavigationStack {
            List {
                Section {
                    ForEach(DocumentTemplate.allCases) { template in
                        Button { create(template) } label: { row(template) }
                            .buttonStyle(.plain)
                    }
                    // A section footer is cut to one line in a Mac list, so the note is a row there.
                    #if os(macOS)
                    note.font(.callout).foregroundStyle(.secondary).padding(.vertical, 4).listRowSeparator(.hidden)
                    #endif
                } footer: {
                    #if os(iOS)
                    note
                    #endif
                }
            }
            .disabled(operation != nil)
            .navigationTitle("Document Templates")
            .toolbar {
                #if os(iOS)
                ToolbarItem(placement: .cancellationAction) { Button("Done") { dismiss() } }
                #endif
                ToolbarItem(placement: .primaryAction) {
                    if operation != nil { ProgressView().controlSize(.small) }
                }
            }
            .safeAreaInset(edge: .bottom) {
                if let savedName {
                    Label("Saved \(savedName). Replace the marked fields with your own text.", systemImage: "checkmark.circle.fill")
                        .font(.callout)
                        .frame(maxWidth: .infinity, alignment: .leading)
                        .padding()
                        .background(.regularMaterial)
                }
            }
        }
        .fileExporter(isPresented: $saving, document: copy, contentType: contentType, defaultFilename: fileName) { result in
            copy = nil
            switch result {
            case .success(let url): savedName = url.lastPathComponent
            case .failure(let error): problem = error.localizedDescription
            }
        }
        .alert("Document Templates", isPresented: Binding(get: { problem != nil }, set: { if !$0 { problem = nil } })) {
            Button("OK") { problem = nil }
        } message: { Text(verbatim: problem ?? "") }
        .onDisappear { operation?.cancel() }
        #if os(macOS)
        .frame(minWidth: 420, minHeight: 420)
        #endif
    }

    private var note: some View {
        Text("Save a new Word, Excel or PowerPoint document and fill it in. The text in the templates is in English.")
            .fixedSize(horizontal: false, vertical: true)
    }

    private func row(_ template: DocumentTemplate) -> some View {
        HStack(spacing: 12) {
            Image(systemName: template.systemImage)
                .font(.title3)
                .foregroundStyle(Color.accentColor)
                .frame(width: 32)
                .accessibilityHidden(true)
            VStack(alignment: .leading, spacing: 2) {
                Text(template.title).fontWeight(.semibold)
                Text(template.detail).font(.callout).foregroundStyle(.secondary)
            }
            Spacer(minLength: 8)
            Text(verbatim: template.format).font(.caption).foregroundStyle(.secondary)
        }
        .padding(.vertical, 4)
        .contentShape(.rect)
        .accessibilityElement(children: .combine)
    }

    private var contentType: UTType {
        chosen.flatMap { UTType(filenameExtension: $0.fileExtension) } ?? .data
    }

    private var fileName: String {
        chosen.map { String(localized: $0.title) + "." + $0.fileExtension } ?? ""
    }

    private func create(_ template: DocumentTemplate) {
        guard operation == nil else { return }
        savedName = nil
        operation = Task {
            defer { operation = nil }
            do {
                let data = try await template.create()
                try Task.checkCancellation()
                chosen = template
                copy = TemplateCopy(data)
                saving = true
            }
            catch where Task.isCancelled { }
            catch { problem = error.localizedDescription }
        }
    }
}
